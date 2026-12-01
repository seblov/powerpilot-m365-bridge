import { MESSAGE_TYPES } from './shared/constants.js';

const STORAGE_KEYS = {
  STUDIO_FRAMES: 'powerpilot_studio_frames',
  COPILOT_TABS: 'powerpilot_copilot_tabs',
  SHAREPOINT_TABS: 'powerpilot_sharepoint_tabs',
  FLOW_TABS: 'powerpilot_flow_tabs',
  LATEST_CAPTURE: 'powerpilot_latest_capture'
};

// Open Side Panel automatically when clicking the toolbar icon
if (chrome.sidePanel?.setPanelBehavior) {
  chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }).catch(() => {});
}

async function readSessionMap(key) {
  try {
    const res = await chrome.storage.session.get(key);
    return res[key] || {};
  } catch {
    return {};
  }
}

async function writeSessionMap(key, value) {
  try {
    await chrome.storage.session.set({ [key]: value });
  } catch {
    // ignore storage errors
  }
}

function isPowerAppsUrl(url = '') {
  return /^https:\/\/([a-z0-9-]+\.)*(powerapps\.com|powerplatform\.com)\//i.test(url);
}

function isCopilotUrl(url = '') {
  return /^https:\/\/(m365\.cloud\.microsoft|copilot\.cloud\.microsoft|([a-z0-9-]+\.)?microsoft365\.com|www\.office\.com|teams\.microsoft\.com|teams\.cloud\.microsoft)\//i.test(url);
}

function isSharePointUrl(url = '') {
  return /^https:\/\/([a-z0-9-]+\.)*sharepoint\.(com|us|de|cn)(\/|$)/i.test(url);
}

function isPowerAutomateUrl(url = '') {
  return /^https:\/\/([a-z0-9-]+\.)*powerautomate\.com(\/|$)/i.test(url);
}

/**
 * Actively probe all frames in a Power Apps tab to locate the actual Studio authoring iframe
 * (the one containing Monaco editor, Tree View, and Property Dropdown).
 */
async function discoverBestStudioFrame(tabId) {
  const framesMap = await readSessionMap(STORAGE_KEYS.STUDIO_FRAMES);
  const cached = framesMap[tabId];

  // Try probing all frames via scripting API (fast, survives service worker restarts)
  try {
    const results = await chrome.scripting.executeScript({
      target: { tabId, allFrames: true },
      func: () => {
        let score = 0;
        const hasMonaco = Boolean(document.querySelector('.monaco-editor'));
        const hasTree = Boolean(document.querySelector('[role="tree"], [data-test-id="tree-view"]'));
        const hasTreeItems = document.querySelectorAll('[role="treeitem"]').length > 0;
        const hasPropBox = Boolean(
          document.querySelector(
            '#powerapps-property-combo-box, [data-test-id="property-combo-box"], [aria-label*="Property" i][role="combobox"], [aria-label*="Select a property" i]'
          )
        );
        const hasNewScreen = Boolean(
          document.querySelector('button[aria-label*="New screen" i], [data-test-id="new-screen-button"]')
        );

        if (hasMonaco) score += 45;
        if (hasTree) score += 25;
        if (hasTreeItems) score += 15;
        if (hasPropBox) score += 20;
        if (hasNewScreen) score += 15;
        if (/canvas|create\.powerapps|authoring|studio/i.test(location.href)) score += 10;

        // Penalize embedded app runtime player iframe without Studio authoring chrome
        if (!hasMonaco && !hasTree && /apps\.powerapps\.com\/play/i.test(location.href)) {
          score -= 50;
        }

        return {
          score,
          url: location.href,
          capabilities: { hasMonaco, hasTree, hasTreeItems, hasPropBox, hasNewScreen }
        };
      }
    });

    if (Array.isArray(results) && results.length > 0) {
      results.sort((a, b) => (b.result?.score ?? -999) - (a.result?.score ?? -999));
      const best = results[0];
      if (best && (best.result?.score ?? 0) > 0) {
        const entry = {
          frameId: best.frameId,
          score: best.result.score,
          url: best.result.url,
          capabilities: best.result.capabilities,
          updatedAt: Date.now()
        };
        framesMap[tabId] = entry;
        await writeSessionMap(STORAGE_KEYS.STUDIO_FRAMES, framesMap);
        return entry;
      }
    }
  } catch {
    // Fallback to cached registration if scripting probe couldn't access a frame
  }

  return cached || { frameId: 0, score: 0, capabilities: {} };
}

/**
 * Send a message to the best Power Apps Studio authoring frame in the given tab.
 */
async function sendToStudioTab(tabId, message) {
  let targetTabId = tabId;
  if (!targetTabId) {
    const tabs = await chrome.tabs.query({});
    const studioTabs = tabs.filter((t) => isPowerAppsUrl(t.url));
    const activeStudio = studioTabs.find((t) => t.active) || studioTabs[0];
    if (!activeStudio) {
      return { ok: false, error: 'No open Power Apps Studio tab (make.powerapps.com) found.' };
    }
    targetTabId = activeStudio.id;
  }

  // Ensure Power Apps Studio tab is active (unthrottled) when executing UI actions
  if (message.type === MESSAGE_TYPES.STUDIO_EXECUTE_ACTION) {
    try {
      await chrome.tabs.update(targetTabId, { active: true });
    } catch {
      // ignore if window cannot be focused
    }
  }

  const bestFrame = await discoverBestStudioFrame(targetTabId);

  try {
    const response = await chrome.tabs.sendMessage(targetTabId, message, {
      frameId: bestFrame.frameId
    });
    return response || { ok: false, error: 'Empty response from Power Apps Studio frame.' };
  } catch (err) {
    // If content script wasn't injected yet (tab was open before extension install), inject dynamically and retry once
    try {
      await chrome.scripting.executeScript({
        target: { tabId: targetTabId, frameIds: [bestFrame.frameId] },
        files: ['content/studio-main-bridge.js'],
        world: 'MAIN'
      });
      await chrome.scripting.executeScript({
        target: { tabId: targetTabId, frameIds: [bestFrame.frameId] },
        files: ['content/studio-content.js']
      });
      const retryResp = await chrome.tabs.sendMessage(targetTabId, message, {
        frameId: bestFrame.frameId
      });
      return retryResp || { ok: false, error: 'No response after dynamic injection.' };
    } catch (retryErr) {
      return {
        ok: false,
        error: `Could not communicate with Power Apps Studio frame (${err?.message || retryErr?.message}). Try reloading your make.powerapps.com tab once.`
      };
    }
  }
}

async function sendToSharePointTab(tabId, message) {
  let targetTabId = tabId;
  if (!targetTabId) {
    const tabs = await chrome.tabs.query({});
    const spTabs = tabs.filter((t) => isSharePointUrl(t.url));
    const preferred = spTabs.find((t) => /\/(sites|teams)\//i.test(t.url)) || spTabs[0];
    if (!preferred) {
      return {
        ok: false,
        error: 'No open SharePoint site tab (*.sharepoint.com/sites/...) found. Open your SharePoint site in a tab, or click "📋 Console" to copy the console script.'
      };
    }
    targetTabId = preferred.id;
  }

  try {
    const resp = await chrome.tabs.sendMessage(targetTabId, message);
    return resp || { ok: false, error: 'Empty response from SharePoint tab.' };
  } catch (err) {
    try {
      await chrome.scripting.executeScript({
        target: { tabId: targetTabId },
        files: ['content/sharepoint-content.js']
      });
      const retry = await chrome.tabs.sendMessage(targetTabId, message);
      return retry || { ok: false, error: 'No response from SharePoint tab after injection.' };
    } catch (retryErr) {
      return {
        ok: false,
        error: `Could not reach SharePoint tab (${err?.message || retryErr?.message}). Refresh your SharePoint tab and try again.`
      };
    }
  }
}

async function sendToPowerAutomateTab(tabId, message) {
  let targetTabId = tabId;
  if (!targetTabId) {
    const tabs = await chrome.tabs.query({});
    const flowTabs = tabs.filter((t) => isPowerAutomateUrl(t.url || t.pendingUrl));
    const preferred = flowTabs.find((t) => t.active) || flowTabs[0];
    if (!preferred) {
      return {
        ok: false,
        fallbackDownload: true,
        error: 'No open make.powerautomate.com tab found. Downloaded .zip package instead — import it at make.powerautomate.com -> My flows -> Import -> Import Package (Legacy).'
      };
    }
    targetTabId = preferred.id;
  }

  try {
    await chrome.tabs.update(targetTabId, { active: true });
  } catch {
    // ignore focus failure
  }

  try {
    const resp = await chrome.tabs.sendMessage(targetTabId, message);
    return resp || { ok: false, fallbackDownload: true, error: 'Empty response from Power Automate tab.' };
  } catch (err) {
    try {
      await chrome.scripting.executeScript({
        target: { tabId: targetTabId },
        files: ['content/powerautomate-content.js']
      });
      const retry = await chrome.tabs.sendMessage(targetTabId, message);
      return retry || { ok: false, fallbackDownload: true, error: 'No response from Power Automate tab after injection.' };
    } catch (retryErr) {
      return {
        ok: false,
        fallbackDownload: true,
        error: `Could not communicate with Power Automate tab (${err?.message || retryErr?.message}). Downloading .zip instead.`
      };
    }
  }
}

async function listConnectedTabs() {
  const tabs = await chrome.tabs.query({});
  const framesMap = await readSessionMap(STORAGE_KEYS.STUDIO_FRAMES);
  const copilotMap = await readSessionMap(STORAGE_KEYS.COPILOT_TABS);
  const spMap = await readSessionMap(STORAGE_KEYS.SHAREPOINT_TABS);

  const studioTabs = [];
  const copilotTabs = [];
  const sharepointTabs = [];
  const flowTabs = [];

  for (const tab of tabs) {
    const tabUrl = tab.url || tab.pendingUrl || '';
    if (isPowerAppsUrl(tabUrl)) {
      const reg = framesMap[tab.id];
      studioTabs.push({
        id: tab.id,
        windowId: tab.windowId,
        title: tab.title || 'Power Apps Studio',
        url: tabUrl,
        active: tab.active,
        frameId: reg?.frameId ?? null,
        score: reg?.score ?? 0,
        capabilities: reg?.capabilities || null
      });
    } else if (isPowerAutomateUrl(tabUrl)) {
      flowTabs.push({
        id: tab.id,
        windowId: tab.windowId,
        title: tab.title || 'Power Automate',
        url: tabUrl,
        active: tab.active
      });
    } else if (isCopilotUrl(tabUrl)) {
      const reg = copilotMap[tab.id];
      copilotTabs.push({
        id: tab.id,
        windowId: tab.windowId,
        title: tab.title || 'Microsoft 365 Copilot',
        url: tabUrl,
        active: tab.active,
        frameId: reg?.frameId ?? 0
      });
    } else if (isSharePointUrl(tabUrl)) {
      const reg = spMap[tab.id];
      const match = tabUrl.match(/^https:\/\/[^/]+(\/(sites|teams|personal)\/[^/]+)?/i);
      sharepointTabs.push({
        id: tab.id,
        windowId: tab.windowId,
        title: tab.title || 'SharePoint Site',
        url: tabUrl,
        webUrl: reg?.webUrl || (match ? match[0] : tabUrl),
        active: tab.active
      });
    }
  }

  // Prefer /sites/ or /teams/ tabs over -my.sharepoint.com personal tabs
  sharepointTabs.sort((a, b) => {
    const score = (u) => (/\/(sites|teams)\//i.test(u) ? 2 : /-my\.sharepoint\./i.test(u) ? 0 : 1);
    return score(b.url) - score(a.url);
  });

  return { studioTabs, copilotTabs, sharepointTabs, flowTabs };
}

chrome.tabs.onRemoved.addListener(async (tabId) => {
  const studioFrames = await readSessionMap(STORAGE_KEYS.STUDIO_FRAMES);
  if (studioFrames[tabId]) {
    delete studioFrames[tabId];
    await writeSessionMap(STORAGE_KEYS.STUDIO_FRAMES, studioFrames);
  }
  const copilotTabs = await readSessionMap(STORAGE_KEYS.COPILOT_TABS);
  if (copilotTabs[tabId]) {
    delete copilotTabs[tabId];
    await writeSessionMap(STORAGE_KEYS.COPILOT_TABS, copilotTabs);
  }
  const spTabs = await readSessionMap(STORAGE_KEYS.SHAREPOINT_TABS);
  if (spTabs[tabId]) {
    delete spTabs[tabId];
    await writeSessionMap(STORAGE_KEYS.SHAREPOINT_TABS, spTabs);
  }
  const flowTabs = await readSessionMap(STORAGE_KEYS.FLOW_TABS);
  if (flowTabs[tabId]) {
    delete flowTabs[tabId];
    await writeSessionMap(STORAGE_KEYS.FLOW_TABS, flowTabs);
  }
});

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (!message || !message.type) return false;

  (async () => {
    switch (message.type) {
      case MESSAGE_TYPES.STUDIO_REGISTER: {
        const tabId = sender.tab?.id;
        const frameId = sender.frameId ?? 0;
        if (tabId) {
          const map = await readSessionMap(STORAGE_KEYS.STUDIO_FRAMES);
          const existing = map[tabId];
          if (!existing || existing.frameId === frameId || (message.score ?? 0) >= (existing.score ?? 0)) {
            map[tabId] = {
              frameId,
              score: message.score ?? 0,
              url: message.url || sender.url || '',
              capabilities: message.capabilities || {},
              updatedAt: Date.now()
            };
            await writeSessionMap(STORAGE_KEYS.STUDIO_FRAMES, map);
          }
        }
        sendResponse({ ok: true });
        return;
      }

      case MESSAGE_TYPES.COPILOT_REGISTER: {
        const tabId = sender.tab?.id;
        if (tabId) {
          const map = await readSessionMap(STORAGE_KEYS.COPILOT_TABS);
          map[tabId] = {
            frameId: sender.frameId ?? 0,
            url: message.url || sender.url || '',
            updatedAt: Date.now()
          };
          await writeSessionMap(STORAGE_KEYS.COPILOT_TABS, map);
        }
        sendResponse({ ok: true });
        return;
      }

      case MESSAGE_TYPES.SHAREPOINT_REGISTER: {
        const tabId = sender.tab?.id;
        if (tabId) {
          const map = await readSessionMap(STORAGE_KEYS.SHAREPOINT_TABS);
          map[tabId] = {
            url: message.url || sender.url || '',
            webUrl: message.webUrl || '',
            updatedAt: Date.now()
          };
          await writeSessionMap(STORAGE_KEYS.SHAREPOINT_TABS, map);
        }
        sendResponse({ ok: true });
        return;
      }

      case MESSAGE_TYPES.SHAREPOINT_EXECUTE_ACTION:
      case MESSAGE_TYPES.SHAREPOINT_GET_SITE_INFO: {
        const result = await sendToSharePointTab(message.tabId, message);
        sendResponse(result);
        return;
      }

      case MESSAGE_TYPES.FLOW_REGISTER: {
        const tabId = sender.tab?.id;
        if (tabId) {
          const map = await readSessionMap(STORAGE_KEYS.FLOW_TABS);
          map[tabId] = { url: message.url || sender.url || '', updatedAt: Date.now() };
          await writeSessionMap(STORAGE_KEYS.FLOW_TABS, map);
        }
        sendResponse({ ok: true });
        return;
      }

      case MESSAGE_TYPES.FLOW_IMPORT_PACKAGE: {
        const result = await sendToPowerAutomateTab(message.tabId, message);
        sendResponse(result);
        return;
      }

      case MESSAGE_TYPES.COPILOT_PLAN_CAPTURED: {
        const payload = {
          rawText: message.rawText || '',
          lang: message.lang || '',
          sourceUrl: sender.tab?.url || '',
          sourceTabId: sender.tab?.id || null,
          autoOpenStudio: Boolean(message.autoOpenStudio),
          capturedAt: Date.now()
        };
        await writeSessionMap(STORAGE_KEYS.LATEST_CAPTURE, payload);

        // Try opening the side panel on the sender's window if user clicked an inline Copilot button
        if (sender.tab?.windowId && chrome.sidePanel?.open) {
          try {
            await chrome.sidePanel.open({ windowId: sender.tab.windowId });
          } catch {
            // Side panel open requires user gesture; ignore if already open or restricted
          }
        }

        // Notify any open side panel immediately
        chrome.runtime.sendMessage({
          type: MESSAGE_TYPES.COPILOT_PLAN_CAPTURED,
          payload
        }).catch(() => {});

        sendResponse({ ok: true });
        return;
      }

      case MESSAGE_TYPES.GET_LATEST_CAPTURED: {
        const latest = await readSessionMap(STORAGE_KEYS.LATEST_CAPTURE);
        sendResponse({ ok: true, payload: latest?.rawText ? latest : null });
        return;
      }

      case MESSAGE_TYPES.GET_CONNECTED_TABS: {
        const connected = await listConnectedTabs();
        sendResponse({ ok: true, ...connected });
        return;
      }

      case MESSAGE_TYPES.COPILOT_INJECT_PROMPT: {
        let targetTabId = message.tabId;
        if (!targetTabId) {
          const { copilotTabs } = await listConnectedTabs();
          const preferred = copilotTabs.find((t) => t.active) || copilotTabs[0];
          if (!preferred) {
            sendResponse({ ok: false, error: 'No open Microsoft 365 Copilot tab found. Prompt copied to clipboard instead.' });
            return;
          }
          targetTabId = preferred.id;
        }

        try {
          const resp = await chrome.tabs.sendMessage(targetTabId, {
            type: MESSAGE_TYPES.COPILOT_INJECT_PROMPT,
            prompt: message.prompt,
            autoFocus: true
          });
          if (message.focusTab) {
            await chrome.tabs.update(targetTabId, { active: true });
          }
          sendResponse(resp || { ok: true });
        } catch (err) {
          sendResponse({ ok: false, error: `Could not inject into Copilot tab: ${err?.message}` });
        }
        return;
      }

      case MESSAGE_TYPES.STUDIO_EXECUTE_ACTION:
      case MESSAGE_TYPES.STUDIO_INSPECT:
      case MESSAGE_TYPES.STUDIO_READ_ERRORS:
      case MESSAGE_TYPES.STUDIO_TEST_SELECTORS:
      case MESSAGE_TYPES.STUDIO_START_PICKER: {
        const result = await sendToStudioTab(message.tabId, message);
        sendResponse(result);
        return;
      }

      case MESSAGE_TYPES.STUDIO_PICKER_RESULT: {
        // Relay picked selector from Studio content script to Side Panel
        chrome.runtime.sendMessage(message).catch(() => {});
        sendResponse({ ok: true });
        return;
      }

      default:
        sendResponse({ ok: false, error: `Unknown message type: ${message.type}` });
    }
  })();

  return true; // keep async response channel open
});
