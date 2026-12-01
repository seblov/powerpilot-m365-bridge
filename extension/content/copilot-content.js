(() => {
  if (window.__POWERPILOT_COPILOT_BRIDGE_INSTALLED__) return;
  window.__POWERPILOT_COPILOT_BRIDGE_INSTALLED__ = true;

  const ATTACHED_ATTR = 'data-powerpilot-attached';

  function showToast(text, durationMs = 3400) {
    const existing = document.querySelector('.powerpilot-toast');
    if (existing) existing.remove();

    const toast = document.createElement('div');
    toast.className = 'powerpilot-toast';
    toast.textContent = text;
    document.body.appendChild(toast);
    setTimeout(() => toast.remove(), durationMs);
  }

  /**
   * Recursively collect matching elements across document and open Shadow DOM roots.
   */
  function queryAllDeep(selector, root = document, results = []) {
    try {
      const matched = root.querySelectorAll(selector);
      for (const el of matched) results.push(el);
    } catch {
      // ignore
    }
    const all = root.querySelectorAll('*');
    for (const el of all) {
      if (el.shadowRoot) {
        queryAllDeep(selector, el.shadowRoot, results);
      }
    }
    return results;
  }

  /**
   * Classify whether a code block looks like a PowerPilot JSON Action Plan, Power Apps YAML, or Power Fx.
   */
  function classifyCodeBlock(preEl) {
    const codeEl = preEl.querySelector('code') || preEl;
    const text = (codeEl.textContent || '').trim();
    if (text.length < 18) return null;

    const classStr = `${preEl.className || ''} ${codeEl.className || ''}`.toLowerCase();

    // 1. PowerPilot JSON Action Plan
    if (
      /"powerpilot"\s*:/.test(text) ||
      (/"(steps|actions)"\s*:\s*\[/.test(text) &&
        /"(paste_yaml|set_property|create_screen|create_sharepoint_list|create_powerautomate_flow|manual_step|insert_control|rename_control)"/.test(text))
    ) {
      return {
        kind: 'plan',
        label: 'PowerPilot Action Plan',
        lang: 'powerpilot',
        meta: 'Ready for Power Apps Studio'
      };
    }

    // 2. Power Apps YAML snippet (Paste Code)
    if (
      /(^|\n)\s*Control\s*:\s*[A-Za-z0-9_/@.-]+/m.test(text) &&
      (/(^|\n)\s*Properties\s*:/m.test(text) || /(^|\n)\s*-\s+[A-Za-z_][A-Za-z0-9_ ]*\s*:/m.test(text))
    ) {
      return {
        kind: 'yaml',
        label: 'Power Apps YAML',
        lang: 'yaml',
        meta: 'Paste Code layout detected'
      };
    }

    // 3. Explicit Power Fx code fence
    if (
      /language-(powerfx|fx)/.test(classStr) ||
      /^\s*(Filter|Patch|ClearCollect|LookUp|SortByColumns|With|UpdateContext|Set|Navigate|IfError)\s*\(/.test(text)
    ) {
      return {
        kind: 'powerfx',
        label: 'Power Fx Formula',
        lang: 'powerfx',
        meta: 'Formula Bar snippet'
      };
    }

    return null;
  }

  function attachActionBar(preEl, info) {
    const bar = document.createElement('div');
    bar.className = 'powerpilot-code-bar';

    const left = document.createElement('div');
    left.className = 'powerpilot-code-bar__left';

    const badge = document.createElement('span');
    badge.className = 'powerpilot-code-bar__badge';
    badge.textContent = `⚡ ${info.label}`;

    const meta = document.createElement('span');
    meta.className = 'powerpilot-code-bar__meta';
    meta.textContent = info.meta;

    left.appendChild(badge);
    left.appendChild(meta);

    const actions = document.createElement('div');
    actions.className = 'powerpilot-code-bar__actions';

    const sendBtn = document.createElement('button');
    sendBtn.type = 'button';
    sendBtn.className = 'powerpilot-btn powerpilot-btn--primary';
    sendBtn.textContent = 'Send to Power Apps Studio';
    sendBtn.addEventListener('click', async (e) => {
      e.preventDefault();
      e.stopPropagation();

      // Always read the latest streamed text at click time!
      const codeEl = preEl.querySelector('code') || preEl;
      const latestText = (codeEl.textContent || '').trim();
      if (!latestText) {
        showToast('Code block is empty.');
        return;
      }

      sendBtn.textContent = 'Sent ✓';
      setTimeout(() => {
        sendBtn.textContent = 'Send to Power Apps Studio';
      }, 1800);

      chrome.runtime.sendMessage(
        {
          type: 'POWERPILOT_COPILOT_PLAN_CAPTURED',
          rawText: latestText,
          lang: info.lang
        },
        () => {
          showToast('⚡ Sent to PowerPilot Side Panel! Open your make.powerapps.com tab to validate & run.');
        }
      );
    });

    const copyBtn = document.createElement('button');
    copyBtn.type = 'button';
    copyBtn.className = 'powerpilot-btn';
    copyBtn.textContent = 'Copy';
    copyBtn.addEventListener('click', async (e) => {
      e.preventDefault();
      e.stopPropagation();
      const codeEl = preEl.querySelector('code') || preEl;
      try {
        await navigator.clipboard.writeText((codeEl.textContent || '').trim());
        copyBtn.textContent = 'Copied ✓';
        setTimeout(() => {
          copyBtn.textContent = 'Copy';
        }, 1400);
      } catch {
        showToast('Clipboard copy blocked; select text manually.');
      }
    });

    actions.appendChild(copyBtn);
    actions.appendChild(sendBtn);
    bar.appendChild(left);
    bar.appendChild(actions);

    preEl.setAttribute(ATTACHED_ATTR, info.kind);
    if (preEl.parentNode) {
      preEl.parentNode.insertBefore(bar, preEl);
    }
  }

  function scanCopilotCodeBlocks() {
    const preElements = queryAllDeep('pre');
    for (const pre of preElements) {
      if (pre.getAttribute(ATTACHED_ATTR)) continue;
      const info = classifyCodeBlock(pre);
      if (info) {
        attachActionBar(pre, info);
      }
    }
  }

  function isVisible(el) {
    if (!el || typeof el.getBoundingClientRect !== 'function') return false;
    const style = window.getComputedStyle(el);
    if (style.display === 'none' || style.visibility === 'hidden') return false;
    const r = el.getBoundingClientRect();
    return r.width > 40 && r.height > 16;
  }

  function findCopilotPromptInput() {
    const selectors = [
      '#m365-chat-editor-target-element',
      '[data-testid*="chat-input" i] [contenteditable="true"]',
      '[contenteditable="true"][role="textbox"]',
      'textarea[placeholder*="Message" i]',
      'textarea[aria-label*="Copilot" i]',
      'textarea[aria-label*="Message" i]',
      '[role="textbox"][aria-label*="Message" i]',
      '[role="textbox"][contenteditable="true"]'
    ];

    for (const sel of selectors) {
      const matches = queryAllDeep(sel).filter(isVisible);
      if (matches.length > 0) return matches[matches.length - 1];
    }
    return null;
  }

  async function injectPromptIntoCopilot(promptText) {
    const input = findCopilotPromptInput();
    if (!input) {
      try {
        await navigator.clipboard.writeText(promptText);
        showToast('📋 Copilot chat box not detected automatically — prompt copied to clipboard! Press Ctrl+V.');
        return { ok: true, method: 'clipboard-fallback' };
      } catch {
        return { ok: false, error: 'Could not locate M365 Copilot chat input box.' };
      }
    }

    input.focus();

    if (input.tagName === 'TEXTAREA' || input.tagName === 'INPUT') {
      const proto = input.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
      const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
      if (setter) setter.call(input, promptText);
      else input.value = promptText;
      input.dispatchEvent(new Event('input', { bubbles: true }));
      input.dispatchEvent(new Event('change', { bubbles: true }));
      showToast('⚡ PowerPilot prompt loaded into M365 Copilot — review and press Enter!');
      return { ok: true, method: 'textarea-value' };
    }

    // Rich contenteditable editor (Lexical / Slate / Fluent Editor used by m365.cloud.microsoft)
    try {
      const selection = window.getSelection();
      const range = document.createRange();
      range.selectNodeContents(input);
      selection.removeAllRanges();
      selection.addRange(range);

      const inserted = document.execCommand('insertText', false, promptText);
      if (!inserted || !(input.textContent || '').includes(promptText.slice(0, 20))) {
        // Fallback: synthetic ClipboardEvent paste (Lexical natively parses paste events!)
        const dt = new DataTransfer();
        dt.setData('text/plain', promptText);
        input.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      }
    } catch {
      input.textContent = promptText;
      input.dispatchEvent(new InputEvent('input', { bubbles: true, data: promptText }));
    }

    showToast('⚡ PowerPilot prompt loaded into M365 Copilot — review and press Enter!');
    return { ok: true, method: 'contenteditable' };
  }

  // Register this M365 Copilot tab with background.js
  chrome.runtime.sendMessage({
    type: 'POWERPILOT_COPILOT_REGISTER',
    url: location.href
  }).catch(() => {});

  // Listen for prompt injection requests from Side Panel
  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || msg.type !== 'POWERPILOT_COPILOT_INJECT_PROMPT') return false;
    injectPromptIntoCopilot(msg.prompt || '').then(sendResponse);
    return true;
  });

  // Watch for streamed M365 Copilot responses
  let scanTimer = null;
  const scheduleScan = () => {
    clearTimeout(scanTimer);
    scanTimer = setTimeout(scanCopilotCodeBlocks, 600);
  };

  scanCopilotCodeBlocks();
  const obs = new MutationObserver(scheduleScan);
  if (document.body) {
    obs.observe(document.body, { childList: true, subtree: true, characterData: true });
  }
})();
