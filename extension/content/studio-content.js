(() => {
  if (window.__POWERPILOT_STUDIO_CONTENT_INSTALLED__) return;
  window.__POWERPILOT_STUDIO_CONTENT_INSTALLED__ = true;

  const MAIN_CHANNEL = '__POWERPILOT_MAIN_BRIDGE__';
  const STORAGE_CUSTOM_SELECTORS = 'powerpilot_custom_selectors';

  const DEFAULT_SELECTORS = {
    treeViewRoot: [
      '[data-test-id="tree-view"]',
      '[aria-label*="Tree view" i][role="tree"]',
      '[role="tree"][aria-label*="App" i]',
      '.appmagic-treeview [role="tree"]',
      '[role="tree"]'
    ],
    treeItem: [
      '[role="treeitem"]',
      '[data-test-id*="tree-item"]',
      '.ms-TreeView-item'
    ],
    propertyDropdown: [
      '#powerapps-property-combo-box',
      '[data-test-id="property-combo-box"]',
      '[data-control-part="formula-bar"] [role="combobox"]',
      '[aria-label*="Property list" i]',
      '[aria-label*="Select a property" i]',
      '[aria-label="Property" i]',
      'input[aria-label*="property" i]',
      'button[aria-label*="property" i]'
    ],
    formulaEditor: [
      '[data-test-id="formula-bar"] .monaco-editor',
      '.formula-bar .monaco-editor',
      '#formulaBar .monaco-editor',
      '.monaco-editor'
    ],
    newScreenButton: [
      '[data-test-id="new-screen-button"]',
      'button[aria-label*="New screen" i]',
      'button[title*="New screen" i]',
      '[role="menuitem"][aria-label*="New screen" i]'
    ],
    insertButton: [
      '[data-test-id="insert-menu-button"]',
      'button[aria-label="Insert" i]',
      'button[title="Insert" i]'
    ],
    appCheckerButton: [
      '[data-test-id="app-checker-button"]',
      'button[aria-label*="App checker" i]',
      'button[title*="App checker" i]'
    ]
  };

  let customSelectors = {};
  let pickerCleanup = null;

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  async function loadCustomSelectors() {
    try {
      const res = await chrome.storage.local.get(STORAGE_CUSTOM_SELECTORS);
      customSelectors = res[STORAGE_CUSTOM_SELECTORS] || {};
    } catch {
      customSelectors = {};
    }
  }

  function getSelectorList(key) {
    const custom = customSelectors[key];
    const defaults = DEFAULT_SELECTORS[key] || [];
    if (custom && typeof custom === 'string' && custom.trim()) {
      return [custom.trim(), ...defaults];
    }
    return defaults;
  }

  function isVisible(el) {
    if (!el || typeof el.getBoundingClientRect !== 'function') return false;
    const style = window.getComputedStyle(el);
    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') {
      return false;
    }
    const rect = el.getBoundingClientRect();
    return rect.width > 2 && rect.height > 2;
  }

  function queryFirstVisible(selectors, root = document) {
    for (const sel of selectors) {
      try {
        const list = root.querySelectorAll(sel);
        for (const el of list) {
          if (isVisible(el)) return { el, selector: sel };
        }
      } catch {
        // ignore invalid custom selector
      }
    }
    return { el: null, selector: null };
  }

  async function waitFor(fn, timeoutMs = 4500, intervalMs = 120) {
    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
      const val = fn();
      if (val) return val;
      await sleep(intervalMs);
    }
    return null;
  }

  function simulateClick(el) {
    if (!el) return;
    el.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    const rect = el.getBoundingClientRect();
    const clientX = rect.left + Math.max(2, rect.width / 2);
    const clientY = rect.top + Math.max(2, rect.height / 2);
    const opts = { bubbles: true, cancelable: true, view: window, clientX, clientY, button: 0, buttons: 1 };

    el.dispatchEvent(new PointerEvent('pointerdown', opts));
    el.dispatchEvent(new MouseEvent('mousedown', opts));
    el.focus?.();
    el.dispatchEvent(new PointerEvent('pointerup', { ...opts, buttons: 0 }));
    el.dispatchEvent(new MouseEvent('mouseup', { ...opts, buttons: 0 }));
    el.dispatchEvent(new MouseEvent('click', { ...opts, buttons: 0 }));
  }

  function simulateRightClick(el) {
    if (!el) return;
    el.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    const rect = el.getBoundingClientRect();
    const clientX = rect.left + Math.max(4, rect.width / 2);
    const clientY = rect.top + Math.max(4, rect.height / 2);
    const opts = { bubbles: true, cancelable: true, view: window, clientX, clientY, button: 2, buttons: 2 };

    el.dispatchEvent(new PointerEvent('pointerdown', opts));
    el.dispatchEvent(new MouseEvent('mousedown', opts));
    el.dispatchEvent(new MouseEvent('mouseup', { ...opts, buttons: 0 }));
    el.dispatchEvent(new MouseEvent('contextmenu', opts));
  }

  function setNativeInputValue(input, value) {
    const proto = input.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
    if (setter) {
      setter.call(input, value);
    } else {
      input.value = value;
    }
    input.dispatchEvent(new Event('input', { bubbles: true }));
    input.dispatchEvent(new Event('change', { bubbles: true }));
  }

  function sendKey(el, key, { ctrlKey = false, shiftKey = false, keyCode = 0 } = {}) {
    const code = key.length === 1 ? `Key${key.toUpperCase()}` : key;
    const opts = { key, code, keyCode, which: keyCode, ctrlKey, shiftKey, bubbles: true, cancelable: true };
    el.dispatchEvent(new KeyboardEvent('keydown', opts));
    el.dispatchEvent(new KeyboardEvent('keypress', opts));
    el.dispatchEvent(new KeyboardEvent('keyup', opts));
  }

  /**
   * Communicate with studio-main-bridge.js in the MAIN world.
   */
  function callMainBridge(command, payload = {}, timeoutMs = 1500) {
    return new Promise((resolve) => {
      const reqId = `pp_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
      const timer = setTimeout(() => {
        window.removeEventListener('message', onMsg);
        resolve({ ok: false, timeout: true, reason: 'MAIN bridge timed out.' });
      }, timeoutMs);

      function onMsg(event) {
        if (event.source !== window) return;
        const data = event.data;
        if (!data || data.channel !== MAIN_CHANNEL || data.direction !== 'from-main' || data.reqId !== reqId) {
          return;
        }
        clearTimeout(timer);
        window.removeEventListener('message', onMsg);
        resolve(data);
      }

      window.addEventListener('message', onMsg);
      window.postMessage(
        {
          channel: MAIN_CHANNEL,
          direction: 'to-main',
          reqId,
          command,
          ...payload
        },
        '*'
      );
    });
  }

  /**
   * Find the Formula Bar Monaco editor DOM container (avoiding read-only View Code dialogs).
   */
  function findFormulaBarDom() {
    const selectors = getSelectorList('formulaEditor');
    for (const sel of selectors) {
      try {
        const list = document.querySelectorAll(sel);
        for (const el of list) {
          if (!isVisible(el)) continue;
          if (el.closest('[role="dialog"], .ms-Dialog, .ms-Modal')) continue;
          return { el, selector: sel };
        }
      } catch {
        // ignore
      }
    }
    return { el: null, selector: null };
  }

  /**
   * Locate the Property Dropdown combobox (supports spatial proximity fallback left of Formula Bar!).
   */
  function findPropertyDropdown() {
    const direct = queryFirstVisible(getSelectorList('propertyDropdown'));
    if (direct.el) return direct;

    // Spatial heuristic: find a visible combobox/button/input sitting immediately to the left of the Monaco formula bar
    const { el: monaco } = findFormulaBarDom();
    if (monaco) {
      const mRect = monaco.getBoundingClientRect();
      const candidates = document.querySelectorAll('[role="combobox"], input, button');
      let best = null;
      let bestDist = Infinity;
      for (const el of candidates) {
        if (!isVisible(el)) continue;
        const r = el.getBoundingClientRect();
        const sameRow = Math.abs(r.top + r.height / 2 - (mRect.top + Math.min(mRect.height, 40) / 2)) < 40;
        const isLeft = r.right <= mRect.left + 12 && mRect.left - r.right < 220;
        if (sameRow && isLeft && r.width >= 60) {
          const dist = Math.abs(mRect.left - r.right);
          if (dist < bestDist) {
            bestDist = dist;
            best = el;
          }
        }
      }
      if (best) return { el: best, selector: 'spatial-left-of-monaco' };
    }

    return { el: null, selector: null };
  }

  function extractTreeItemName(itemEl) {
    // Prefer dedicated label spans inside tree items so badges/tooltips/button text don't pollute the control name
    const labelEl = itemEl.querySelector(
      '[data-test-id*="label"], [class*="label" i], [class*="name" i], [class*="title" i], span[title]'
    );
    const raw =
      labelEl?.getAttribute('title') ||
      labelEl?.textContent ||
      itemEl.getAttribute('aria-label') ||
      itemEl.textContent ||
      '';
    return raw.replace(/\s+/g, ' ').trim();
  }

  function getTreeItems() {
    const { el: treeRoot } = queryFirstVisible(getSelectorList('treeViewRoot'));
    const scope = treeRoot || document;
    const itemEls = Array.from(scope.querySelectorAll(getSelectorList('treeItem').join(','))).filter(isVisible);

    return itemEls.map((el) => {
      const name = extractTreeItemName(el);
      const level = parseInt(el.getAttribute('aria-level') || '1', 10) || 1;
      const selected = el.getAttribute('aria-selected') === 'true' || el.classList.contains('is-selected');
      const expandedAttr = el.getAttribute('aria-expanded');
      return {
        el,
        name,
        level,
        selected,
        expanded: expandedAttr === 'true' ? true : expandedAttr === 'false' ? false : null
      };
    });
  }

  async function ensureTreeViewOpen() {
    if (getTreeItems().length > 0) return true;
    // Try clicking the left navigation rail "Tree view" button
    const treeRailBtn = queryFirstVisible([
      'button[aria-label*="Tree view" i]',
      'button[title*="Tree view" i]',
      '[data-test-id="tree-view-nav-button"]'
    ]).el;
    if (treeRailBtn) {
      simulateClick(treeRailBtn);
      await waitFor(() => getTreeItems().length > 0, 2500);
    }
    return getTreeItems().length > 0;
  }

  function matchControlName(itemName, targetName) {
    const a = itemName.trim().toLowerCase();
    const b = targetName.trim().toLowerCase();
    if (!a || !b) return false;
    if (a === b) return true;
    // Power Apps sometimes appends accessibility hints like "scrHome, Screen" or "btnSave (Button)"
    if (a.startsWith(`${b},`) || a.startsWith(`${b} (`) || a.startsWith(`${b} `)) return true;
    return false;
  }

  async function findTreeItemWithExpand(controlName) {
    await ensureTreeViewOpen();

    for (let pass = 0; pass < 4; pass++) {
      const items = getTreeItems();
      const exact = items.find((i) => i.name.trim().toLowerCase() === controlName.trim().toLowerCase());
      if (exact) return exact;
      const fuzzy = items.find((i) => matchControlName(i.name, controlName));
      if (fuzzy) return fuzzy;

      // Expand collapsed tree nodes to reveal children
      const collapsed = items.filter((i) => i.expanded === false);
      if (collapsed.length === 0) break;

      for (const node of collapsed) {
        const chevron = node.el.querySelector('button[aria-expanded="false"], [class*="chevron" i], [class*="expand" i]');
        simulateClick(chevron || node.el);
        await sleep(80);
      }
      await sleep(220);
    }

    return null;
  }

  async function actionSelectControl(controlName) {
    if (!controlName) return { ok: false, error: 'Control name is required.' };
    const found = await findTreeItemWithExpand(controlName);
    if (!found) {
      const available = getTreeItems().slice(0, 25).map((i) => i.name);
      return {
        ok: false,
        error: `Control '${controlName}' not found in Tree View. Visible controls: ${available.join(', ') || '(none)'}`
      };
    }

    simulateClick(found.el);
    await sleep(220);
    return { ok: true, selectedControl: found.name };
  }

  function getActivePropertyText(propEl) {
    if (!propEl) return '';
    return (
      propEl.value ||
      propEl.getAttribute('value') ||
      propEl.textContent ||
      propEl.getAttribute('aria-label') ||
      ''
    ).trim();
  }

  async function actionSelectProperty(propertyName) {
    if (!propertyName) return { ok: false, error: 'Property name is required.' };
    const { el: propEl } = findPropertyDropdown();
    if (!propEl) {
      return {
        ok: false,
        error: 'Could not locate Power Apps Studio Property Dropdown. Use the Selector Calibrator in the Side Panel to pick it.'
      };
    }

    const current = getActivePropertyText(propEl);
    if (current.toLowerCase() === propertyName.trim().toLowerCase()) {
      return { ok: true, property: current, alreadySelected: true };
    }

    simulateClick(propEl);
    await sleep(250);

    // If combobox contains a text input, try typing to filter options
    const filterInput = propEl.tagName === 'INPUT' ? propEl : propEl.querySelector('input');
    if (filterInput && !filterInput.readOnly && !filterInput.disabled) {
      filterInput.focus();
      setNativeInputValue(filterInput, propertyName);
      await sleep(200);
    }

    const option = await waitFor(() => {
      const opts = Array.from(
        document.querySelectorAll('[role="option"], [role="menuitem"], [role="listbox"] li, [role="listbox"] button, .ms-ComboBox-option')
      ).filter(isVisible);

      const exact = opts.find((o) => o.textContent.trim().toLowerCase() === propertyName.trim().toLowerCase());
      if (exact) return exact;
      return opts.find((o) => o.textContent.trim().toLowerCase().startsWith(propertyName.trim().toLowerCase()));
    }, 3000);

    if (!option) {
      // Close dropdown cleanly
      sendKey(propEl, 'Escape', { keyCode: 27 });
      return {
        ok: false,
        error: `Property '${propertyName}' was not found in the active control's property list.`
      };
    }

    simulateClick(option);
    await sleep(300);
    return { ok: true, property: option.textContent.trim() };
  }

  async function readFormulaText() {
    const mainResp = await callMainBridge('GET_MONACO_STATE');
    if (mainResp.ok && mainResp.found) {
      return { ok: true, value: mainResp.value, markers: mainResp.markers || [], method: mainResp.method };
    }

    // Fallback: extract text from visible Monaco lines
    const { el: monaco } = findFormulaBarDom();
    if (!monaco) return { ok: false, value: '', markers: [] };
    const lines = Array.from(monaco.querySelectorAll('.view-line')).map((l) => l.textContent.replace(/\u00A0/g, ' '));
    return { ok: true, value: lines.join('\n'), markers: [], method: 'dom-view-lines' };
  }

  async function actionSetFormula(formula) {
    const cleanFormula = typeof formula === 'string' ? formula : String(formula ?? '');

    // Strategy 1: Direct MAIN world Monaco API (preserves Undo + immediate Power Fx compilation!)
    const mainSet = await callMainBridge('SET_MONACO_VALUE', { value: cleanFormula });
    if (mainSet.ok) {
      await sleep(350);
      const markersResp = await callMainBridge('GET_MONACO_MARKERS');
      return {
        ok: true,
        method: `monaco-api (${mainSet.method})`,
        markers: markersResp.markers || []
      };
    }

    // Strategy 2: Reliable DOM / ClipboardEvent injection into Monaco's hidden textarea.inputarea
    const { el: monaco } = findFormulaBarDom();
    if (!monaco) {
      return {
        ok: false,
        error: 'Could not locate the Monaco Formula Bar. Ensure a control or App is selected and the Formula Bar is visible.'
      };
    }

    simulateClick(monaco);
    await sleep(150);

    const textarea = monaco.querySelector('textarea.inputarea, textarea');
    if (!textarea) {
      return { ok: false, error: 'Monaco Formula Bar textarea.inputarea not found.' };
    }

    textarea.focus();
    await sleep(80);

    // Select all existing formula text
    sendKey(textarea, 'a', { ctrlKey: true, keyCode: 65 });
    try {
      document.execCommand('selectAll');
    } catch {
      // ignore
    }
    await sleep(80);

    // Inject via synthetic Paste event (Monaco natively parses ClipboardEvent paste!)
    let pasted = false;
    try {
      const dt = new DataTransfer();
      dt.setData('text/plain', cleanFormula);
      const pasteEv = new ClipboardEvent('paste', {
        clipboardData: dt,
        bubbles: true,
        cancelable: true
      });
      textarea.dispatchEvent(pasteEv);
      pasted = true;
    } catch {
      pasted = false;
    }

    await sleep(180);

    // Fallback to execCommand('insertText') if Monaco didn't reflect the synthetic paste
    const afterPaste = await readFormulaText();
    if (!pasted || (cleanFormula.trim() && !afterPaste.value.includes(cleanFormula.trim().slice(0, 12)))) {
      textarea.focus();
      sendKey(textarea, 'a', { ctrlKey: true, keyCode: 65 });
      try {
        document.execCommand('insertText', false, cleanFormula);
      } catch {
        setNativeInputValue(textarea, cleanFormula);
      }
      await sleep(180);
    }

    // Dismiss IntelliSense popup if open
    sendKey(textarea, 'Escape', { keyCode: 27 });
    await sleep(250);

    const markersResp = await callMainBridge('GET_MONACO_MARKERS');
    return {
      ok: true,
      method: 'monaco-textarea-paste',
      markers: markersResp.markers || []
    };
  }

  async function writeClipboardReliable(text) {
    // 1. Modern async Clipboard API (requires frame focus)
    try {
      window.focus();
      await navigator.clipboard.writeText(text);
      return true;
    } catch {
      // 2. Fallback via temporary offscreen textarea + execCommand('copy')
      try {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.style.position = 'fixed';
        ta.style.left = '-9999px';
        ta.style.top = '0';
        ta.setAttribute('readonly', '');
        document.body.appendChild(ta);
        ta.focus();
        ta.select();
        const ok = document.execCommand('copy');
        ta.remove();
        return ok;
      } catch {
        return false;
      }
    }
  }

  async function openTreeItemContextMenu(treeItemEl) {
    // Try clicking inline "..." / "More actions" button inside the Tree View item first
    treeItemEl.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
    treeItemEl.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }));
    await sleep(120);

    const moreBtn = treeItemEl.querySelector(
      'button[aria-label*="More" i], button[title*="More" i], button[aria-label*="actions" i], button[data-test-id*="more" i]'
    );
    if (moreBtn && isVisible(moreBtn)) {
      simulateClick(moreBtn);
    } else {
      simulateRightClick(treeItemEl);
    }

    const menu = await waitFor(
      () => document.querySelector('[role="menu"], .ms-ContextualMenu-list, .fui-MenuList'),
      2500
    );
    return menu;
  }

  function findMenuItemByText(labels) {
    const normalizedTargets = labels.map((l) => l.toLowerCase());
    const items = Array.from(
      document.querySelectorAll('[role="menuitem"], [role="menuitemcheckbox"], .ms-ContextualMenu-link, .fui-MenuItem')
    ).filter(isVisible);

    // Exact match first
    for (const target of normalizedTargets) {
      const exact = items.find((i) => i.textContent.replace(/\s+/g, ' ').trim().toLowerCase() === target);
      if (exact) return exact;
    }
    // Starts-with / contains match
    for (const target of normalizedTargets) {
      const partial = items.find((i) => i.textContent.replace(/\s+/g, ' ').trim().toLowerCase().includes(target));
      if (partial) return partial;
    }
    return null;
  }

  function detectStudioToastError() {
    const toasts = Array.from(
      document.querySelectorAll('[role="alert"], [role="status"], .ms-MessageBar, .fui-Toast, [class*="toast" i], [class*="notification" i]')
    ).filter(isVisible);

    for (const t of toasts) {
      const txt = t.textContent.replace(/\s+/g, ' ').trim();
      if (/something(?:'s| is) wrong|pa1001|clipboard doesn't contain|invalid yaml|could not paste|unable to paste/i.test(txt)) {
        return txt;
      }
    }
    return null;
  }

  async function actionPasteYaml(target, yaml, clipboardPreloaded = false) {
    if (!yaml || !yaml.trim()) {
      return { ok: false, error: 'YAML payload is empty.' };
    }

    let targetItem = null;
    if (target) {
      const selRes = await actionSelectControl(target);
      if (!selRes.ok) return selRes;
      targetItem = await findTreeItemWithExpand(target);
    } else {
      targetItem = getTreeItems().find((i) => i.selected) || getTreeItems()[1] || getTreeItems()[0];
    }

    if (!targetItem) {
      return { ok: false, error: 'No target screen or container selected in Tree View for Paste Code.' };
    }

    const beforeNames = new Set(getTreeItems().map((i) => i.name));
    const copied = (await writeClipboardReliable(yaml)) || clipboardPreloaded;
    if (!copied) {
      return {
        ok: false,
        error: 'Could not write YAML to clipboard. Make sure the Power Apps Studio tab is focused and clipboard access is allowed.'
      };
    }

    let triggered = false;
    const menu = await openTreeItemContextMenu(targetItem.el);
    if (menu) {
      // Case 1: Direct "Paste code" item
      let pasteCodeItem = findMenuItemByText(['Paste code']);
      if (pasteCodeItem) {
        simulateClick(pasteCodeItem);
        triggered = true;
      } else {
        // Case 2: Nested "Paste" submenu -> "Paste code"
        const pasteParent = findMenuItemByText(['Paste']);
        if (pasteParent) {
          pasteParent.dispatchEvent(new MouseEvent('mouseenter', { bubbles: true }));
          pasteParent.dispatchEvent(new MouseEvent('mouseover', { bubbles: true }));
          simulateClick(pasteParent);
          await sleep(300);

          pasteCodeItem = await waitFor(() => findMenuItemByText(['Paste code']), 1800);
          if (pasteCodeItem) {
            simulateClick(pasteCodeItem);
            triggered = true;
          }
        }
      }
    }

    // Fallback: focus target tree item and trigger Ctrl+V / paste event
    if (!triggered) {
      sendKey(document.body, 'Escape', { keyCode: 27 });
      simulateClick(targetItem.el);
      await sleep(120);
      try {
        const dt = new DataTransfer();
        dt.setData('text/plain', yaml);
        targetItem.el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      } catch {
        // ignore
      }
      sendKey(targetItem.el, 'v', { ctrlKey: true, keyCode: 86 });
      triggered = true;
    }

    // Wait for Power Apps Studio to parse and render pasted controls (or show an error toast)
    let addedControls = [];
    let toastError = null;
    const deadline = Date.now() + 4000;
    while (Date.now() < deadline) {
      await sleep(250);
      toastError = detectStudioToastError();
      if (toastError) break;

      const afterItems = getTreeItems();
      const diff = afterItems.filter((i) => !beforeNames.has(i.name)).map((i) => i.name);
      if (diff.length > 0) {
        addedControls = diff;
        break;
      }
    }

    if (toastError) {
      return {
        ok: false,
        error: `Power Apps Studio rejected the pasted YAML: "${toastError}"`,
        addedControls
      };
    }

    return {
      ok: true,
      target: targetItem.name,
      addedControls,
      note:
        addedControls.length > 0
          ? `Pasted ${addedControls.length} control(s): ${addedControls.join(', ')}`
          : 'Paste command dispatched. If controls did not appear, verify clipboard permission is Allowed for make.powerapps.com (and try Ctrl+V directly — YAML is already on your clipboard!).'
    };
  }

  async function actionRenameControl(from, to) {
    if (!from || !to) return { ok: false, error: 'Both "from" and "to" names are required to rename.' };
    if (from.trim().toLowerCase() === to.trim().toLowerCase()) {
      return { ok: true, renamedFrom: from, renamedTo: to, alreadyNamed: true };
    }

    const found = await findTreeItemWithExpand(from);
    if (!found) {
      return { ok: false, error: `Control '${from}' not found in Tree View to rename.` };
    }

    simulateClick(found.el);
    await sleep(150);

    const menu = await openTreeItemContextMenu(found.el);
    if (!menu) {
      return { ok: false, error: `Could not open context menu for '${from}'.` };
    }

    const renameItem = findMenuItemByText(['Rename']);
    if (!renameItem) {
      sendKey(document.body, 'Escape', { keyCode: 27 });
      return { ok: false, error: `No 'Rename' option found in context menu for '${from}'.` };
    }

    simulateClick(renameItem);
    const input = await waitFor(
      () => {
        const active = document.activeElement;
        if (active && (active.tagName === 'INPUT' || active.getAttribute('contenteditable') === 'true')) {
          return active;
        }
        return document.querySelector('[role="tree"] input, [role="treeitem"] input');
      },
      2500
    );

    if (!input) {
      return { ok: false, error: 'Rename input field did not appear in Tree View.' };
    }

    setNativeInputValue(input, to.trim());
    await sleep(120);
    sendKey(input, 'Enter', { keyCode: 13 });
    input.blur?.();
    await sleep(300);

    return { ok: true, renamedFrom: from, renamedTo: to.trim() };
  }

  function findNewScreenLayoutOption(layout, newScreenBtn) {
    const targets = Array.from(new Set([layout, 'Blank'].filter(Boolean).map((s) => s.trim().toLowerCase())));

    // 1. Standard Fluent menu item
    const menuMatch = findMenuItemByText(targets);
    if (menuMatch && menuMatch !== newScreenBtn) return menuMatch;

    // 2. Popover / Callout / Flyout template tiles (modern Power Apps Studio renders screen layouts as buttons/listitems)
    const surfaces = Array.from(
      document.querySelectorAll(
        '[role="menu"], [role="listbox"], [role="dialog"], .ms-Callout, .fui-PopoverSurface, [class*="callout" i], [class*="popover" i], [class*="flyout" i], [class*="newScreen" i]'
      )
    ).filter(isVisible);

    const scopes = surfaces.length > 0 ? surfaces : [document];
    for (const scope of scopes) {
      const clickables = Array.from(
        scope.querySelectorAll('button, [role="button"], [role="menuitem"], [role="option"], [role="listitem"]')
      ).filter((el) => el !== newScreenBtn && isVisible(el));

      for (const target of targets) {
        const exact = clickables.find((el) => {
          const text = (el.textContent || '').replace(/\s+/g, ' ').trim().toLowerCase();
          const aria = (el.getAttribute('aria-label') || el.getAttribute('title') || '').trim().toLowerCase();
          return text === target || aria === target;
        });
        if (exact) return exact;
      }

      for (const target of targets) {
        const partial = clickables.find((el) => {
          const text = (el.textContent || '').replace(/\s+/g, ' ').trim().toLowerCase();
          const aria = (el.getAttribute('aria-label') || el.getAttribute('title') || '').trim().toLowerCase();
          return (text && text.length < 40 && text.includes(target)) || (aria && aria.includes(target));
        });
        if (partial) return partial;
      }
    }

    return null;
  }

  async function actionCreateScreen(name, layout = 'Blank', skipIfExists = true) {
    await ensureTreeViewOpen();
    if (skipIfExists && name) {
      const existing = await findTreeItemWithExpand(name);
      if (existing) {
        simulateClick(existing.el);
        await sleep(200);
        return { ok: true, screenName: existing.name, skipped: true, note: `Screen '${existing.name}' already exists; selected it.` };
      }
    }

    const beforeNames = new Set(getTreeItems().map((i) => i.name));
    const { el: newScreenBtn } = queryFirstVisible(getSelectorList('newScreenButton'));
    if (!newScreenBtn) {
      return {
        ok: false,
        error: 'Could not locate the "New screen" button. Use the Selector Calibrator in the Side Panel to pick it.'
      };
    }

    simulateClick(newScreenBtn);
    await sleep(350);

    // Choose layout from dropdown menu / flyout popover if one opened
    const layoutOption = await waitFor(
      () => findNewScreenLayoutOption(layout, newScreenBtn),
      2800
    );
    if (layoutOption) {
      simulateClick(layoutOption);
    }

    // Wait for new screen item to appear in Tree View (Studio can take 5-8s when heavier screens exist)
    const createdName = await waitFor(() => {
      const items = getTreeItems();
      const added = items.filter((i) => !beforeNames.has(i.name));
      if (added.length === 0) return null;
      // Prefer explicit ScreenN or top-level item (ignore child containers auto-added inside template screens)
      const screenLike = added.find((i) => /^screen\d+/i.test(i.name)) || added.find((i) => i.level <= 2) || added[0];
      return screenLike ? screenLike.name : null;
    }, 8000);

    if (!createdName) {
      return {
        ok: false,
        error: 'Clicked New Screen, but no new screen appeared in Tree View within 8 seconds. (Tip: create/rename the screen manually, mark this step ✓ done, and continue.)'
      };
    }

    if (name && name.trim() && createdName.toLowerCase() !== name.trim().toLowerCase()) {
      await sleep(350);
      const renameRes = await actionRenameControl(createdName, name.trim());
      if (!renameRes.ok) {
        return {
          ok: true,
          screenName: createdName,
          warning: `Created screen '${createdName}', but auto-rename to '${name}' failed: ${renameRes.error}`
        };
      }
      return { ok: true, screenName: name.trim(), originalName: createdName };
    }

    return { ok: true, screenName: createdName };
  }

  async function actionInsertControl(controlType, target, renameTo) {
    if (!controlType) return { ok: false, error: 'controlType is required for insert_control.' };

    if (target) {
      const selRes = await actionSelectControl(target);
      if (!selRes.ok) return selRes;
    }

    const beforeNames = new Set(getTreeItems().map((i) => i.name));
    const { el: insertBtn } = queryFirstVisible(getSelectorList('insertButton'));
    if (!insertBtn) {
      return { ok: false, error: 'Could not locate the "Insert" button in Power Apps Studio.' };
    }

    simulateClick(insertBtn);
    await sleep(300);

    const searchInput = await waitFor(
      () =>
        queryFirstVisible([
          'input[placeholder*="Search" i]',
          'input[aria-label*="Search" i]',
          '[role="searchbox"]'
        ]).el,
      2500
    );

    if (searchInput) {
      searchInput.focus();
      setNativeInputValue(searchInput, controlType);
      await sleep(350);
    }

    const matchBtn = await waitFor(() => {
      const items = Array.from(
        document.querySelectorAll('[role="menuitem"], [role="button"], button, [role="treeitem"]')
      ).filter(isVisible);
      return items.find(
        (el) =>
          el !== insertBtn &&
          el.textContent.replace(/\s+/g, ' ').trim().toLowerCase() === controlType.trim().toLowerCase()
      ) || items.find(
        (el) =>
          el !== insertBtn &&
          el.textContent.replace(/\s+/g, ' ').trim().toLowerCase().includes(controlType.trim().toLowerCase())
      );
    }, 2500);

    if (!matchBtn) {
      return { ok: false, error: `Could not find control '${controlType}' in the Insert pane.` };
    }

    simulateClick(matchBtn);
    const added = await waitFor(() => {
      const items = getTreeItems();
      return items.find((i) => !beforeNames.has(i.name))?.name || null;
    }, 3500);

    if (added && renameTo && renameTo.trim() && added.toLowerCase() !== renameTo.trim().toLowerCase()) {
      await actionRenameControl(added, renameTo.trim());
      return { ok: true, insertedControl: renameTo.trim(), originalName: added };
    }

    return { ok: true, insertedControl: added || controlType };
  }

  async function actionDeleteControl(controlName) {
    const found = await findTreeItemWithExpand(controlName);
    if (!found) return { ok: false, error: `Control '${controlName}' not found to delete.` };

    const menu = await openTreeItemContextMenu(found.el);
    if (!menu) return { ok: false, error: `Could not open context menu for '${controlName}'.` };

    const delItem = findMenuItemByText(['Delete']);
    if (!delItem) {
      sendKey(document.body, 'Escape', { keyCode: 27 });
      return { ok: false, error: `No 'Delete' option found for '${controlName}'.` };
    }

    simulateClick(delItem);
    await sleep(300);
    return { ok: true, deletedControl: controlName };
  }

  async function actionCopyControlYaml(controlName) {
    const found = await findTreeItemWithExpand(controlName);
    if (!found) return { ok: false, error: `Control '${controlName}' not found in Tree View.` };

    const menu = await openTreeItemContextMenu(found.el);
    if (!menu) return { ok: false, error: `Could not open context menu for '${controlName}'.` };

    // Try "View code" dialog first so we don't even rely on clipboard read permissions!
    const viewCode = findMenuItemByText(['View code']);
    if (viewCode) {
      simulateClick(viewCode);
      const dialog = await waitFor(() => document.querySelector('[role="dialog"], .ms-Dialog, .ms-Modal'), 2500);
      if (dialog) {
        await sleep(350);
        const lines = Array.from(dialog.querySelectorAll('.view-line, pre, code, textarea')).map((n) =>
          (n.value ?? n.textContent ?? '').replace(/\u00A0/g, ' ')
        );
        const yaml = lines.filter(Boolean).join('\n').trim();
        const closeBtn = dialog.querySelector('button[aria-label*="Close" i], button[title*="Close" i]');
        if (closeBtn) simulateClick(closeBtn);
        else sendKey(document.body, 'Escape', { keyCode: 27 });
        return { ok: Boolean(yaml), control: found.name, yaml };
      }
    }

    return { ok: false, error: 'Could not open View Code dialog for this control.' };
  }

  async function readStudioErrors() {
    const errors = [];

    // 1. Live Monaco Power Fx diagnostic markers
    const markersResp = await callMainBridge('GET_MONACO_MARKERS');
    if (markersResp.ok && Array.isArray(markersResp.markers)) {
      for (const m of markersResp.markers) {
        if (m.severity === 'error' || m.severity === 'warning') {
          errors.push(`[Formula Line ${m.startLineNumber}:${m.startColumn}] ${m.message}`);
        }
      }
    }

    // 2. Visible error banners / App Checker list items if panel is open
    const errorNodes = document.querySelectorAll(
      '[data-test-id*="error" i], [class*="error-item" i], [class*="appChecker" i] [role="listitem"], [role="alert"]'
    );
    for (const node of errorNodes) {
      if (!isVisible(node)) continue;
      const txt = node.textContent.replace(/\s+/g, ' ').trim();
      if (txt && txt.length > 4 && txt.length < 400 && !errors.includes(txt)) {
        errors.push(txt);
      }
    }

    return { ok: true, errors };
  }

  async function inspectStudio() {
    await loadCustomSelectors();
    const treeItems = getTreeItems().map(({ el, ...rest }) => rest);
    const activeItem = treeItems.find((t) => t.selected);
    const { el: propEl } = findPropertyDropdown();
    const activeProperty = getActivePropertyText(propEl);
    const formulaRes = await readFormulaText();
    const errRes = await readStudioErrors();

    return {
      ok: true,
      url: location.href,
      treeItems,
      activeControl: activeItem?.name || '',
      activeProperty,
      currentFormula: formulaRes.value || '',
      formulaMethod: formulaRes.method || 'none',
      errors: errRes.errors || [],
      hooks: {
        treeView: treeItems.length > 0,
        propertyDropdown: Boolean(propEl),
        formulaEditor: Boolean(findFormulaBarDom().el),
        newScreenButton: Boolean(queryFirstVisible(getSelectorList('newScreenButton')).el),
        insertButton: Boolean(queryFirstVisible(getSelectorList('insertButton')).el)
      }
    };
  }

  async function testSelectors() {
    await loadCustomSelectors();
    const report = {};
    for (const key of Object.keys(DEFAULT_SELECTORS)) {
      let match;
      if (key === 'propertyDropdown') {
        match = findPropertyDropdown();
      } else if (key === 'formulaEditor') {
        match = findFormulaBarDom();
      } else {
        match = queryFirstVisible(getSelectorList(key));
      }
      report[key] = {
        found: Boolean(match.el),
        matchedSelector: match.selector || null,
        customOverride: customSelectors[key] || ''
      };
    }
    return { ok: true, report };
  }

  function buildDurableSelector(el) {
    if (el.getAttribute('data-test-id')) return `[data-test-id="${CSS.escape(el.getAttribute('data-test-id'))}"]`;
    if (el.id) return `#${CSS.escape(el.id)}`;
    if (el.getAttribute('aria-label')) {
      return `${el.tagName.toLowerCase()}[aria-label="${CSS.escape(el.getAttribute('aria-label'))}"]`;
    }
    if (el.getAttribute('role')) {
      return `${el.tagName.toLowerCase()}[role="${CSS.escape(el.getAttribute('role'))}"]`;
    }
    const cls = Array.from(el.classList || []).slice(0, 2).map((c) => `.${CSS.escape(c)}`).join('');
    return `${el.tagName.toLowerCase()}${cls}`;
  }

  function startElementPicker(targetKey) {
    if (pickerCleanup) pickerCleanup();

    const highlight = document.createElement('div');
    highlight.style.cssText =
      'position:fixed;pointer-events:none;z-index:2147483647;border:2px solid #00B7C3;background:rgba(0,183,195,0.16);border-radius:4px;transition:all 60ms ease;';
    const banner = document.createElement('div');
    banner.textContent = `PowerPilot Calibrator: Click the "${targetKey}" element in Power Apps Studio (Esc to cancel)`;
    banner.style.cssText =
      'position:fixed;top:12px;left:50%;transform:translateX(-50%);z-index:2147483647;background:#1e1b2e;color:#fff;padding:8px 14px;border-radius:8px;font:600 13px/1.4 system-ui,sans-serif;border:1px solid #00B7C3;box-shadow:0 6px 20px rgba(0,0,0,0.4);';
    document.body.appendChild(highlight);
    document.body.appendChild(banner);

    const cleanup = () => {
      document.removeEventListener('mousemove', onMove, true);
      document.removeEventListener('click', onClick, true);
      document.removeEventListener('keydown', onKey, true);
      highlight.remove();
      banner.remove();
      pickerCleanup = null;
    };

    const onMove = (e) => {
      const el = e.target;
      if (!el || el === highlight || el === banner) return;
      const r = el.getBoundingClientRect();
      highlight.style.left = `${r.left}px`;
      highlight.style.top = `${r.top}px`;
      highlight.style.width = `${r.width}px`;
      highlight.style.height = `${r.height}px`;
    };

    const onClick = async (e) => {
      e.preventDefault();
      e.stopPropagation();
      const selector = buildDurableSelector(e.target);
      cleanup();

      customSelectors[targetKey] = selector;
      await chrome.storage.local.set({ [STORAGE_CUSTOM_SELECTORS]: customSelectors });
      chrome.runtime.sendMessage({
        type: 'POWERPILOT_STUDIO_PICKER_RESULT',
        targetKey,
        selector
      }).catch(() => {});
    };

    const onKey = (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        cleanup();
      }
    };

    document.addEventListener('mousemove', onMove, true);
    document.addEventListener('click', onClick, true);
    document.addEventListener('keydown', onKey, true);
    pickerCleanup = cleanup;
    return { ok: true, message: `Element picker started for ${targetKey}` };
  }

  async function executeAction(action) {
    await loadCustomSelectors();
    if (!action || !action.type) return { ok: false, error: 'Invalid action payload.' };

    switch (action.type) {
      case 'select_control':
        return actionSelectControl(action.control);
      case 'select_property':
        return actionSelectProperty(action.property);
      case 'set_formula':
        return actionSetFormula(action.formula);
      case 'set_property': {
        const s1 = await actionSelectControl(action.control);
        if (!s1.ok) return s1;
        const s2 = await actionSelectProperty(action.property);
        if (!s2.ok) return s2;
        const s3 = await actionSetFormula(action.formula);
        return { ...s3, control: s1.selectedControl, property: s2.property };
      }
      case 'paste_yaml':
        return actionPasteYaml(action.target, action.yaml, Boolean(action.clipboardPreloaded));
      case 'create_screen':
        return actionCreateScreen(action.name, action.layout, action.skipIfExists !== false);
      case 'rename_control':
        return actionRenameControl(action.from || action.control, action.to || action.newName);
      case 'insert_control':
        return actionInsertControl(action.controlType || action.control, action.target, action.renameTo || action.name);
      case 'delete_control':
        if (!action.allowDestructive) {
          return { ok: false, error: 'Destructive delete_control blocked. Enable "Allow Delete Actions" in Side Panel settings.' };
        }
        return actionDeleteControl(action.control);
      case 'copy_control_yaml':
        return actionCopyControlYaml(action.control);
      case 'wait':
        await sleep(Math.min(Math.max(Number(action.ms) || 500, 100), 10000));
        return { ok: true };
      default:
        return { ok: false, error: `Unsupported Studio action type: ${action.type}` };
    }
  }

  // Score and register this frame with background.js
  function registerFrame() {
    let score = 0;
    const hasMonaco = Boolean(findFormulaBarDom().el);
    const hasTree = getTreeItems().length > 0 || Boolean(queryFirstVisible(getSelectorList('treeViewRoot')).el);
    const hasPropBox = Boolean(findPropertyDropdown().el);
    const hasNewScreen = Boolean(queryFirstVisible(getSelectorList('newScreenButton')).el);

    if (hasMonaco) score += 45;
    if (hasTree) score += 35;
    if (hasPropBox) score += 20;
    if (hasNewScreen) score += 15;
    if (/canvas|create\.powerapps|authoring|studio/i.test(location.href)) score += 10;

    if (score > 0) {
      chrome.runtime.sendMessage({
        type: 'POWERPILOT_STUDIO_REGISTER',
        score,
        url: location.href,
        capabilities: { hasMonaco, hasTree, hasPropBox, hasNewScreen }
      }).catch(() => {});
    }
  }

  // Listen for commands from background.js / Side Panel
  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || !msg.type) return false;

    (async () => {
      try {
        switch (msg.type) {
          case 'POWERPILOT_STUDIO_PING':
            registerFrame();
            sendResponse({ ok: true, url: location.href });
            return;
          case 'POWERPILOT_STUDIO_EXECUTE_ACTION':
            sendResponse(await executeAction(msg.action));
            return;
          case 'POWERPILOT_STUDIO_INSPECT':
            sendResponse(await inspectStudio());
            return;
          case 'POWERPILOT_STUDIO_READ_ERRORS':
            sendResponse(await readStudioErrors());
            return;
          case 'POWERPILOT_STUDIO_TEST_SELECTORS':
            sendResponse(await testSelectors());
            return;
          case 'POWERPILOT_STUDIO_START_PICKER':
            sendResponse(startElementPicker(msg.targetKey));
            return;
          default:
            sendResponse({ ok: false, error: `Unhandled Studio message: ${msg.type}` });
        }
      } catch (err) {
        sendResponse({ ok: false, error: err?.message || 'Unexpected Studio script error.' });
      }
    })();

    return true;
  });

  // Initial registration + debounced MutationObserver while Power Apps Studio finishes booting
  loadCustomSelectors().then(() => {
    registerFrame();
    let debounceTimer = null;
    const obs = new MutationObserver(() => {
      clearTimeout(debounceTimer);
      debounceTimer = setTimeout(registerFrame, 1200);
    });
    if (document.body) {
      obs.observe(document.body, { childList: true, subtree: true });
    }
    setTimeout(() => obs.disconnect(), 45000);
  });
})();
