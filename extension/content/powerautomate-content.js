(() => {
  if (window.__POWERPILOT_FLOW_CONTENT_INSTALLED__) return;
  window.__POWERPILOT_FLOW_CONTENT_INSTALLED__ = true;

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  function showBanner(text, durationMs = 6500) {
    const existing = document.querySelector('.powerpilot-flow-banner');
    if (existing) existing.remove();
    const div = document.createElement('div');
    div.className = 'powerpilot-flow-banner';
    div.textContent = text;
    div.style.cssText =
      'position:fixed;bottom:20px;right:20px;z-index:2147483647;max-width:420px;padding:12px 16px;border-radius:10px;background:#182238;color:#fff;border:1px solid #2b88d8;font:600 13px/1.45 "Segoe UI",system-ui,sans-serif;box-shadow:0 8px 24px rgba(0,0,0,0.4);';
    document.body.appendChild(div);
    setTimeout(() => div.remove(), durationMs);
  }

  function isVisible(el) {
    if (!el || typeof el.getBoundingClientRect !== 'function') return false;
    const style = window.getComputedStyle(el);
    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') return false;
    const r = el.getBoundingClientRect();
    return r.width > 2 && r.height > 2;
  }

  function simulateClick(el) {
    if (!el) return;
    el.scrollIntoView?.({ block: 'nearest', inline: 'nearest' });
    const r = el.getBoundingClientRect();
    const opts = {
      bubbles: true,
      cancelable: true,
      view: window,
      clientX: r.left + r.width / 2,
      clientY: r.top + r.height / 2,
      button: 0
    };
    el.dispatchEvent(new PointerEvent('pointerdown', opts));
    el.dispatchEvent(new MouseEvent('mousedown', opts));
    el.focus?.();
    el.dispatchEvent(new PointerEvent('pointerup', opts));
    el.dispatchEvent(new MouseEvent('mouseup', opts));
    el.dispatchEvent(new MouseEvent('click', opts));
  }

  async function waitFor(fn, timeoutMs = 5500, intervalMs = 150) {
    const end = Date.now() + timeoutMs;
    while (Date.now() < end) {
      const val = fn();
      if (val) return val;
      await sleep(intervalMs);
    }
    return null;
  }

  function findClickableByText(labels) {
    const targets = labels.map((l) => l.toLowerCase());
    const els = Array.from(
      document.querySelectorAll('button, a, [role="button"], [role="menuitem"], [role="link"], [role="treeitem"]')
    ).filter(isVisible);

    for (const target of targets) {
      const exact = els.find((el) => {
        const t = (el.textContent || '').replace(/\s+/g, ' ').trim().toLowerCase();
        const aria = (el.getAttribute('aria-label') || '').trim().toLowerCase();
        return t === target || aria === target;
      });
      if (exact) return exact;
    }

    for (const target of targets) {
      const partial = els.find((el) => {
        const t = (el.textContent || '').replace(/\s+/g, ' ').trim().toLowerCase();
        const aria = (el.getAttribute('aria-label') || '').trim().toLowerCase();
        return (t && t.length < 60 && t.includes(target)) || (aria && aria.includes(target));
      });
      if (partial) return partial;
    }
    return null;
  }

  function findZipFileInput() {
    const inputs = Array.from(document.querySelectorAll('input[type="file"]'));
    return (
      inputs.find((inp) => /zip/i.test(inp.getAttribute('accept') || '')) ||
      inputs[0] ||
      null
    );
  }

  function base64ToUint8Array(base64) {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
  }

  async function importFlowPackage({ fileName, zipBase64, flowName }) {
    if (!zipBase64) {
      return { ok: false, error: 'Missing ZIP package payload.' };
    }

    let fileInput = findZipFileInput();

    // If not already on the Import Package (Legacy) page, navigate via the official UI
    if (!fileInput) {
      const importBtn = findClickableByText(['Import']);
      if (!importBtn) {
        const myFlowsLink = findClickableByText(['My flows']);
        if (myFlowsLink) {
          simulateClick(myFlowsLink);
          await waitFor(() => findClickableByText(['Import']), 6000);
        }
      }

      const importCmd = findClickableByText(['Import']);
      if (importCmd) {
        simulateClick(importCmd);
        await sleep(300);

        const legacyOpt = await waitFor(
          () => findClickableByText(['Import Package (Legacy)', 'Import package (Legacy)', 'Import Package']),
          3500
        );
        if (legacyOpt) {
          simulateClick(legacyOpt);
        }
      }

      fileInput = await waitFor(() => findZipFileInput(), 6500);
    }

    if (!fileInput) {
      return {
        ok: false,
        fallbackDownload: true,
        error: 'Could not reach the Import Package (Legacy) file upload input automatically. Downloading .zip instead — upload it via My flows -> Import -> Import Package (Legacy).'
      };
    }

    // Populate Power Automate's official file input with our generated .zip File
    const bytes = base64ToUint8Array(zipBase64);
    const zipFile = new File([bytes], fileName || 'PowerPilot_Flow.zip', { type: 'application/zip' });
    const dt = new DataTransfer();
    dt.items.add(zipFile);
    fileInput.files = dt.files;
    fileInput.dispatchEvent(new Event('input', { bubbles: true }));
    fileInput.dispatchEvent(new Event('change', { bubbles: true }));

    showBanner(
      `⚡ PowerPilot uploaded "${flowName || fileName}"! Select your connections under Related resources and click Import.`
    );

    return {
      ok: true,
      note: `Uploaded '${fileName}' into Power Automate Import wizard. Select your M365 connections and click Import!`
    };
  }

  chrome.runtime.sendMessage({
    type: 'POWERPILOT_FLOW_REGISTER',
    url: location.href
  }).catch(() => {});

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (!msg || msg.type !== 'POWERPILOT_FLOW_IMPORT_PACKAGE') return false;
    importFlowPackage(msg.payload || {})
      .then(sendResponse)
      .catch((err) => sendResponse({ ok: false, fallbackDownload: true, error: err?.message || 'Flow import failed.' }));
    return true;
  });
})();
