(() => {
  if (window.__POWERPILOT_MAIN_BRIDGE_INSTALLED__) return;
  window.__POWERPILOT_MAIN_BRIDGE_INSTALLED__ = true;

  const CHANNEL = '__POWERPILOT_MAIN_BRIDGE__';

  function isElementVisible(el) {
    if (!el || typeof el.getBoundingClientRect !== 'function') return false;
    const style = window.getComputedStyle(el);
    if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') {
      return false;
    }
    const rect = el.getBoundingClientRect();
    return rect.width > 10 && rect.height > 10;
  }

  function isMonacoEditorLike(obj) {
    return (
      obj &&
      typeof obj === 'object' &&
      typeof obj.getModel === 'function' &&
      typeof obj.executeEdits === 'function' &&
      typeof obj.getDomNode === 'function'
    );
  }

  /**
   * Walk React Fiber props/memoizedState near a .monaco-editor DOM element
   * in case Power Apps Studio bundles Monaco privately without attaching window.monaco.
   */
  function findEditorViaReactFiber(monacoEl) {
    let cur = monacoEl;
    for (let depth = 0; depth < 8 && cur; depth++, cur = cur.parentElement) {
      const keys = Object.keys(cur);
      for (const key of keys) {
        if (key.startsWith('__reactFiber$') || key.startsWith('__reactInternalInstance$')) {
          let fiber = cur[key];
          for (let fDepth = 0; fDepth < 15 && fiber; fDepth++, fiber = fiber.return) {
            const candidates = [
              fiber.stateNode,
              fiber.stateNode?.editor,
              fiber.stateNode?._editor,
              fiber.stateNode?.monacoEditor,
              fiber.memoizedProps?.editor,
              fiber.memoizedState?.memoizedState
            ];
            // Also walk linked memoizedState hooks (useRef / useState)
            let hook = fiber.memoizedState;
            let hGuard = 0;
            while (hook && hGuard++ < 15) {
              const val = hook.memoizedState;
              if (val && typeof val === 'object') {
                candidates.push(val);
                if (val.current) candidates.push(val.current);
              }
              hook = hook.next;
            }
            for (const c of candidates) {
              if (isMonacoEditorLike(c)) return c;
            }
          }
        }
      }
    }
    return null;
  }

  /**
   * Locate the active writable Power Apps Studio Formula Bar Monaco editor instance.
   */
  function findFormulaBarEditor() {
    const candidates = [];

    // Strategy 1: Global window.monaco API
    try {
      if (window.monaco?.editor?.getEditors) {
        const editors = window.monaco.editor.getEditors();
        for (const ed of editors) {
          if (isMonacoEditorLike(ed)) {
            candidates.push({ editor: ed, method: 'window.monaco' });
          }
        }
      }
    } catch {
      // ignore
    }

    // Strategy 2: Walk .monaco-editor DOM nodes via React Fiber
    if (candidates.length === 0) {
      const domNodes = document.querySelectorAll('.monaco-editor');
      for (const node of domNodes) {
        const ed = findEditorViaReactFiber(node);
        if (ed) {
          candidates.push({ editor: ed, method: 'react-fiber' });
        }
      }
    }

    if (candidates.length === 0) return null;

    // Score each candidate: prefer visible, writable, inside formula bar, near top of viewport
    let best = null;
    let bestScore = -Infinity;

    for (const item of candidates) {
      const ed = item.editor;
      const dom = ed.getDomNode?.();
      if (!dom || !isElementVisible(dom)) continue;

      let score = 0;
      const rect = dom.getBoundingClientRect();

      // Check readOnly option (View Code dialog is readOnly)
      let isReadOnly = false;
      try {
        const readOnlyOptId = window.monaco?.editor?.EditorOption?.readOnly ?? 91;
        isReadOnly = Boolean(ed.getOption?.(readOnlyOptId) || ed.getRawOptions?.()?.readOnly);
      } catch {
        // ignore
      }
      if (isReadOnly) score -= 200;

      // Inside a dialog/modal? Likely View Code preview, not the formula bar!
      if (dom.closest('[role="dialog"], .ms-Dialog, .ms-Modal')) {
        score -= 150;
      }

      // Explicitly inside formula bar container?
      if (dom.closest('[data-test-id*="formula" i], [class*="formula" i], #formulaBar')) {
        score += 100;
      }

      // Formula bar usually sits in upper third of studio and is wide
      if (rect.top >= 0 && rect.top < 260) score += 40;
      if (rect.width > 250) score += 20;

      if (score > bestScore) {
        bestScore = score;
        best = { ...item, isReadOnly, dom };
      }
    }

    return best;
  }

  function getModelMarkers(model) {
    const markers = [];
    try {
      if (window.monaco?.editor?.getModelMarkers && model?.uri) {
        const raw = window.monaco.editor.getModelMarkers({ resource: model.uri });
        for (const m of raw) {
          markers.push({
            severity: m.severity === 8 ? 'error' : m.severity === 4 ? 'warning' : 'info',
            message: m.message,
            startLineNumber: m.startLineNumber,
            startColumn: m.startColumn
          });
        }
      }
    } catch {
      // ignore
    }
    return markers;
  }

  function handleRequest(req) {
    const found = findFormulaBarEditor();

    if (req.command === 'GET_MONACO_STATE') {
      if (!found) {
        return { ok: false, found: false, reason: 'Monaco editor instance not directly accessible in MAIN world.' };
      }
      const model = found.editor.getModel?.();
      const value = model ? model.getValue() : '';
      const markers = getModelMarkers(model);
      return {
        ok: true,
        found: true,
        method: found.method,
        isReadOnly: found.isReadOnly,
        value,
        lineCount: model?.getLineCount?.() ?? 0,
        markers
      };
    }

    if (req.command === 'SET_MONACO_VALUE') {
      if (!found) {
        return { ok: false, found: false, reason: 'Monaco editor instance not directly accessible in MAIN world.' };
      }
      if (found.isReadOnly) {
        return { ok: false, found: true, reason: 'Detected Monaco editor is read-only.' };
      }
      const model = found.editor.getModel?.();
      if (!model) {
        return { ok: false, found: true, reason: 'Monaco editor has no active model.' };
      }

      const nextValue = typeof req.value === 'string' ? req.value : '';
      try {
        found.editor.focus();
        const fullRange = model.getFullModelRange();
        found.editor.pushUndoStop();
        const applied = found.editor.executeEdits('powerpilot', [
          {
            range: fullRange,
            text: nextValue,
            forceMoveMarkers: true
          }
        ]);
        found.editor.pushUndoStop();

        // Fallback to model.setValue if executeEdits returned false
        if (!applied || model.getValue() !== nextValue) {
          model.setValue(nextValue);
        }

        // Move cursor to end so Studio registers edit state cleanly
        const lastLine = model.getLineCount();
        const lastCol = model.getLineMaxColumn(lastLine);
        found.editor.setPosition?.({ lineNumber: lastLine, column: lastCol });

        return {
          ok: model.getValue() === nextValue,
          found: true,
          method: found.method,
          value: model.getValue()
        };
      } catch (err) {
        return { ok: false, found: true, reason: err?.message || 'Monaco edit threw an exception.' };
      }
    }

    if (req.command === 'GET_MONACO_MARKERS') {
      if (!found) {
        return { ok: true, markers: [] };
      }
      const model = found.editor.getModel?.();
      return {
        ok: true,
        markers: getModelMarkers(model)
      };
    }

    return { ok: false, reason: `Unknown MAIN bridge command: ${req.command}` };
  }

  window.addEventListener('message', (event) => {
    if (event.source !== window) return;
    const data = event.data;
    if (!data || data.channel !== CHANNEL || data.direction !== 'to-main') return;

    const response = handleRequest(data);
    window.postMessage(
      {
        channel: CHANNEL,
        direction: 'from-main',
        reqId: data.reqId,
        ...response
      },
      '*'
    );
  });
})();
