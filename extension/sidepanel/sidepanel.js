import {
  ACTION_TYPES,
  BASELINE_M365_CONNECTORS,
  DEFAULT_STUDIO_SELECTORS,
  MESSAGE_TYPES
} from '../shared/constants.js';
import { parseCopilotOutput } from '../shared/parser.js';
import { lintPowerPilotPlan } from '../shared/m365-linter.js';
import { buildCopilotSystemPrompt, buildErrorFeedbackPrompt } from '../shared/prompt-templates.js';
import { buildPowerAutomatePackage } from '../shared/powerautomate-builder.js';

const STORAGE_CUSTOM_SELECTORS = 'powerpilot_custom_selectors';

const SAMPLE_SHAREPOINT_APP_PLAN = {
  powerpilot: '1.0',
  appName: 'WMS Ticket System (Baseline M365 SharePoint)',
  formFactor: 'responsive',
  dataSources: ['SharePoint: WMSTickets', 'Office 365 Users'],
  steps: [
    {
      type: 'create_sharepoint_list',
      title: "Create SharePoint list 'WMSTickets' + columns & sample tickets",
      listName: 'WMSTickets',
      description: 'Warehouse Management System issue tickets',
      columns: [
        { name: 'WarehouseZone', type: 'Choice', choices: ['Receiving', 'Picking', 'Packing', 'Shipping'], required: true, defaultValue: 'Picking' },
        { name: 'IssueType', type: 'Choice', choices: ['Scanner', 'Inventory', 'Label', 'Equipment'], required: true },
        { name: 'Priority', type: 'Choice', choices: ['Low', 'Medium', 'High', 'Critical'], required: true, defaultValue: 'Medium' },
        { name: 'Status', type: 'Choice', choices: ['Open', 'In Progress', 'Resolved'], required: true, defaultValue: 'Open' },
        { name: 'AssignedToEmail', type: 'Text' },
        { name: 'Description', type: 'Note' }
      ],
      seedItems: [
        {
          Title: 'RF Scanner #14 will not pair in Aisle 4',
          WarehouseZone: 'Picking',
          IssueType: 'Scanner',
          Priority: 'High',
          Status: 'Open',
          Description: 'Battery swap did not restore Bluetooth pairing.'
        },
        {
          Title: 'Shipping label printer out of alignment',
          WarehouseZone: 'Shipping',
          IssueType: 'Label',
          Priority: 'Medium',
          Status: 'In Progress',
          Description: 'Dock 3 Zebra printer clipping barcode edges.'
        }
      ]
    },
    {
      type: 'create_powerautomate_flow',
      title: "Create Power Automate Flow 'WMS_NotifyUrgentTicket'",
      flowName: 'WMS_NotifyUrgentTicket',
      description: 'Automatically emails warehouse lead when a High or Critical WMS ticket is logged in SharePoint.',
      trigger: {
        type: 'sharepoint_item_created',
        siteUrl: '{{SITE_URL}}',
        listName: 'WMSTickets'
      },
      actions: [
        {
          type: 'condition',
          name: 'Check_High_Priority',
          left: "@triggerOutputs()?['body/Priority/Value']",
          operator: 'equals',
          right: 'Critical',
          ifTrue: [
            {
              type: 'outlook_send_email',
              name: 'Send_Urgent_Alert',
              to: "@triggerOutputs()?['body/AssignedToEmail']",
              subject: "CRITICAL WMS Ticket: @{triggerOutputs()?['body/Title']}",
              body: "<p><strong>Zone:</strong> @{triggerOutputs()?['body/WarehouseZone/Value']}</p><p><strong>Issue:</strong> @{triggerOutputs()?['body/IssueType/Value']}</p><p>@{triggerOutputs()?['body/Description']}</p>",
              importance: 'High'
            }
          ]
        }
      ]
    },
    {
      type: 'manual_step',
      title: 'Connect WMSTickets List in Power Apps Studio',
      instructions:
        "Now that 'WMSTickets' exists on your SharePoint site, connect it in Power Apps Studio so formulas bind cleanly.",
      checklist: [
        "Open Data pane -> Add data -> SharePoint -> pick your site -> select 'WMSTickets'",
        'Add data -> Office 365 Users (Standard connector, included in M365)'
      ]
    },
    {
      type: 'set_property',
      title: 'Configure Responsive Breakpoints & Theme (App.Formulas)',
      control: 'App',
      property: 'Formulas',
      formula: [
        'nfIsMobile = App.ActiveScreen.Size <= ScreenSize.Small;',
        'nfPad = If(nfIsMobile, 12, 24);',
        'nfPrimary = ColorValue("#0F6CBD");',
        'nfBg = ColorValue("#F5F7FA");',
        'nfCurrentUserEmail = User().Email;'
      ].join('\n')
    },
    {
      type: 'create_screen',
      title: 'Create WMS Dashboard Screen (scrWMSTickets)',
      name: 'scrWMSTickets',
      layout: 'Blank',
      skipIfExists: true
    },
    {
      type: 'paste_yaml',
      title: 'Paste Responsive Desktop + Mobile WMS Header & Filter Bar',
      target: 'scrWMSTickets',
      yaml: `- conRoot_WMS:
    Control: GroupContainer@1.3.0
    Variant: AutoLayout
    Properties:
      LayoutDirection: =LayoutDirection.Vertical
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =nfBg
      PaddingTop: =0
      PaddingBottom: =nfPad
      PaddingLeft: =0
      PaddingRight: =0
      LayoutGap: =12
    Children:
      - conHeader_WMS:
          Control: GroupContainer@1.3.0
          Variant: AutoLayout
          Properties:
            LayoutDirection: =LayoutDirection.Horizontal
            LayoutAlignItems: =LayoutAlignItems.Center
            Fill: =nfPrimary
            Height: =60
            Width: =Parent.Width
            FillPortions: =0
            PaddingLeft: =nfPad
            PaddingRight: =nfPad
          Children:
            - lblAppTitle_WMS:
                Control: Label@2.5.1
                Properties:
                  Text: ="WMS Ticket System"
                  Color: =Color.White
                  Size: =If(nfIsMobile, 16, 20)
                  FontWeight: =FontWeight.Semibold
                  FillPortions: =1
                  Height: =44
            - btnNewTicket_WMS:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="+ New Ticket"
                  Fill: =Color.White
                  Color: =nfPrimary
                  Height: =40
                  Width: =132
                  FillPortions: =0
                  OnSelect: =UpdateContext({ locShowForm: true, locSelectedTicket: Blank() })
      - conFilters_WMS:
          Control: GroupContainer@1.3.0
          Variant: AutoLayout
          Properties:
            LayoutDirection: =If(nfIsMobile, LayoutDirection.Vertical, LayoutDirection.Horizontal)
            LayoutGap: =10
            PaddingLeft: =nfPad
            PaddingRight: =nfPad
            Height: =If(nfIsMobile, 108, 52)
            Width: =Parent.Width
            FillPortions: =0
          Children:
            - txtSearch_WMS:
                Control: Classic/TextInput@2.3.2
                Properties:
                  Default: =""
                  HintText: ="Filter tickets by title prefix (delegable)..."
                  Height: =44
                  FillPortions: =1
            - drpStatus_WMS:
                Control: Classic/DropDown@2.3.1
                Properties:
                  Items: =["All", "Open", "In Progress", "Resolved"]
                  Height: =44
                  Width: =If(nfIsMobile, Parent.Width, 200)
                  FillPortions: =0`
    }
  ]
};

const state = {
  studioTabs: [],
  copilotTabs: [],
  sharepointTabs: [],
  flowTabs: [],
  selectedStudioTabId: null,
  selectedCopilotTabId: null,
  selectedSharePointTabId: null,
  selectedFlowTabId: null,
  currentPlan: null,
  currentLint: null,
  isRunning: false,
  stopRequested: false,
  pausedOnStepIndex: null,
  formFactor: 'responsive',
  selectedConnectors: new Set(['sharepoint', 'office365users', 'outlook']),
  lastStudioInspection: null
};

const $ = (id) => document.getElementById(id);

function log(message, level = 'info') {
  const container = $('execLog');
  const div = document.createElement('div');
  div.className = `log-entry log-entry--${level}`;
  const ts = new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' });
  div.textContent = `[${ts}] ${message}`;
  container.appendChild(div);
  container.scrollTop = container.scrollHeight;
}

function sendBg(msg) {
  return new Promise((resolve) => {
    chrome.runtime.sendMessage(msg, (resp) => {
      if (chrome.runtime.lastError) {
        resolve({ ok: false, error: chrome.runtime.lastError.message });
      } else {
        resolve(resp || { ok: false, error: 'No response from background service worker.' });
      }
    });
  });
}

// --- Navigation Tabs ---
function initTabs() {
  const buttons = document.querySelectorAll('.tab');
  buttons.forEach((btn) => {
    btn.addEventListener('click', () => {
      const target = btn.dataset.tab;
      buttons.forEach((b) => b.classList.toggle('is-active', b === btn));
      document.querySelectorAll('.panel').forEach((p) => {
        p.classList.toggle('is-active', p.id === `panel-${target}`);
      });
    });
  });
}

// --- Connected Tabs Discovery ---
async function refreshConnectedTabs() {
  const resp = await sendBg({ type: MESSAGE_TYPES.GET_CONNECTED_TABS });
  if (!resp.ok) return;

  state.studioTabs = resp.studioTabs || [];
  state.copilotTabs = resp.copilotTabs || [];
  state.sharepointTabs = resp.sharepointTabs || [];
  state.flowTabs = resp.flowTabs || [];

  const studioSelect = $('selectStudioTab');
  const prevStudio = state.selectedStudioTabId;
  studioSelect.innerHTML = '';

  if (state.studioTabs.length === 0) {
    studioSelect.innerHTML = '<option value="">No make.powerapps.com tab open</option>';
    state.selectedStudioTabId = null;
    $('dotStudio').className = 'status-dot status-dot--off';
  } else {
    for (const tab of state.studioTabs) {
      const opt = document.createElement('option');
      opt.value = String(tab.id);
      const readyTag = tab.score >= 45 ? ' [Studio Ready]' : '';
      opt.textContent = `${tab.title.slice(0, 42)}${readyTag}`;
      studioSelect.appendChild(opt);
    }
    const preferred =
      state.studioTabs.find((t) => t.id === prevStudio) ||
      state.studioTabs.find((t) => t.score >= 45) ||
      state.studioTabs[0];
    state.selectedStudioTabId = preferred.id;
    studioSelect.value = String(preferred.id);
    $('dotStudio').className =
      preferred.score >= 45 ? 'status-dot status-dot--ok' : 'status-dot status-dot--warn';
  }

  const copilotSelect = $('selectCopilotTab');
  const prevCopilot = state.selectedCopilotTabId;
  copilotSelect.innerHTML = '';

  if (state.copilotTabs.length === 0) {
    copilotSelect.innerHTML = '<option value="">No M365 Copilot tab (clipboard mode ready)</option>';
    state.selectedCopilotTabId = null;
    $('dotCopilot').className = 'status-dot status-dot--off';
  } else {
    for (const tab of state.copilotTabs) {
      const opt = document.createElement('option');
      opt.value = String(tab.id);
      opt.textContent = tab.title.slice(0, 48);
      copilotSelect.appendChild(opt);
    }
    const preferred = state.copilotTabs.find((t) => t.id === prevCopilot) || state.copilotTabs[0];
    state.selectedCopilotTabId = preferred.id;
    copilotSelect.value = String(preferred.id);
    $('dotCopilot').className = 'status-dot status-dot--ok';
  }

  const spSelect = $('selectSharePointTab');
  const prevSp = state.selectedSharePointTabId;
  spSelect.innerHTML = '';

  if (state.sharepointTabs.length === 0) {
    spSelect.innerHTML = '<option value="">No SharePoint site tab (Console copy ok)</option>';
    state.selectedSharePointTabId = null;
    $('dotSharePoint').className = 'status-dot status-dot--off';
  } else {
    for (const tab of state.sharepointTabs) {
      const opt = document.createElement('option');
      opt.value = String(tab.id);
      const sitePath = (tab.webUrl || tab.url || '').replace(/^https:\/\/[^/]+/i, '') || '/';
      opt.textContent = `${tab.title.slice(0, 28)} (${sitePath.slice(0, 22)})`;
      spSelect.appendChild(opt);
    }
    const preferred =
      state.sharepointTabs.find((t) => t.id === prevSp) ||
      state.sharepointTabs.find((t) => /\/(sites|teams)\//i.test(t.url)) ||
      state.sharepointTabs[0];
    state.selectedSharePointTabId = preferred.id;
    spSelect.value = String(preferred.id);
    $('dotSharePoint').className = 'status-dot status-dot--ok';
  }

  const flowSelect = $('selectFlowTab');
  const prevFlow = state.selectedFlowTabId;
  flowSelect.innerHTML = '';

  if (state.flowTabs.length === 0) {
    flowSelect.innerHTML = '<option value="">No make.powerautomate.com tab (.zip export ok)</option>';
    state.selectedFlowTabId = null;
    $('dotFlow').className = 'status-dot status-dot--off';
  } else {
    for (const tab of state.flowTabs) {
      const opt = document.createElement('option');
      opt.value = String(tab.id);
      opt.textContent = tab.title.slice(0, 46);
      flowSelect.appendChild(opt);
    }
    const preferred = state.flowTabs.find((t) => t.id === prevFlow) || state.flowTabs[0];
    state.selectedFlowTabId = preferred.id;
    flowSelect.value = String(preferred.id);
    $('dotFlow').className = 'status-dot status-dot--ok';
  }
}

// --- Plan Parsing, Linting & Rendering ---
function renderLintBanner(lint, yamlWarnings = []) {
  const el = $('lintBanner');
  if (!lint) {
    el.classList.add('hidden');
    return;
  }

  el.classList.remove('hidden', 'lint-banner--ok', 'lint-banner--warn', 'lint-banner--err');
  const hasErr = lint.counts.error > 0;
  const hasWarn = lint.counts.warning > 0 || yamlWarnings.some((w) => w.severity === 'error');
  el.classList.add(hasErr ? 'lint-banner--err' : hasWarn ? 'lint-banner--warn' : 'lint-banner--ok');

  const tierText = lint.compliantM365FreeTier
    ? '✓ Baseline M365 Free-Tier Compliant'
    : '⚠ Premium Connector Detected!';

  const fixedCount = yamlWarnings.filter((w) => w.severity === 'fixed').length;
  const fixedNote = fixedCount > 0 ? ` • Auto-fixed ${fixedCount} YAML issue(s)` : '';

  let html = `<div class="row-between"><strong>${tierText}</strong><span>Score: ${lint.score}/100${fixedNote}</span></div>`;

  if (lint.findings.length > 0) {
    for (const f of lint.findings) {
      const icon = f.severity === 'error' ? '🛑' : f.severity === 'warning' ? '⚠️' : 'ℹ️';
      html += `
        <div class="lint-finding">
          <div>${icon} <strong>${escapeHtml(f.control)}.${escapeHtml(f.property)}</strong>: ${escapeHtml(f.message)}</div>
          <div class="lint-finding__suggestion">Tip: ${escapeHtml(f.suggestion)}</div>
        </div>
      `;
    }
  } else {
    html += `<div class="muted text-xs mt-4">No Premium connectors or SharePoint delegation issues detected.</div>`;
  }

  el.innerHTML = html;
}

function escapeHtml(str = '') {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function badgeClassForType(type) {
  if (type === ACTION_TYPES.MANUAL_STEP) return 'step-badge step-badge--manual';
  if (type === ACTION_TYPES.CREATE_SHAREPOINT_LIST) return 'step-badge step-badge--sharepoint';
  if (type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW) return 'step-badge step-badge--flow';
  if (type === ACTION_TYPES.PASTE_YAML) return 'step-badge step-badge--yaml';
  if (type === ACTION_TYPES.SET_PROPERTY || type === ACTION_TYPES.SET_FORMULA) return 'step-badge step-badge--formula';
  return 'step-badge';
}

function getSelectedSharePointWebUrl() {
  const sp = state.sharepointTabs.find((t) => t.id === state.selectedSharePointTabId) || state.sharepointTabs[0];
  return sp?.webUrl || '';
}

function downloadZipBytes(zipBytes, fileName) {
  const blob = new Blob([zipBytes], { type: 'application/zip' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName || 'PowerPilot_Flow.zip';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function renderSteps() {
  const plan = state.currentPlan;
  if (!plan) {
    $('planSection').classList.add('hidden');
    return;
  }

  $('planSection').classList.remove('hidden');
  $('lblPlanName').textContent = plan.appName || 'PowerPilot Plan';
  const dsLabel = plan.dataSources?.length ? ` • Data: ${plan.dataSources.join(', ')}` : '';
  $('lblPlanMeta').textContent = `${plan.steps.length} step(s) • ${plan.formFactor || 'responsive'}${dsLabel}`;

  const container = $('stepsList');
  container.innerHTML = '';

  plan.steps.forEach((step, idx) => {
    const card = document.createElement('div');
    card.className = `step-card step-card--${step.status || 'pending'}`;

    let detailText = '';
    if (step.type === ACTION_TYPES.SET_PROPERTY) {
      detailText = `${step.control}.${step.property} = ${(step.formula || '').slice(0, 90)}`;
    } else if (step.type === ACTION_TYPES.PASTE_YAML) {
      const ctrlCount = step.yamlValidation?.extractedControls?.length || '?';
      detailText = `Target: ${step.target || '(active selection)'} • ${ctrlCount} control(s) in YAML`;
    } else if (step.type === ACTION_TYPES.CREATE_SCREEN) {
      detailText = `Screen name: ${step.name || '(auto)'} (${step.layout || 'Blank'})`;
    } else if (step.type === ACTION_TYPES.MANUAL_STEP) {
      detailText = step.instructions || '';
    } else if (step.type === ACTION_TYPES.CREATE_SHAREPOINT_LIST) {
      const colNames = (step.columns || []).map((c) => `${c.name} (${c.type})`).join(', ');
      const seedNote = step.seedItems?.length ? ` • +${step.seedItems.length} sample row(s)` : '';
      detailText = `List: ${step.listName} • Columns: ${colNames || 'Title only'}${seedNote}`;
    } else if (step.type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW) {
      const trigType = step.trigger?.type || 'custom';
      const conns = (step.flowMeta?.connectors || []).map((c) => c.replace(/^shared_/, '')).join(', ') || 'built-in';
      detailText = `Flow: ${step.flowName} • Trigger: ${trigType} • Connectors: ${conns}`;
    } else if (step.type === ACTION_TYPES.SET_FORMULA) {
      detailText = (step.formula || '').slice(0, 100);
    }

    const statusIcon =
      step.status === 'done'
        ? '✓'
        : step.status === 'running'
        ? '⏳'
        : step.status === 'error'
        ? '✕'
        : step.status === 'paused'
        ? '⏸'
        : '';

    let checklistHtml = '';
    if (step.type === ACTION_TYPES.MANUAL_STEP && Array.isArray(step.checklist) && step.checklist.length > 0) {
      checklistHtml = `<ul class="step-checklist">${step.checklist.map((c) => `<li>${escapeHtml(c)}</li>`).join('')}</ul>`;
    }

    let resultHtml = '';
    if (step.resultMessage) {
      resultHtml = `<div class="step-result ${step.status === 'error' ? 'step-result--err' : 'step-result--ok'}">${escapeHtml(step.resultMessage)}</div>`;
    }

    const canCopyPayload = Boolean(step.yaml || step.formula || step.consoleScript || step.type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW);
    const isFlowStep = step.type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW;
    const copyTitle = isFlowStep
      ? 'Download Power Automate Legacy Import .zip package'
      : step.consoleScript
        ? 'Copy SharePoint DevTools Console script (F12 -> Console)'
        : 'Copy YAML/Formula';
    const copyLabel = isFlowStep ? '📦 .zip' : step.consoleScript ? '📋 Console' : '📋';
    const continueBtnHtml =
      step.status === 'paused'
        ? `<button class="btn btn--primary btn--xs" data-action="continue" data-idx="${idx}">✓ Done — Continue</button>`
        : `<button class="btn btn--secondary btn--xs" data-action="run-one" data-idx="${idx}" ${state.isRunning ? 'disabled' : ''}>▶</button>`;

    card.innerHTML = `
      <div class="step-card__top">
        <div>
          <span class="${badgeClassForType(step.type)}">${escapeHtml(step.type.replace(/_/g, ' '))}</span>
          <span class="step-title">${idx + 1}. ${escapeHtml(step.title)} ${statusIcon}</span>
        </div>
        <div class="btn-group">
          ${canCopyPayload ? `<button class="btn btn--ghost btn--xs" data-action="copy-payload" data-idx="${idx}" title="${copyTitle}">${copyLabel}</button>` : ''}
          <button class="btn btn--ghost btn--xs" data-action="toggle-done" data-idx="${idx}" title="${step.status === 'done' ? 'Mark pending' : 'Mark done / skip'}">${step.status === 'done' ? '↺' : '✓'}</button>
          ${continueBtnHtml}
        </div>
      </div>
      ${detailText ? `<div class="step-meta">${escapeHtml(detailText)}</div>` : ''}
      ${checklistHtml}
      ${resultHtml}
    `;

    container.appendChild(card);
  });

  // Wire step buttons
  container.querySelectorAll('button[data-action]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const idx = Number(btn.dataset.idx);
      const act = btn.dataset.action;
      const step = state.currentPlan?.steps?.[idx];
      if (!step) return;

      if (act === 'copy-payload') {
        if (step.type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW) {
          const pkg = buildPowerAutomatePackage(step, { siteUrlOverride: getSelectedSharePointWebUrl() });
          downloadZipBytes(pkg.zipBytes, pkg.fileName);
          log(`Downloaded '${pkg.fileName}'! Import it at make.powerautomate.com -> My flows -> Import -> Import Package (Legacy).`, 'ok');
          return;
        }
        await navigator.clipboard.writeText(step.consoleScript || step.yaml || step.formula || '');
        log(
          step.consoleScript
            ? `Copied SharePoint Console script for '${step.listName}'! Paste into F12 -> Console on your SharePoint site.`
            : `Copied payload for step ${idx + 1} (${step.title}) to clipboard.`,
          'ok'
        );
      } else if (act === 'toggle-done') {
        if (step.status === 'done') {
          step.status = 'pending';
          step.resultMessage = '';
        } else {
          step.status = 'done';
          step.resultMessage = 'Marked done manually.';
        }
        renderSteps();
      } else if (act === 'run-one') {
        await runSingleStep(idx);
      } else if (act === 'continue') {
        step.status = 'done';
        step.resultMessage = 'Marked complete by user.';
        state.pausedOnStepIndex = null;
        renderSteps();
        await runAllRemaining(idx + 1);
      }
    });
  });
}

function parseAndLoadInput(rawText, sourceLabel = 'Manual input') {
  const result = parseCopilotOutput(rawText);
  if (!result.ok) {
    log(result.error, 'err');
    $('lblCaptureSource').textContent = result.error;
    return false;
  }

  state.currentPlan = result.plan;
  state.currentLint = lintPowerPilotPlan(result.plan);
  state.pausedOnStepIndex = null;

  $('lblCaptureSource').textContent = `Parsed (${result.sourceFormat}) from ${sourceLabel}`;
  renderLintBanner(state.currentLint, result.yamlWarnings);
  renderSteps();
  log(`Loaded "${result.plan.appName}" with ${result.plan.steps.length} step(s).`, 'ok');
  return true;
}

// --- Execution Engine ---
async function runSingleStep(index) {
  const plan = state.currentPlan;
  if (!plan || !plan.steps[index]) return false;

  const step = plan.steps[index];

  if (step.type === ACTION_TYPES.MANUAL_STEP) {
    step.status = 'paused';
    step.resultMessage = 'Waiting for you to complete this manual step, then click "Done — Continue".';
    state.pausedOnStepIndex = index;
    renderSteps();
    log(`Paused on manual step ${index + 1}: ${step.title}`, 'warn');
    return 'paused';
  }

  if (step.type === ACTION_TYPES.CREATE_SHAREPOINT_LIST) {
    if (!state.selectedSharePointTabId) {
      await refreshConnectedTabs();
    }
    step.status = 'running';
    step.resultMessage = 'Creating SharePoint list & columns via open SharePoint tab...';
    renderSteps();

    const resp = await sendBg({
      type: MESSAGE_TYPES.SHAREPOINT_EXECUTE_ACTION,
      tabId: state.selectedSharePointTabId,
      action: step
    });

    if (resp.ok) {
      step.status = 'done';
      step.resultMessage = resp.note || `Created list '${step.listName}'`;
      renderSteps();
      log(`Step ${index + 1} succeeded: ${step.resultMessage}`, 'ok');
      return true;
    } else {
      step.status = 'error';
      step.resultMessage = resp.error || 'SharePoint list creation failed. Tip: click "📋 Console" to paste into F12 Console on your SharePoint site.';
      renderSteps();
      log(`Step ${index + 1} failed: ${step.resultMessage}`, 'err');
      return false;
    }
  }

  if (step.type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW) {
    if (!state.selectedFlowTabId) {
      await refreshConnectedTabs();
    }
    const pkg = buildPowerAutomatePackage(step, { siteUrlOverride: getSelectedSharePointWebUrl() });

    step.status = 'running';
    step.resultMessage = `Uploading '${pkg.fileName}' to make.powerautomate.com...`;
    renderSteps();

    const resp = await sendBg({
      type: MESSAGE_TYPES.FLOW_IMPORT_PACKAGE,
      tabId: state.selectedFlowTabId,
      payload: {
        flowName: pkg.flowName,
        fileName: pkg.fileName,
        zipBase64: pkg.zipBase64
      }
    });

    if (resp.ok) {
      step.status = 'paused';
      step.resultMessage = resp.note || `Uploaded '${pkg.fileName}'. Finish mapping connections in Power Automate, then click "✓ Done — Continue".`;
      state.pausedOnStepIndex = index;
      renderSteps();
      log(`Step ${index + 1}: ${step.resultMessage}`, 'ok');
      return 'paused';
    } else {
      // Automatic safe fallback: download the .zip package so the user can import it cleanly
      downloadZipBytes(pkg.zipBytes, pkg.fileName);
      step.status = 'paused';
      step.resultMessage = `Downloaded '${pkg.fileName}'. Open make.powerautomate.com -> My flows -> Import -> Import Package (Legacy), upload the zip, then click "✓ Done — Continue".`;
      state.pausedOnStepIndex = index;
      renderSteps();
      log(`Step ${index + 1}: Downloaded '${pkg.fileName}' for Legacy Package Import.`, 'warn');
      return 'paused';
    }
  }

  if (!state.selectedStudioTabId) {
    await refreshConnectedTabs();
    if (!state.selectedStudioTabId) {
      step.status = 'error';
      step.resultMessage = 'No make.powerapps.com tab found. Open your Canvas App in Power Apps Studio first.';
      renderSteps();
      log(step.resultMessage, 'err');
      return false;
    }
  }

  step.status = 'running';
  step.resultMessage = 'Executing in Power Apps Studio...';
  renderSteps();

  let clipboardPreloaded = false;
  if (step.type === ACTION_TYPES.PASTE_YAML && step.yaml) {
    try {
      await navigator.clipboard.writeText(step.yaml);
      clipboardPreloaded = true;
    } catch {
      clipboardPreloaded = false;
    }
  }

  const payload = {
    ...step,
    clipboardPreloaded,
    allowDestructive: $('chkAllowDelete').checked
  };

  const resp = await sendBg({
    type: MESSAGE_TYPES.STUDIO_EXECUTE_ACTION,
    tabId: state.selectedStudioTabId,
    action: payload
  });

  if (resp.ok) {
    step.status = 'done';
    const markerErrors = (resp.markers || []).filter((m) => m.severity === 'error');
    if (markerErrors.length > 0) {
      step.resultMessage = `Applied (${resp.method || 'ok'}), but Power Fx flagged: ${markerErrors[0].message}`;
      log(`Step ${index + 1} applied with Power Fx warning: ${markerErrors[0].message}`, 'warn');
    } else {
      step.resultMessage = resp.note || resp.warning || `Completed (${resp.method || resp.screenName || resp.property || 'ok'})`;
      log(`Step ${index + 1} succeeded: ${step.title}`, 'ok');
    }
    renderSteps();
    return true;
  } else {
    step.status = 'error';
    step.resultMessage = resp.error || 'Step execution failed.';
    renderSteps();
    log(`Step ${index + 1} failed: ${step.resultMessage}`, 'err');
    return false;
  }
}

async function runAllRemaining(startIndex = 0) {
  const plan = state.currentPlan;
  if (!plan || state.isRunning) return;

  state.isRunning = true;
  state.stopRequested = false;
  $('btnStopRun').classList.remove('hidden');
  $('btnRunAll').disabled = true;
  $('btnRunNext').disabled = true;

  for (let i = startIndex; i < plan.steps.length; i++) {
    if (state.stopRequested) {
      log('Execution stopped by user.', 'warn');
      break;
    }
    if (plan.steps[i].status === 'done') continue;

    const outcome = await runSingleStep(i);
    if (outcome === 'paused') {
      break;
    }
    if (outcome === false) {
      log(`Halted on step ${i + 1}. Fix the issue or retry that step individually.`, 'err');
      break;
    }
    // Short settling pause between Studio UI actions
    await new Promise((r) => setTimeout(r, 320));
  }

  state.isRunning = false;
  $('btnStopRun').classList.add('hidden');
  $('btnRunAll').disabled = false;
  $('btnRunNext').disabled = false;
  renderSteps();
}

// --- Copilot Prompt Studio ---
function initPromptTab() {
  const grid = $('connectorsGrid');
  grid.innerHTML = '';

  for (const conn of BASELINE_M365_CONNECTORS) {
    const label = document.createElement('label');
    label.className = 'connector-chip';
    label.title = `${conn.description} (${conn.tier})`;
    const checked = state.selectedConnectors.has(conn.id) ? 'checked' : '';
    label.innerHTML = `<input type="checkbox" value="${conn.id}" ${checked} /><span>${escapeHtml(conn.name)}</span>`;
    label.querySelector('input').addEventListener('change', (e) => {
      if (e.target.checked) state.selectedConnectors.add(conn.id);
      else state.selectedConnectors.delete(conn.id);
    });
    grid.appendChild(label);
  }

  document.querySelectorAll('#formFactorGroup .seg-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.formFactor = btn.dataset.value;
      document.querySelectorAll('#formFactorGroup .seg-btn').forEach((b) => {
        b.classList.toggle('is-active', b === btn);
      });
    });
  });

  const generateCurrentPrompt = async () => {
    let studioContext = null;
    if ($('chkIncludeContext').checked && state.selectedStudioTabId) {
      const insp = await sendBg({
        type: MESSAGE_TYPES.STUDIO_INSPECT,
        tabId: state.selectedStudioTabId
      });
      if (insp.ok) {
        studioContext = insp;
        state.lastStudioInspection = insp;
      }
    }

    return buildCopilotSystemPrompt({
      formFactor: state.formFactor,
      connectors: Array.from(state.selectedConnectors),
      userGoal: $('txtAppGoal').value,
      studioContext
    });
  };

  $('btnCopyPrompt').addEventListener('click', async () => {
    const prompt = await generateCurrentPrompt();
    await navigator.clipboard.writeText(prompt);
    log('Copied M365 Copilot prompt to clipboard! Paste into Copilot M365 chat.', 'ok');
  });

  $('btnCopyAgentDoc').addEventListener('click', async () => {
    const agentPrompt = buildCopilotSystemPrompt({
      formFactor: state.formFactor,
      connectors: Array.from(state.selectedConnectors),
      userGoal: ''
    });
    await navigator.clipboard.writeText(agentPrompt);
    log('Copied reusable M365 Copilot Agent Builder instructions to clipboard!', 'ok');
  });

  $('btnInjectPrompt').addEventListener('click', async () => {
    const prompt = await generateCurrentPrompt();
    await navigator.clipboard.writeText(prompt).catch(() => {});
    const resp = await sendBg({
      type: MESSAGE_TYPES.COPILOT_INJECT_PROMPT,
      tabId: state.selectedCopilotTabId,
      prompt,
      focusTab: true
    });
    if (resp.ok) {
      log(`Injected prompt into M365 Copilot (${resp.method || 'ready'}) — press Enter in Copilot!`, 'ok');
    } else {
      log(`${resp.error} (Copied to clipboard instead — paste with Ctrl+V!)`, 'warn');
    }
  });
}

// --- Studio Inspector ---
async function inspectActiveStudio() {
  if (!state.selectedStudioTabId) {
    await refreshConnectedTabs();
  }
  if (!state.selectedStudioTabId) {
    log('No Power Apps Studio tab open to inspect.', 'warn');
    return;
  }

  const resp = await sendBg({
    type: MESSAGE_TYPES.STUDIO_INSPECT,
    tabId: state.selectedStudioTabId
  });
  if (!resp.ok) {
    log(`Inspect failed: ${resp.error}`, 'err');
    return;
  }

  state.lastStudioInspection = resp;
  $('inspControl').textContent = resp.activeControl || '(none)';
  $('inspProperty').textContent = resp.activeProperty || '(none)';
  $('inspMethod').textContent = resp.formulaMethod || 'dom';
  $('inspFormula').textContent = resp.currentFormula || '(empty)';

  const errors = resp.errors || [];
  $('inspErrorCount').textContent = String(errors.length);
  const errEl = $('inspErrorsList');
  if (errors.length === 0) {
    errEl.innerHTML = '<div class="muted text-xs">No active formula or App Checker errors detected.</div>';
  } else {
    errEl.innerHTML = errors
      .map((e) => `<div class="step-result step-result--err">${escapeHtml(e)}</div>`)
      .join('');
  }

  const tree = resp.treeItems || [];
  $('inspTreeCount').textContent = String(tree.length);
  const treeEl = $('inspTreeList');
  treeEl.innerHTML = '';
  if (tree.length === 0) {
    treeEl.innerHTML = '<div class="muted text-xs">No Tree View items visible. Open Tree View in Power Apps Studio.</div>';
  } else {
    for (const item of tree) {
      const row = document.createElement('div');
      row.className = `tree-row ${item.selected ? 'tree-row--selected' : ''}`;
      const pad = Math.max(0, (item.level - 1) * 10);
      row.innerHTML = `
        <span style="padding-left:${pad}px">${escapeHtml(item.name)}</span>
        <div class="btn-group">
          <button class="btn btn--ghost btn--xs" data-select="${escapeHtml(item.name)}">Select</button>
          <button class="btn btn--ghost btn--xs" data-copy-yaml="${escapeHtml(item.name)}">YAML</button>
        </div>
      `;
      row.querySelector('[data-select]').addEventListener('click', async () => {
        await sendBg({
          type: MESSAGE_TYPES.STUDIO_EXECUTE_ACTION,
          tabId: state.selectedStudioTabId,
          action: { type: ACTION_TYPES.SELECT_CONTROL, control: item.name }
        });
        inspectActiveStudio();
      });
      row.querySelector('[data-copy-yaml]').addEventListener('click', async () => {
        const yamlResp = await sendBg({
          type: MESSAGE_TYPES.STUDIO_EXECUTE_ACTION,
          tabId: state.selectedStudioTabId,
          action: { type: ACTION_TYPES.COPY_CONTROL_YAML, control: item.name }
        });
        if (yamlResp.ok && yamlResp.yaml) {
          await navigator.clipboard.writeText(yamlResp.yaml);
          log(`Copied live YAML of '${item.name}' to clipboard!`, 'ok');
        } else {
          log(yamlResp.error || `Could not extract YAML for '${item.name}'.`, 'warn');
        }
      });
      treeEl.appendChild(row);
    }
  }
}

// --- Calibrator ---
async function runSelectorSelfTest() {
  if (!state.selectedStudioTabId) {
    await refreshConnectedTabs();
  }
  const container = $('selectorList');
  container.innerHTML = '';

  let report = {};
  if (state.selectedStudioTabId) {
    const resp = await sendBg({
      type: MESSAGE_TYPES.STUDIO_TEST_SELECTORS,
      tabId: state.selectedStudioTabId
    });
    if (resp.ok) {
      report = resp.report || {};
      $('lblCalibrateStatus').textContent = 'Self-test completed.';
    } else {
      $('lblCalibrateStatus').textContent = resp.error || 'Self-test failed.';
    }
  } else {
    $('lblCalibrateStatus').textContent = 'Open make.powerapps.com to test selectors.';
  }

  for (const key of Object.keys(DEFAULT_STUDIO_SELECTORS)) {
    const info = report[key] || { found: false, matchedSelector: null, customOverride: '' };
    const row = document.createElement('div');
    row.className = 'selector-row';
    const dotClass = info.found ? 'status-dot--ok' : 'status-dot--off';
    const matchText = info.customOverride
      ? `Custom: ${info.customOverride}`
      : info.matchedSelector || 'Not currently visible';

    row.innerHTML = `
      <div class="selector-row__info">
        <div><span class="status-dot ${dotClass}" style="display:inline-block;margin-right:6px;"></span><strong>${escapeHtml(key)}</strong></div>
        <div class="selector-row__match" title="${escapeHtml(matchText)}">${escapeHtml(matchText)}</div>
      </div>
      <button class="btn btn--secondary btn--xs" data-pick="${escapeHtml(key)}">🎯 Pick</button>
    `;
    row.querySelector('[data-pick]').addEventListener('click', async () => {
      if (!state.selectedStudioTabId) {
        log('Open make.powerapps.com before using the Element Picker.', 'warn');
        return;
      }
      await sendBg({
        type: MESSAGE_TYPES.STUDIO_START_PICKER,
        tabId: state.selectedStudioTabId,
        targetKey: key
      });
      $('lblCalibrateStatus').textContent = `Click "${key}" inside Power Apps Studio...`;
    });
    container.appendChild(row);
  }
}

// --- Bootstrap ---
async function init() {
  initTabs();
  initPromptTab();
  await refreshConnectedTabs();
  await runSelectorSelfTest();

  // Check if Copilot already pushed a captured plan before Side Panel opened
  const latest = await sendBg({ type: MESSAGE_TYPES.GET_LATEST_CAPTURED });
  if (latest.ok && latest.payload?.rawText) {
    $('txtPlanInput').value = latest.payload.rawText;
    parseAndLoadInput(latest.payload.rawText, 'M365 Copilot tab');
  }

  $('btnRefreshTabs').addEventListener('click', refreshConnectedTabs);

  $('selectStudioTab').addEventListener('change', (e) => {
    state.selectedStudioTabId = e.target.value ? Number(e.target.value) : null;
  });

  $('selectCopilotTab').addEventListener('change', (e) => {
    state.selectedCopilotTabId = e.target.value ? Number(e.target.value) : null;
  });

  $('selectSharePointTab').addEventListener('change', (e) => {
    state.selectedSharePointTabId = e.target.value ? Number(e.target.value) : null;
  });

  $('selectFlowTab').addEventListener('change', (e) => {
    state.selectedFlowTabId = e.target.value ? Number(e.target.value) : null;
  });

  $('btnParsePlan').addEventListener('click', () => {
    parseAndLoadInput($('txtPlanInput').value, 'Editor');
  });

  $('btnPasteClipboard').addEventListener('click', async () => {
    try {
      const txt = await navigator.clipboard.readText();
      $('txtPlanInput').value = txt;
      parseAndLoadInput(txt, 'Clipboard');
    } catch {
      log('Clipboard read denied by browser. Click inside the box and press Ctrl+V instead.', 'warn');
    }
  });

  $('btnLoadSample').addEventListener('click', () => {
    const sampleStr = JSON.stringify(SAMPLE_SHAREPOINT_APP_PLAN, null, 2);
    $('txtPlanInput').value = sampleStr;
    parseAndLoadInput(sampleStr, 'Built-in Baseline M365 SharePoint Sample');
  });

  $('btnRunAll').addEventListener('click', () => runAllRemaining(0));

  $('btnRunNext').addEventListener('click', async () => {
    if (!state.currentPlan) return;
    const nextIdx = state.currentPlan.steps.findIndex((s) => s.status !== 'done');
    if (nextIdx === -1) {
      log('All steps in this plan are already completed.', 'ok');
      return;
    }
    await runSingleStep(nextIdx);
  });

  $('btnStopRun').addEventListener('click', () => {
    state.stopRequested = true;
  });

  $('btnResetPlan').addEventListener('click', () => {
    if (!state.currentPlan) return;
    for (const s of state.currentPlan.steps) {
      s.status = 'pending';
      s.resultMessage = '';
    }
    state.pausedOnStepIndex = null;
    renderSteps();
    log('Plan reset to pending.', 'info');
  });

  $('btnInspectStudio').addEventListener('click', inspectActiveStudio);

  $('btnSendErrorsToCopilot').addEventListener('click', async () => {
    if (!state.lastStudioInspection) await inspectActiveStudio();
    const insp = state.lastStudioInspection || {};
    const prompt = buildErrorFeedbackPrompt({
      errors: insp.errors || [],
      treeItems: insp.treeItems || [],
      activeControl: insp.activeControl || '',
      activeProperty: insp.activeProperty || '',
      currentFormula: insp.currentFormula || ''
    });
    await navigator.clipboard.writeText(prompt).catch(() => {});
    const resp = await sendBg({
      type: MESSAGE_TYPES.COPILOT_INJECT_PROMPT,
      tabId: state.selectedCopilotTabId,
      prompt,
      focusTab: true
    });
    if (resp.ok) {
      log('Sent Studio errors & context back to M365 Copilot!', 'ok');
    } else {
      log('Copied Studio error feedback prompt to clipboard — paste into M365 Copilot!', 'ok');
    }
  });

  $('btnTestSelectors').addEventListener('click', runSelectorSelfTest);

  $('btnResetSelectors').addEventListener('click', async () => {
    await chrome.storage.local.remove(STORAGE_CUSTOM_SELECTORS);
    $('lblCalibrateStatus').textContent = 'Custom selector overrides cleared.';
    await runSelectorSelfTest();
  });

  // Listen for live pushes from M365 Copilot tab & Element Picker
  chrome.runtime.onMessage.addListener((msg) => {
    if (!msg || !msg.type) return;

    if (msg.type === MESSAGE_TYPES.COPILOT_PLAN_CAPTURED && msg.payload?.rawText) {
      $('txtPlanInput').value = msg.payload.rawText;
      parseAndLoadInput(msg.payload.rawText, 'M365 Copilot tab');
      // Switch to Execute tab automatically
      document.querySelector('.tab[data-tab="execute"]')?.click();
    }

    if (msg.type === MESSAGE_TYPES.STUDIO_PICKER_RESULT) {
      log(`Saved custom selector for '${msg.targetKey}': ${msg.selector}`, 'ok');
      runSelectorSelfTest();
    }
  });
}

init();
