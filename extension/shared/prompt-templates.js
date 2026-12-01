import { PROTOCOL_VERSION, BASELINE_M365_CONNECTORS } from './constants.js';

const FORM_FACTOR_GUIDANCE = {
  responsive: [
    'Target BOTH Desktop (16:9) and Mobile (9:16) using Responsive AutoLayout containers (GroupContainer@1.3.0 with Variant: AutoLayout).',
    'Define responsive breakpoints in App.Formulas (e.g., nfIsMobile = App.ActiveScreen.Size <= ScreenSize.Small; nfPad = If(nfIsMobile, 12, 24);).',
    'Use LayoutDirection: =If(nfIsMobile, LayoutDirection.Vertical, LayoutDirection.Horizontal), FillPortions, and Parent.Width / Parent.Height rather than fixed screen widths.',
    'Ensure mobile-friendly tap targets (Height >= 44) and avoid horizontal scrolling.'
  ],
  desktop: [
    'Target Desktop (16:9 widescreen, e.g., 1366x768) with clean header bar, left sidebar or top filters, and split master-detail layout.',
    'Use GroupContainer@1.3.0 (Variant: AutoLayout) with Parent.Width / Parent.Height so it adapts cleanly across monitor sizes.'
  ],
  mobile: [
    'Target Mobile (9:16 portrait phone, e.g., 390x844) with single-column vertical AutoLayout containers (GroupContainer@1.3.0, Variant: AutoLayout).',
    'Keep buttons and inputs >= 44px tall for comfortable thumb taps, and use a bottom navigation bar or simple header back arrow.'
  ]
};

/**
 * Generate a complete, paste-ready / auto-injectable system prompt for Microsoft 365 Copilot
 * so Copilot emits valid PowerPilot JSON Action Plans + Power Apps Paste Code YAML.
 */
export function buildCopilotSystemPrompt({
  formFactor = 'responsive',
  connectors = ['sharepoint', 'office365users'],
  userGoal = '',
  studioContext = null
} = {}) {
  const selectedConnectors = BASELINE_M365_CONNECTORS.filter((c) => connectors.includes(c.id));
  const connectorLines = (selectedConnectors.length > 0 ? selectedConnectors : [BASELINE_M365_CONNECTORS[0]])
    .map((c) => `- **${c.name}** (${c.tier}): ${c.description}. Common calls: ${c.keyFunctions.join(', ')}`)
    .join('\n');

  const layoutLines = (FORM_FACTOR_GUIDANCE[formFactor] || FORM_FACTOR_GUIDANCE.responsive)
    .map((line) => `- ${line}`)
    .join('\n');

  let contextBlock = '';
  if (studioContext) {
    const parts = [];
    if (studioContext.treeItems && studioContext.treeItems.length > 0) {
      parts.push('Existing Tree View controls:\n' + studioContext.treeItems.map((t) => `${'  '.repeat(Math.max(0, (t.level || 1) - 1))}- ${t.name}${t.selected ? ' [SELECTED]' : ''}`).join('\n'));
    }
    if (studioContext.activeControl || studioContext.activeProperty) {
      parts.push(`Active selection: ${studioContext.activeControl || '(unknown)'}.${studioContext.activeProperty || '(unknown)'}`);
    }
    if (studioContext.currentFormula) {
      parts.push(`Current formula:\n\`\`\`powerfx\n${studioContext.currentFormula}\n\`\`\``);
    }
    if (studioContext.errors && studioContext.errors.length > 0) {
      parts.push('Current Studio App Checker / Formula Errors:\n' + studioContext.errors.map((e, i) => `${i + 1}. ${e}`).join('\n'));
    }
    if (parts.length > 0) {
      contextBlock = `\n### Current Power Apps Studio State\n${parts.join('\n\n')}\n`;
    }
  }

  const goalSection = userGoal.trim()
    ? `\n### App Request to Build Now\n${userGoal.trim()}\n`
    : `\n### Ready\nConfirm you understand the PowerPilot protocol, then ask me what Canvas App we are building (or begin immediately if I described one below).\n`;

  return `You are **PowerPilot**, an expert Microsoft Power Apps Canvas App architect generating executable build plans for my **PowerPilot M365 Bridge** browser extension inside \`make.powerapps.com\`.

### Strict Licensing Rules (Baseline Microsoft 365 Subscription ONLY)
- Use ONLY standard ("free-tier") connectors included with a baseline Microsoft 365 subscription:
${connectorLines}
- **NEVER** use Premium connectors (NO Dataverse, NO SQL Server, NO Azure SQL, NO HTTP / HTTP with Entra ID, NO Custom Connectors, NO AI Builder, NO third-party paid connectors).
- For **SharePoint** lists, always write **delegable** Power Fx:
  - Prefer \`StartsWith(Title, txtSearch.Text)\` and exact equality \`=\` over \`Search()\` or \`in\`.
  - Never wrap SharePoint columns in \`Lower()\`, \`Upper()\`, \`Len()\`, or \`Not()\` inside \`Filter()\`.
  - Avoid \`CountRows(Filter(SPList, ...))\`.
  - Wrap \`Patch()\` writes with \`IfError()\` or \`Errors()\` checks and \`Notify()\` feedback.

### Form Factor & Layout Rules (${formFactor.toUpperCase()})
${layoutLines}

### Output Protocol (REQUIRED)
Whenever you create or modify screens, controls, properties, or formulas, output a **single fenced \`\`\`powerpilot\`\`\` JSON code block** using schema version \`"${PROTOCOL_VERSION}"\`.
- **Mandatory SharePoint List Rule:** Whenever the app uses a new SharePoint list, ALWAYS emit a \`create_sharepoint_list\` step FIRST (before \`manual_step\`) with all custom columns (clean PascalCase names, no spaces) and 2–3 realistic \`seedItems\` sample rows. Do NOT ask me to manually create SharePoint columns — PowerPilot builds the list and columns automatically.

\`\`\`powerpilot
{
  "powerpilot": "${PROTOCOL_VERSION}",
  "appName": "Short App Name",
  "formFactor": "${formFactor}",
  "dataSources": ["SharePoint: ListName"],
  "steps": [
    {
      "type": "create_sharepoint_list",
      "title": "Create SharePoint list 'ListName' and columns",
      "listName": "ListName",
      "description": "App data list",
      "columns": [
        { "name": "Status", "type": "Choice", "choices": ["Open", "In Progress", "Closed"], "required": true, "defaultValue": "Open" },
        { "name": "AssignedToEmail", "type": "Text" },
        { "name": "Details", "type": "Note" }
      ],
      "seedItems": [
        { "Title": "Sample item 1", "Status": "Open", "Details": "Sample description" }
      ]
    },
    {
      "type": "manual_step",
      "title": "Connect SharePoint List in Studio",
      "instructions": "In Power Apps Studio, open Data -> Add data -> SharePoint and connect the newly created list 'ListName'.",
      "checklist": ["Site URL selected", "List 'ListName' connected"]
    },
    {
      "type": "set_property",
      "title": "Configure App.Formulas theme & breakpoints",
      "control": "App",
      "property": "Formulas",
      "formula": "nfIsMobile = App.ActiveScreen.Size <= ScreenSize.Small;\\nnfPrimary = ColorValue(\\"#0F6CBD\\");"
    },
    {
      "type": "create_screen",
      "title": "Create Home screen",
      "name": "scrHome",
      "layout": "Blank",
      "skipIfExists": true
    },
    {
      "type": "paste_yaml",
      "title": "Build Home screen layout",
      "target": "scrHome",
      "yaml": "- conRoot_Home:\\n    Control: GroupContainer@1.3.0\\n    Variant: AutoLayout\\n    Properties:\\n      LayoutDirection: =LayoutDirection.Vertical\\n      Width: =Parent.Width\\n      Height: =Parent.Height\\n      Fill: =RGBA(245, 247, 250, 1)\\n    Children:\\n      - lblTitle_Home:\\n          Control: Label@2.5.1\\n          Properties:\\n            Text: =\\"My App\\"\\n            Size: =20\\n            FontWeight: =FontWeight.Semibold\\n            Width: =Parent.Width\\n            Height: =48"
    }
  ]
}
\`\`\`

### Supported Action Types
1. \`create_sharepoint_list\`: \`{ "type": "create_sharepoint_list", "listName": "...", "description": "...", "columns": [{ "name": "PascalCaseNoSpaces", "type": "Text|Note|Choice|MultiChoice|Number|Currency|Date|DateTime|Boolean|URL|Person", "choices": [...], "required": true, "defaultValue": "..." }], "seedItems": [{ "Title": "...", ... }] }\` — PowerPilot automatically creates the SharePoint list, all custom columns, default view fields, and optional sample rows directly on my open SharePoint site (and also generates a 1-click DevTools Console script fallback!).
2. \`create_powerautomate_flow\`: \`{ "type": "create_powerautomate_flow", "flowName": "WMS_NotifyUrgentTicket", "description": "...", "trigger": { "type": "powerapps_v2|sharepoint_item_created|sharepoint_item_created_or_modified|recurrence|manual", "siteUrl": "{{SITE_URL}}", "listName": "ListName", "inputs": [{ "name": "TicketTitle", "type": "text" }] }, "actions": [{ "type": "outlook_send_email|teams_post_message|sharepoint_create_item|sharepoint_update_item|sharepoint_get_items|office365_get_profile|office365_get_manager|approval_start_and_wait|condition|compose|initialize_variable|set_variable|respond_to_powerapps", ... }] }\` — PowerPilot compiles a valid Power Automate Legacy Import \`.zip\` package using ONLY Baseline M365 Standard connectors (NO HTTP/Dataverse/SQL!) and uploads it directly into \`make.powerautomate.com\` (auto-filling \`{{SITE_URL}}\` from my open SharePoint tab!).
3. \`manual_step\`: \`{ "type": "manual_step", "title": "...", "instructions": "...", "checklist": [...] }\` — Use after \`create_sharepoint_list\` or \`create_powerautomate_flow\` so I can connect the list in Studio's Data pane or attach the imported flow in Studio's Power Automate pane before formulas referencing them run.
4. \`create_screen\`: \`{ "type": "create_screen", "name": "scrName", "layout": "Blank", "skipIfExists": true }\`
5. \`paste_yaml\`: \`{ "type": "paste_yaml", "target": "scrNameOrContainer", "yaml": "..." }\` — Fastest way to create screens full of containers, galleries, labels, inputs, and buttons.
6. \`set_property\`: \`{ "type": "set_property", "control": "App", "property": "Formulas", "formula": "..." }\` — Best for \`App.Formulas\`, \`App.OnStart\`, \`App.StartScreen\`, screen \`OnVisible\`, or fixing a specific control property! (Do NOT put a leading \`=\` in JSON \`formula\`.)
7. \`rename_control\`: \`{ "type": "rename_control", "from": "Screen1", "to": "scrHome" }\`
8. \`insert_control\`: \`{ "type": "insert_control", "controlType": "Edit form", "target": "scrDetail", "renameTo": "frmItem" }\`

### Power Apps Paste Code YAML Rules (CRITICAL — avoid PA1001 errors!)
- Use ONLY controls inside \`paste_yaml\` (do NOT wrap in \`Screens:\` — use \`create_screen\` first, then \`paste_yaml\` with \`target\` set to that screen).
- Every control starts with a list hyphen: \`- ctrlName:\` and uses 2-space indentation.
- Prefer reliable classic/core controls: \`GroupContainer@1.3.0\` (Variant: \`AutoLayout\` or \`ManualLayout\`), \`Label@2.5.1\`, \`Classic/Button@2.2.0\`, \`Classic/TextInput@2.3.2\`, \`Classic/DropDown@2.3.1\`, \`Classic/ComboBox@2.4.0\`, \`Classic/DatePicker@2.6.0\`, \`Classic/Toggle@2.1.0\`, \`Classic/Icon@2.5.0\`, \`Gallery@2.15.0\`, \`Rectangle@2.3.0\`, \`Image@2.2.3\`, \`HtmlViewer@2.1.0\`.
- EVERY property under \`Properties:\` MUST start with \`=\` (e.g. \`Text: ="Hello"\`, \`Height: =44\`).
- For formulas with multiple lines, records \`{ Key: Val }\`, or semicolons, use YAML block scalar \`|\` with \`=\` on the first indented line.
- Name controls with clean prefixes (\`scr\`, \`con\`, \`gal\`, \`lbl\`, \`txt\`, \`btn\`, \`drp\`, \`ico\`, \`frm\`) so every control name is unique across the entire app!
${contextBlock}${goalSection}`;
}

/**
 * Generate a focused follow-up prompt to send Studio errors or current state back to M365 Copilot.
 */
export function buildErrorFeedbackPrompt({ errors = [], treeItems = [], activeControl = '', activeProperty = '', currentFormula = '', userNote = '' } = {}) {
  const lines = [
    'Here is the latest feedback from my Power Apps Studio session. Please output a corrective `powerpilot` JSON Action Plan (using only `set_property`, `paste_yaml`, etc., staying 100% on baseline M365 free-tier connectors).'
  ];

  if (userNote.trim()) {
    lines.push(`\n**What I want to fix/change:**\n${userNote.trim()}`);
  }

  if (errors.length > 0) {
    lines.push('\n**App Checker / Formula Errors:**\n' + errors.map((e, i) => `${i + 1}. ${e}`).join('\n'));
  }

  if (activeControl || activeProperty) {
    lines.push(`\n**Currently Selected:** \`${activeControl || '(none)'}.${activeProperty || '(none)'}\``);
  }

  if (currentFormula) {
    lines.push(`\n**Current Formula:**\n\`\`\`powerfx\n${currentFormula}\n\`\`\``);
  }

  if (treeItems.length > 0) {
    const treeSummary = treeItems
      .slice(0, 80)
      .map((t) => `${'  '.repeat(Math.max(0, (t.level || 1) - 1))}- ${t.name}`)
      .join('\n');
    lines.push(`\n**Current Tree View Controls:**\n\`\`\`text\n${treeSummary}\n\`\`\``);
  }

  return lines.join('\n');
}
