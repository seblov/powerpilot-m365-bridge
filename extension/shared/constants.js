export const PROTOCOL_VERSION = '1.0';

export const ACTION_TYPES = Object.freeze({
  MANUAL_STEP: 'manual_step',
  CREATE_SHAREPOINT_LIST: 'create_sharepoint_list',
  CREATE_POWERAUTOMATE_FLOW: 'create_powerautomate_flow',
  CREATE_SCREEN: 'create_screen',
  PASTE_YAML: 'paste_yaml',
  SELECT_CONTROL: 'select_control',
  SELECT_PROPERTY: 'select_property',
  SET_FORMULA: 'set_formula',
  SET_PROPERTY: 'set_property',
  INSERT_CONTROL: 'insert_control',
  RENAME_CONTROL: 'rename_control',
  DELETE_CONTROL: 'delete_control',
  COPY_CONTROL_YAML: 'copy_control_yaml',
  WAIT: 'wait'
});

export const MESSAGE_TYPES = Object.freeze({
  // Frame registration & discovery
  STUDIO_REGISTER: 'POWERPILOT_STUDIO_REGISTER',
  STUDIO_PING: 'POWERPILOT_STUDIO_PING',
  COPILOT_REGISTER: 'POWERPILOT_COPILOT_REGISTER',
  SHAREPOINT_REGISTER: 'POWERPILOT_SHAREPOINT_REGISTER',
  FLOW_REGISTER: 'POWERPILOT_FLOW_REGISTER',

  // SharePoint Online automation
  SHAREPOINT_EXECUTE_ACTION: 'POWERPILOT_SHAREPOINT_EXECUTE_ACTION',
  SHAREPOINT_GET_SITE_INFO: 'POWERPILOT_SHAREPOINT_GET_SITE_INFO',

  // Power Automate automation
  FLOW_IMPORT_PACKAGE: 'POWERPILOT_FLOW_IMPORT_PACKAGE',

  // Copilot <-> Background <-> Side Panel
  COPILOT_PLAN_CAPTURED: 'POWERPILOT_COPILOT_PLAN_CAPTURED',
  COPILOT_INJECT_PROMPT: 'POWERPILOT_COPILOT_INJECT_PROMPT',
  GET_CONNECTED_TABS: 'POWERPILOT_GET_CONNECTED_TABS',
  GET_LATEST_CAPTURED: 'POWERPILOT_GET_LATEST_CAPTURED',
  OPEN_SIDEPANEL: 'POWERPILOT_OPEN_SIDEPANEL',

  // Side Panel <-> Background <-> Studio
  STUDIO_EXECUTE_ACTION: 'POWERPILOT_STUDIO_EXECUTE_ACTION',
  STUDIO_INSPECT: 'POWERPILOT_STUDIO_INSPECT',
  STUDIO_READ_ERRORS: 'POWERPILOT_STUDIO_READ_ERRORS',
  STUDIO_TEST_SELECTORS: 'POWERPILOT_STUDIO_TEST_SELECTORS',
  STUDIO_START_PICKER: 'POWERPILOT_STUDIO_START_PICKER',
  STUDIO_PICKER_RESULT: 'POWERPILOT_STUDIO_PICKER_RESULT'
});

export const BASELINE_M365_CONNECTORS = Object.freeze([
  {
    id: 'sharepoint',
    name: 'SharePoint',
    tier: 'Standard (Included in M365)',
    description: 'Lists & Document Libraries as structured app databases',
    keyFunctions: ['Filter', 'LookUp', 'Patch', 'Defaults', 'Remove', 'SortByColumns', 'StartsWith', 'Refresh']
  },
  {
    id: 'office365users',
    name: 'Office 365 Users',
    tier: 'Standard (Included in M365)',
    description: 'User profiles, photos, managers, org directory lookup',
    keyFunctions: ['Office365Users.MyProfileV2()', 'Office365Users.SearchUserV2()', 'Office365Users.UserPhotoV2()', 'Office365Users.ManagerV2()']
  },
  {
    id: 'outlook',
    name: 'Office 365 Outlook',
    tier: 'Standard (Included in M365)',
    description: 'Send emails, read mail, create calendar invites',
    keyFunctions: ['Office365Outlook.SendEmailV2()', 'Office365Outlook.V4CalendarPostItem()', 'Office365Outlook.GetEmailsV3()']
  },
  {
    id: 'teams',
    name: 'Microsoft Teams',
    tier: 'Standard (Included in M365)',
    description: 'Post channel/chat messages, list teams & channels',
    keyFunctions: ['MicrosoftTeams.PostMessageToChannel()', 'MicrosoftTeams.GetAllTeams()', 'MicrosoftTeams.GetChannelsForGroup()']
  },
  {
    id: 'onedrive_excel',
    name: 'OneDrive & Excel Online (Business)',
    tier: 'Standard (Included in M365)',
    description: 'Lightweight Excel tables & file storage in OneDrive/SharePoint',
    keyFunctions: ['Patch', 'Filter', 'ClearCollect']
  },
  {
    id: 'planner',
    name: 'Planner & Approvals',
    tier: 'Standard (Included in M365)',
    description: 'Task buckets, checklists, and standard approval flows',
    keyFunctions: ['Planner.ListMyTasks()', 'Planner.CreateTaskV3()']
  }
]);

export const POWERAPPS_CONTROL_CATALOG = Object.freeze({
  // Classic & Core Controls (universal across Canvas apps)
  'GroupContainer@1.3.0': { category: 'layout', variants: ['AutoLayout', 'ManualLayout'] },
  'GroupContainer': { category: 'layout', variants: ['AutoLayout', 'ManualLayout'] },
  'Label@2.5.1': { category: 'display' },
  'Label': { category: 'display' },
  'Classic/Button@2.2.0': { category: 'input' },
  'Classic/Button': { category: 'input' },
  'Classic/TextInput@2.3.2': { category: 'input' },
  'Classic/TextInput': { category: 'input' },
  'Classic/DropDown@2.3.1': { category: 'input' },
  'Classic/DropDown': { category: 'input' },
  'Classic/ComboBox@2.4.0': { category: 'input' },
  'Classic/ComboBox': { category: 'input' },
  'Classic/DatePicker@2.6.0': { category: 'input' },
  'Classic/DatePicker': { category: 'input' },
  'Classic/Toggle@2.1.0': { category: 'input' },
  'Classic/Toggle': { category: 'input' },
  'Classic/CheckBox@2.1.0': { category: 'input' },
  'Classic/CheckBox': { category: 'input' },
  'Classic/Radio@2.3.0': { category: 'input' },
  'Classic/Slider@2.1.0': { category: 'input' },
  'Classic/Icon@2.5.0': { category: 'display' },
  'Classic/Icon': { category: 'display' },
  'Gallery@2.15.0': { category: 'data', variants: ['BrowseLayout_Vertical_TwoTextVariant_ver5.0', 'Vertical', 'Horizontal', 'galleryVertical', 'galleryHorizontal'] },
  'Gallery': { category: 'data' },
  'Form@2.4.0': { category: 'data' },
  'Form': { category: 'data' },
  'FormViewer@2.3.0': { category: 'data' },
  'TypedDataCard@1.0.7': { category: 'data' },
  'Rectangle@2.3.0': { category: 'shape' },
  'Rectangle': { category: 'shape' },
  'Circle@2.3.0': { category: 'shape' },
  'Image@2.2.3': { category: 'media' },
  'Image': { category: 'media' },
  'HtmlViewer@2.1.0': { category: 'display' },
  'HtmlViewer': { category: 'display' },
  'Timer@2.1.0': { category: 'utility' },
  'Timer': { category: 'utility' },
  'BarcodeReader@1.0.0': { category: 'media' },
  'Camera@2.3.0': { category: 'media' },
  'AddMedia@2.2.1': { category: 'media' },

  // Modern Fluent UI Controls
  'Button': { category: 'modern' },
  'Button@0.0.45': { category: 'modern' },
  'Text': { category: 'modern' },
  'Text@0.0.51': { category: 'modern' },
  'TextInput': { category: 'modern' },
  'TextInput@0.0.54': { category: 'modern' },
  'Dropdown': { category: 'modern' },
  'Combobox': { category: 'modern' },
  'DatePicker': { category: 'modern' },
  'Checkbox': { category: 'modern' },
  'Toggle': { category: 'modern' },
  'Header': { category: 'modern' },
  'TabList': { category: 'modern' },
  'Badge': { category: 'modern' },
  'Spinner': { category: 'modern' },
  'ProgressBar': { category: 'modern' },
  'InfoButton': { category: 'modern' },
  'Link': { category: 'modern' },
  'Table': { category: 'modern' },
  'Screen': { category: 'screen' }
});

export const DEFAULT_STUDIO_SELECTORS = Object.freeze({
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
});
