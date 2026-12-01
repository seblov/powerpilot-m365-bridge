import { ACTION_TYPES } from './constants.js';
import { validateAndNormalizePowerAppsYaml } from './yaml-validator.js';

const PREMIUM_PATTERNS = [
  {
    id: 'premium-dataverse',
    regex: /\b(Dataverse|Common Data Service|cr[0-9a-f]{3}_[a-z0-9_]+|Relate\(|Unrelate\()/i,
    label: 'Dataverse (Premium)',
    suggestion: 'Use a SharePoint List for baseline M365 licensing instead of Dataverse.'
  },
  {
    id: 'premium-sql',
    regex: /\b(SQLServer|AzureSQL|dbo\.|ExecuteStoredProcedure|SqlConnector)\b/i,
    label: 'SQL Server / Azure SQL (Premium)',
    suggestion: 'Use SharePoint Lists or Excel Online (Business) on OneDrive/SharePoint for free-tier M365 apps.'
  },
  {
    id: 'premium-http',
    regex: /\b(HTTPWithAzureAD|HttpWithEntra|InvokeHttpRequest|CustomConnector|APIM)\b/i,
    label: 'HTTP / Custom Connector (Premium)',
    suggestion: 'Avoid HTTP/Custom Connectors; use standard M365 connectors (SharePoint, Office 365 Users, Outlook, Teams, Planner).'
  },
  {
    id: 'premium-thirdparty',
    regex: /\b(Salesforce|ServiceNow|OracleDB|SAPERP|Snowflake|BigQuery|Zendesk|Jira)\b/i,
    label: 'Third-Party Enterprise Connector (Premium)',
    suggestion: 'Requires a Power Apps Premium license. Replace with a baseline M365 connector if staying on free tier.'
  },
  {
    id: 'premium-aibuilder',
    regex: /\b(AIBuilder|Predict\(|FormProcessor|ObjectDetector)\b/i,
    label: 'AI Builder (Paid Add-On)',
    suggestion: 'AI Builder requires add-on credits outside baseline M365 licensing.'
  }
];

const SHAREPOINT_DELEGATION_RULES = [
  {
    id: 'sp-search-nondelegable',
    regex: /\bSearch\s*\(\s*([A-Za-z_][A-Za-z0-9_']*)\s*,/g,
    severity: 'warning',
    message: (m) => `Search(${m[1]}, ...) is NOT delegable on SharePoint lists (only searches the first 500–2000 rows).`,
    suggestion: 'Use Filter(YourList, StartsWith(Title, txtSearch.Text)) or pre-filter with With() for delegation.'
  },
  {
    id: 'sp-in-operator',
    regex: /\bFilter\s*\([\s\S]{0,220}?\bin\b/i,
    severity: 'warning',
    message: () => "The 'in' operator inside Filter() is NOT delegable for SharePoint lists.",
    suggestion: 'Prefer StartsWith(Column, txtSearch.Text) or exact equality (=) on indexed Text/Number/Date columns.'
  },
  {
    id: 'sp-string-fn-in-filter',
    regex: /\bFilter\s*\([\s\S]{0,220}?\b(Lower|Upper|Len|Left|Right|Mid|Trim|Substitute)\s*\(/i,
    severity: 'warning',
    message: (m) => `Using ${m[1]}() inside Filter() breaks SharePoint delegation.`,
    suggestion: 'SharePoint text comparisons (= and StartsWith) are already case-insensitive; remove Lower()/Upper() inside Filter().'
  },
  {
    id: 'sp-countrows-filter',
    regex: /\bCountRows\s*\(\s*Filter\s*\(/i,
    severity: 'warning',
    message: () => 'CountRows(Filter(...)) is NOT delegable in SharePoint and caps at your Data Row Limit (500/2000).',
    suggestion: 'Consider filtering into a small scoped With() subset first or tracking counts in a summary SharePoint list.'
  },
  {
    id: 'sp-not-equals-complex',
    regex: /\bFilter\s*\([\s\S]{0,220}?\bNot\s*\(/i,
    severity: 'info',
    message: () => 'Not() inside Filter() is non-delegable on SharePoint.',
    suggestion: 'Rewrite Not(a = b) using explicit positive equality checks or a status column filter where possible.'
  }
];

const CANVAS_BEST_PRACTICES = [
  {
    id: 'bp-onstart-navigate',
    propertyMatch: /^OnStart$/i,
    regex: /\bNavigate\s*\(/i,
    severity: 'warning',
    message: () => 'Navigate() inside App.OnStart is deprecated in modern Power Apps Canvas Studio.',
    suggestion: 'Move initial screen routing to the App.StartScreen property instead.'
  },
  {
    id: 'bp-hardcoded-screen-width',
    propertyMatch: /^Width$/i,
    regex: /^(1366|1280|1920|640)$/,
    severity: 'info',
    message: (m) => `Hardcoded Width (${m[1]}) may prevent responsive Desktop + Mobile scaling.`,
    suggestion: 'Use Parent.Width or App.Width (or AutoLayout FillPortions) for responsive screens.'
  }
];

/**
 * Inspect a PowerPilot plan for Baseline M365 free-tier compliance, SharePoint delegation,
 * and Desktop/Mobile Canvas best practices.
 */
export function lintPowerPilotPlan(plan) {
  const findings = [];
  if (!plan || !Array.isArray(plan.steps)) {
    return {
      score: 100,
      compliantM365FreeTier: true,
      counts: { error: 0, warning: 0, info: 0 },
      findings
    };
  }

  // 1. Check declared dataSources for Premium mentions
  if (Array.isArray(plan.dataSources)) {
    for (const ds of plan.dataSources) {
      const dsText = typeof ds === 'string' ? ds : JSON.stringify(ds);
      for (const pat of PREMIUM_PATTERNS) {
        if (pat.regex.test(dsText)) {
          findings.push({
            severity: 'error',
            category: 'm365-licensing',
            stepId: null,
            control: 'DataSources',
            property: 'Connector',
            message: `${pat.label} referenced in dataSources: "${dsText}"`,
            suggestion: pat.suggestion
          });
        }
      }
    }
  }

  // 1b. Check Power Automate flow steps for Premium triggers/actions
  const FLOW_PREMIUM_PATTERNS = [
    {
      regex: /"type"\s*:\s*"(Http|HttpWebhook)"/i,
      label: 'HTTP Trigger/Action (Power Automate Premium)',
      suggestion: 'Use standard M365 triggers/actions (PowerApps V2, SharePoint, Outlook, Teams, Approvals) instead of raw HTTP.'
    },
    {
      regex: /\b(shared_commondataserviceforapps|shared_sql|shared_wordonlinebusiness|shared_salesforce|shared_servicenow|shared_azureblob|shared_customconnector)\b/i,
      label: 'Premium Power Automate Connector',
      suggestion: 'Replace with a baseline M365 standard connector (SharePoint, Office 365 Outlook, Office 365 Users, Teams, Approvals, OneDrive).'
    }
  ];

  for (const step of plan.steps) {
    if (step.type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW) {
      const flowBlob = step.flowMeta?.definitionJson || JSON.stringify(step);
      for (const fp of FLOW_PREMIUM_PATTERNS) {
        if (fp.regex.test(flowBlob)) {
          findings.push({
            severity: 'error',
            category: 'm365-licensing',
            stepId: step.id,
            control: step.flowName || 'PowerAutomateFlow',
            property: 'FlowDefinition',
            message: `${fp.label} detected in Power Automate flow '${step.flowName || 'Flow'}'.`,
            suggestion: fp.suggestion
          });
        }
      }
    }
  }

  // Gather all formulas from plan steps
  const formulaItems = [];
  for (const step of plan.steps) {
    if (step.type === ACTION_TYPES.SET_PROPERTY || step.type === ACTION_TYPES.SET_FORMULA) {
      formulaItems.push({
        stepId: step.id,
        control: step.control || '(Active Control)',
        property: step.property || '(Active Property)',
        formula: step.formula || ''
      });
    } else if (step.type === ACTION_TYPES.PASTE_YAML && step.yaml) {
      const val = step.yamlValidation || validateAndNormalizePowerAppsYaml(step.yaml, { autoFix: false });
      for (const item of val.extractedFormulas || []) {
        formulaItems.push({
          stepId: step.id,
          control: item.control,
          property: item.property,
          formula: item.formula
        });
      }
    }
  }

  // 2. Lint every formula
  const isResponsive = (plan.formFactor || 'responsive').toLowerCase() === 'responsive';

  for (const item of formulaItems) {
    const formula = (item.formula || '').trim();
    if (!formula) continue;

    // Licensing checks
    for (const pat of PREMIUM_PATTERNS) {
      if (pat.regex.test(formula)) {
        findings.push({
          severity: 'error',
          category: 'm365-licensing',
          stepId: item.stepId,
          control: item.control,
          property: item.property,
          message: `Potential ${pat.label} usage in ${item.control}.${item.property}.`,
          suggestion: pat.suggestion
        });
      }
    }

    // SharePoint delegation checks (skip obvious local collections named col* or var*)
    for (const rule of SHAREPOINT_DELEGATION_RULES) {
      rule.regex.lastIndex = 0;
      const match = rule.regex.exec(formula);
      if (match) {
        // If Search(colItems, ...) targets a local collection prefixed with col, skip delegation warning
        if (rule.id === 'sp-search-nondelegable' && /^col[A-Z_]/i.test(match[1])) {
          continue;
        }
        findings.push({
          severity: rule.severity,
          category: 'sharepoint-delegation',
          stepId: item.stepId,
          control: item.control,
          property: item.property,
          message: rule.message(match),
          suggestion: rule.suggestion
        });
      }
    }

    // Canvas best practices
    for (const bp of CANVAS_BEST_PRACTICES) {
      if (bp.id === 'bp-hardcoded-screen-width' && !isResponsive) continue;
      if (bp.propertyMatch && !bp.propertyMatch.test(item.property)) continue;
      const m = bp.regex.exec(formula);
      if (m) {
        findings.push({
          severity: bp.severity,
          category: 'canvas-best-practice',
          stepId: item.stepId,
          control: item.control,
          property: item.property,
          message: bp.message(m),
          suggestion: bp.suggestion
        });
      }
    }
  }

  const counts = {
    error: findings.filter((f) => f.severity === 'error').length,
    warning: findings.filter((f) => f.severity === 'warning').length,
    info: findings.filter((f) => f.severity === 'info').length
  };

  const compliantM365FreeTier = !findings.some((f) => f.category === 'm365-licensing');
  const score = Math.max(0, 100 - counts.error * 25 - counts.warning * 8 - counts.info * 2);

  return {
    score,
    compliantM365FreeTier,
    counts,
    findings
  };
}
