import { ACTION_TYPES, PROTOCOL_VERSION } from './constants.js';
import { validateAndNormalizePowerAppsYaml, splitScreenYamlToSteps } from './yaml-validator.js';
import {
  normalizeSharePointListSpec,
  buildSharePointFieldPayload,
  generateSharePointConsoleScript
} from './sharepoint-builder.js';
import { buildPowerAutomatePackage } from './powerautomate-builder.js';

/**
 * Strip smart quotes and trailing commas so slightly imperfect JSON from M365 Copilot still parses cleanly.
 */
function sanitizeJsonString(raw) {
  let text = raw
    .replace(/\r\n?/g, '\n')
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2018\u2019]/g, "'");

  // Remove trailing commas before } or ]
  text = text.replace(/,\s*([}\]])/g, '$1');
  return text.trim();
}

/**
 * Extract all fenced markdown code blocks from a Copilot response.
 */
export function extractCodeBlocks(markdown) {
  if (!markdown || typeof markdown !== 'string') return [];
  const blocks = [];
  const regex = /```([a-zA-Z0-9._-]*)[ \t]*\r?\n([\s\S]*?)```/g;
  let match;
  while ((match = regex.exec(markdown)) !== null) {
    blocks.push({
      lang: (match[1] || '').toLowerCase(),
      content: match[2].trim()
    });
  }
  return blocks;
}

function defaultStepTitle(step) {
  switch (step.type) {
    case ACTION_TYPES.MANUAL_STEP:
      return step.title || 'Manual step required';
    case ACTION_TYPES.CREATE_SHAREPOINT_LIST:
      return `Create SharePoint list '${step.listName || 'NewList'}'`;
    case ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW:
      return `Create Power Automate flow '${step.flowName || 'NewFlow'}'`;
    case ACTION_TYPES.CREATE_SCREEN:
      return `Create screen '${step.name || 'NewScreen'}'`;
    case ACTION_TYPES.PASTE_YAML:
      return `Paste YAML into '${step.target || 'active screen'}'`;
    case ACTION_TYPES.SELECT_CONTROL:
      return `Select control '${step.control}'`;
    case ACTION_TYPES.SELECT_PROPERTY:
      return `Select property '${step.property}'`;
    case ACTION_TYPES.SET_FORMULA:
      return `Set formula (${(step.formula || '').slice(0, 32)}...)`;
    case ACTION_TYPES.SET_PROPERTY:
      return `Set ${step.control}.${step.property}`;
    case ACTION_TYPES.INSERT_CONTROL:
      return `Insert control '${step.controlType || step.control}'`;
    case ACTION_TYPES.RENAME_CONTROL:
      return `Rename '${step.from || step.control}' → '${step.to || step.newName}'`;
    case ACTION_TYPES.DELETE_CONTROL:
      return `Delete '${step.control}'`;
    case ACTION_TYPES.COPY_CONTROL_YAML:
      return `Copy YAML of '${step.control}'`;
    case ACTION_TYPES.WAIT:
      return `Wait ${step.ms || 500}ms`;
    default:
      return step.title || `Action: ${step.type}`;
  }
}

/**
 * Normalize raw action objects from JSON plan and auto-expand any paste_yaml containing root Screens.
 */
function normalizeSteps(rawSteps) {
  const expanded = [];
  const yamlWarnings = [];

  for (const raw of rawSteps) {
    if (!raw || typeof raw !== 'object') continue;
    const type = (raw.type || raw.action || '').toLowerCase().trim();

    if (type === ACTION_TYPES.PASTE_YAML || (raw.yaml && !type)) {
      const yamlValidation = validateAndNormalizePowerAppsYaml(raw.yaml || raw.code || '', { autoFix: true });
      if (yamlValidation.issues.length > 0) {
        yamlWarnings.push(...yamlValidation.issues.map((i) => ({ ...i, sourceTitle: raw.title || raw.target || 'YAML' })));
      }

      if (yamlValidation.hasRootScreen) {
        const splitSteps = splitScreenYamlToSteps(yamlValidation.normalizedYaml);
        if (splitSteps && splitSteps.length > 0) {
          for (const s of splitSteps) {
            if (s.type === ACTION_TYPES.PASTE_YAML) {
              const subVal = validateAndNormalizePowerAppsYaml(s.yaml, { autoFix: true });
              expanded.push({ ...s, yaml: subVal.normalizedYaml, yamlValidation: subVal });
            } else {
              expanded.push(s);
            }
          }
          continue;
        }
      }

      expanded.push({
        type: ACTION_TYPES.PASTE_YAML,
        title: raw.title || defaultStepTitle({ type: ACTION_TYPES.PASTE_YAML, target: raw.target }),
        target: raw.target || raw.screen || raw.parent || '',
        yaml: yamlValidation.normalizedYaml,
        yamlValidation
      });
      continue;
    }

    if (type === ACTION_TYPES.SET_PROPERTY) {
      expanded.push({
        type: ACTION_TYPES.SET_PROPERTY,
        title: raw.title || `Set ${raw.control}.${raw.property}`,
        control: raw.control || raw.target || '',
        property: raw.property || '',
        formula: typeof raw.formula === 'string' ? raw.formula.replace(/^=/, '') : String(raw.value ?? '')
      });
      continue;
    }

    if (type === ACTION_TYPES.SET_FORMULA) {
      expanded.push({
        type: ACTION_TYPES.SET_FORMULA,
        title: raw.title || defaultStepTitle({ type: ACTION_TYPES.SET_FORMULA, formula: raw.formula }),
        formula: typeof raw.formula === 'string' ? raw.formula.replace(/^=/, '') : String(raw.value ?? '')
      });
      continue;
    }

    if (type === ACTION_TYPES.CREATE_SCREEN) {
      expanded.push({
        type: ACTION_TYPES.CREATE_SCREEN,
        title: raw.title || `Create screen '${raw.name || 'NewScreen'}'`,
        name: raw.name || raw.screenName || '',
        layout: raw.layout || 'Blank',
        skipIfExists: raw.skipIfExists !== false
      });
      continue;
    }

    if (type === ACTION_TYPES.MANUAL_STEP) {
      expanded.push({
        type: ACTION_TYPES.MANUAL_STEP,
        title: raw.title || 'Manual step in Power Apps Studio',
        instructions: raw.instructions || raw.description || raw.message || '',
        checklist: Array.isArray(raw.checklist) ? raw.checklist : []
      });
      continue;
    }

    if (type === ACTION_TYPES.CREATE_SHAREPOINT_LIST) {
      const spec = normalizeSharePointListSpec(raw);
      expanded.push({
        type: ACTION_TYPES.CREATE_SHAREPOINT_LIST,
        title: raw.title || `Create SharePoint list '${spec.listName || 'NewList'}'`,
        ...spec,
        columnPayloads: spec.columns.map((c) => ({
          name: c.name,
          payload: buildSharePointFieldPayload(c)
        })),
        consoleScript: generateSharePointConsoleScript(spec)
      });
      continue;
    }

    if (type === ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW) {
      const pkg = buildPowerAutomatePackage(raw);
      expanded.push({
        type: ACTION_TYPES.CREATE_POWERAUTOMATE_FLOW,
        title: raw.title || `Create Power Automate flow '${pkg.flowName}'`,
        flowName: pkg.flowName,
        description: pkg.description,
        trigger: raw.trigger || { type: 'powerapps_v2' },
        actions: Array.isArray(raw.actions) ? raw.actions : [],
        definition: raw.definition || null,
        flowMeta: {
          fileName: pkg.fileName,
          connectors: pkg.connectors,
          definitionJson: JSON.stringify(pkg.definitionFile, null, 2)
        }
      });
      continue;
    }

    if (type === ACTION_TYPES.RENAME_CONTROL) {
      expanded.push({
        type: ACTION_TYPES.RENAME_CONTROL,
        title: raw.title || `Rename '${raw.from || raw.control}' → '${raw.to || raw.newName}'`,
        from: raw.from || raw.control || '',
        to: raw.to || raw.newName || ''
      });
      continue;
    }

    if (type === ACTION_TYPES.INSERT_CONTROL) {
      expanded.push({
        type: ACTION_TYPES.INSERT_CONTROL,
        title: raw.title || `Insert '${raw.controlType || raw.control}'`,
        controlType: raw.controlType || raw.control || '',
        target: raw.target || raw.parent || '',
        renameTo: raw.renameTo || raw.name || ''
      });
      continue;
    }

    if (Object.values(ACTION_TYPES).includes(type)) {
      expanded.push({
        ...raw,
        type,
        title: raw.title || defaultStepTitle({ ...raw, type })
      });
    }
  }

  return {
    steps: expanded.map((step, index) => ({
      id: `step-${index + 1}`,
      status: 'pending',
      ...step
    })),
    yamlWarnings
  };
}

/**
 * Try parsing a string as a PowerPilot JSON Action Plan.
 */
function tryParseJsonPlan(text) {
  const cleaned = sanitizeJsonString(text);
  if (!cleaned.startsWith('{') && !cleaned.startsWith('[')) return null;

  try {
    const parsed = JSON.parse(cleaned);
    if (Array.isArray(parsed)) {
      if (parsed.length > 0 && typeof parsed[0] === 'object' && (parsed[0].type || parsed[0].action)) {
        return {
          powerpilot: PROTOCOL_VERSION,
          appName: 'Untitled Power App',
          formFactor: 'responsive',
          dataSources: [],
          steps: parsed
        };
      }
      return null;
    }

    const rawSteps = parsed.steps || parsed.actions || parsed.plan;
    if (Array.isArray(rawSteps)) {
      return {
        powerpilot: parsed.powerpilot || PROTOCOL_VERSION,
        appName: parsed.appName || parsed.name || parsed.title || 'Power App Plan',
        summary: parsed.summary || parsed.description || '',
        formFactor: parsed.formFactor || 'responsive',
        dataSources: Array.isArray(parsed.dataSources) ? parsed.dataSources : [],
        steps: rawSteps
      };
    }
  } catch {
    return null;
  }
  return null;
}

/**
 * Parse arbitrary M365 Copilot output (markdown with JSON plan, YAML snippets, or standalone Power Fx)
 * into a structured PowerPilot Execution Plan.
 */
export function parseCopilotOutput(rawInput) {
  if (!rawInput || typeof rawInput !== 'string' || !rawInput.trim()) {
    return {
      ok: false,
      error: 'Input is empty. Paste an M365 Copilot response, PowerPilot JSON plan, or Power Apps YAML.',
      plan: null
    };
  }

  const trimmed = rawInput.trim();

  // 1. Try direct JSON parse first (user pasted raw JSON)
  const directJson = tryParseJsonPlan(trimmed);
  if (directJson) {
    const { steps, yamlWarnings } = normalizeSteps(directJson.steps);
    return {
      ok: steps.length > 0,
      sourceFormat: 'powerpilot-json',
      error: steps.length === 0 ? 'JSON plan parsed, but contained no recognized actions.' : null,
      yamlWarnings,
      plan: { ...directJson, steps }
    };
  }

  // 2. Scan markdown code blocks
  const blocks = extractCodeBlocks(trimmed);

  // 2a. Prefer explicit powerpilot / json action plan block
  for (const block of blocks) {
    if (['powerpilot', 'json', 'jsonc', ''].includes(block.lang)) {
      const candidate = tryParseJsonPlan(block.content);
      if (candidate) {
        const { steps, yamlWarnings } = normalizeSteps(candidate.steps);
        if (steps.length > 0) {
          return {
            ok: true,
            sourceFormat: 'powerpilot-json-block',
            error: null,
            yamlWarnings,
            plan: { ...candidate, steps }
          };
        }
      }
    }
  }

  // 2b. Collect Power Apps YAML blocks (and optional Power Fx blocks)
  const assembledSteps = [];
  for (const block of blocks) {
    if (['yaml', 'yml', 'pa.yaml', 'powerapps', ''].includes(block.lang)) {
      if (/(^|\n)\s*(Control\s*:|Screens\s*:)/m.test(block.content)) {
        assembledSteps.push({
          type: ACTION_TYPES.PASTE_YAML,
          target: '',
          yaml: block.content
        });
      }
    } else if (['powerfx', 'fx', 'powerapps-fx'].includes(block.lang)) {
      assembledSteps.push({
        type: ACTION_TYPES.SET_FORMULA,
        title: 'Apply Power Fx formula',
        formula: block.content
      });
    }
  }

  if (assembledSteps.length > 0) {
    const { steps, yamlWarnings } = normalizeSteps(assembledSteps);
    return {
      ok: steps.length > 0,
      sourceFormat: 'yaml-blocks',
      error: null,
      yamlWarnings,
      plan: {
        powerpilot: PROTOCOL_VERSION,
        appName: 'Power Apps YAML Snippet',
        summary: `Extracted ${blocks.length} code block(s) from M365 Copilot output.`,
        formFactor: 'responsive',
        dataSources: [],
        steps
      }
    };
  }

  // 3. Check if raw text itself is Power Apps YAML (no fences)
  if (/(^|\n)\s*(Control\s*:|Screens\s*:)/m.test(trimmed)) {
    const { steps, yamlWarnings } = normalizeSteps([
      {
        type: ACTION_TYPES.PASTE_YAML,
        target: '',
        yaml: trimmed
      }
    ]);
    return {
      ok: steps.length > 0,
      sourceFormat: 'raw-yaml',
      error: null,
      yamlWarnings,
      plan: {
        powerpilot: PROTOCOL_VERSION,
        appName: 'Power Apps YAML Snippet',
        summary: 'Direct Power Apps YAML payload.',
        formFactor: 'responsive',
        dataSources: [],
        steps
      }
    };
  }

  // 4. Fallback: detect if it's a single Power Fx expression
  if (/^=?[A-Za-z_][A-Za-z0-9_.]*\s*\(/.test(trimmed) || /^=/.test(trimmed)) {
    const { steps, yamlWarnings } = normalizeSteps([
      {
        type: ACTION_TYPES.SET_FORMULA,
        title: 'Set formula on active property',
        formula: trimmed
      }
    ]);
    return {
      ok: true,
      sourceFormat: 'raw-powerfx',
      error: null,
      yamlWarnings,
      plan: {
        powerpilot: PROTOCOL_VERSION,
        appName: 'Quick Power Fx Formula',
        summary: 'Single formula targeting the currently selected control property.',
        formFactor: 'responsive',
        dataSources: [],
        steps
      }
    };
  }

  return {
    ok: false,
    error: 'Could not detect a PowerPilot JSON plan, Power Apps YAML (with "Control:"), or Power Fx formula.',
    plan: null
  };
}
