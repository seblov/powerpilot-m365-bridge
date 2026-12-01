import { ACTION_TYPES, POWERAPPS_CONTROL_CATALOG } from './constants.js';

/**
 * Clean common formatting artifacts from M365 Copilot markdown outputs.
 */
export function cleanRawYaml(raw) {
  if (!raw || typeof raw !== 'string') return '';
  let text = raw.replace(/\r\n?/g, '\n');

  // Strip surrounding markdown code fences if present
  const fenceMatch = text.match(/^\s*```(?:ya?ml|powerapps|pa\.yaml)?\s*\n([\s\S]*?)\n\s*```\s*$/i);
  if (fenceMatch) {
    text = fenceMatch[1];
  }

  // Replace curly/smart quotes outside code intent (Copilot occasionally emits typographic quotes)
  text = text
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/\u00A0/g, ' ');

  // Convert tabs to 2 spaces
  text = text.replace(/\t/g, '  ');

  // Remove leading/trailing blank lines
  return text.replace(/^\n+|\n+$/g, '');
}

const STRUCTURAL_KEYS = new Set([
  'Screens',
  'App',
  'ComponentDefinitions',
  'Control',
  'Variant',
  'Properties',
  'Children',
  'Layout',
  'ComponentName',
  'CustomProperties'
]);

/**
 * Determine whether a Power Apps YAML property value needs a leading '='.
 * In Power Apps Studio Paste Code YAML, every property under Properties: is a Power Fx expression starting with '='.
 */
function needsLeadingEquals(val) {
  const trimmed = val.trim();
  if (!trimmed) return false;
  if (trimmed.startsWith('=')) return false;
  if (trimmed === '|' || trimmed === '|-' || trimmed === '|+' || trimmed === '>' || trimmed === '>-') return false;
  return true;
}

/**
 * Check if a single-line Power Fx formula contains characters that break Power Apps YAML parser
 * (such as unquoted ':' or ' #' comments inside single-line scalar values).
 */
function hasYamlUnsafeSingleLineChars(formulaValue) {
  const withoutLeadingEq = formulaValue.trim().replace(/^=/, '');
  // Inside Power Fx records like { Status: "Open" } or color hex / comments, ':' or '#' breaks single-line YAML scalars.
  if (/:(\s|$)/.test(withoutLeadingEq)) return true;
  if (/\s#/.test(withoutLeadingEq) || /^#/.test(withoutLeadingEq)) return true;
  return false;
}

/**
 * Validate and normalize Power Apps Studio YAML for "Paste code".
 * Returns:
 * {
 *   valid: boolean,
 *   normalizedYaml: string,
 *   issues: Array<{ severity: 'error'|'warning'|'fixed', line: number, message: string }>,
 *   extractedControls: Array<{ name: string, controlType: string, isScreen: boolean }>,
 *   extractedFormulas: Array<{ control: string, property: string, formula: string, line: number }>,
 *   hasRootScreen: boolean
 * }
 */
export function validateAndNormalizePowerAppsYaml(rawYaml, { autoFix = true } = {}) {
  const cleaned = cleanRawYaml(rawYaml);
  const issues = [];
  const extractedControls = [];
  const extractedFormulas = [];

  if (!cleaned) {
    return {
      valid: false,
      normalizedYaml: '',
      issues: [{ severity: 'error', line: 1, message: 'YAML payload is empty.' }],
      extractedControls,
      extractedFormulas,
      hasRootScreen: false
    };
  }

  const lines = cleaned.split('\n');
  const outLines = [];

  // Track nesting context using indentation stack
  // Each frame: { indent: number, kind: 'control'|'properties'|'children'|'screens'|'multiline_prop', name?: string, propName?: string }
  const stack = [];
  let hasRootScreen = false;
  let currentControlName = 'UnknownControl';

  // Helper to pop frames whose indent >= current indent
  const popToIndent = (indent) => {
    while (stack.length > 0 && stack[stack.length - 1].indent >= indent) {
      stack.pop();
    }
  };

  const getNearestKind = (kind) => {
    for (let i = stack.length - 1; i >= 0; i--) {
      if (stack[i].kind === kind) return stack[i];
    }
    return null;
  };

  for (let idx = 0; idx < lines.length; idx++) {
    const lineNum = idx + 1;
    const rawLine = lines[idx];
    const trimmed = rawLine.trim();

    if (!trimmed || trimmed.startsWith('#')) {
      outLines.push(rawLine);
      continue;
    }

    const indent = rawLine.length - rawLine.trimStart().length;
    const top = stack[stack.length - 1];

    // Inside a multiline block scalar (e.g., OnSelect: |)
    if (top && top.kind === 'multiline_prop') {
      if (indent > top.indent) {
        let fixedLine = rawLine;
        if (!top.sawFirstContentLine) {
          top.sawFirstContentLine = true;
          if (!trimmed.startsWith('=')) {
            if (autoFix) {
              fixedLine = `${' '.repeat(indent)}=${trimmed}`;
              issues.push({
                severity: 'fixed',
                line: lineNum,
                message: `Added missing leading '=' to multiline Power Fx formula for '${top.propName}'.`
              });
            } else {
              issues.push({
                severity: 'error',
                line: lineNum,
                message: `Multiline formula for '${top.propName}' must begin with '='.`
              });
            }
          }
        }
        top.buffer.push(fixedLine.trim());
        outLines.push(fixedLine);
        continue;
      } else {
        // Multiline block ended — record formula
        extractedFormulas.push({
          control: top.controlName,
          property: top.propName,
          formula: top.buffer.join('\n').replace(/^=/, ''),
          line: top.startLine
        });
        stack.pop();
      }
    }

    popToIndent(indent);

    // Top-level "Screens:" header
    if (/^Screens\s*:\s*$/.test(trimmed)) {
      hasRootScreen = true;
      stack.push({ indent, kind: 'screens' });
      issues.push({
        severity: 'warning',
        line: lineNum,
        message: 'Root "Screens:" wrapper detected. Power Apps Paste Code targets controls inside a screen; PowerPilot will split this into create_screen + paste_yaml steps.'
      });
      outLines.push(rawLine);
      continue;
    }

    // List item declaration: "- ControlName:"
    const listControlMatch = trimmed.match(/^-\s+([A-Za-z_][A-Za-z0-9_ ]*)\s*:\s*$/);
    if (listControlMatch) {
      const ctrlName = listControlMatch[1].trim();
      currentControlName = ctrlName;
      stack.push({ indent, kind: 'control', name: ctrlName });
      outLines.push(rawLine);
      continue;
    }

    // Mapping screen name directly under Screens: (e.g. "  scrHome:")
    const parentFrame = stack[stack.length - 1];
    const bareMappingMatch = trimmed.match(/^([A-Za-z_][A-Za-z0-9_ ]*)\s*:\s*$/);
    if (bareMappingMatch && parentFrame && parentFrame.kind === 'screens') {
      const scrName = bareMappingMatch[1].trim();
      currentControlName = scrName;
      hasRootScreen = true;
      stack.push({ indent, kind: 'control', name: scrName, isScreen: true });
      extractedControls.push({ name: scrName, controlType: 'Screen', isScreen: true });
      outLines.push(rawLine);
      continue;
    }

    // Control: <Type>
    const controlTypeMatch = trimmed.match(/^Control\s*:\s*(.+)$/);
    if (controlTypeMatch) {
      const controlType = controlTypeMatch[1].trim();
      const isScreen = /^Screen(@[\d.]+)?$/i.test(controlType);
      if (isScreen) {
        hasRootScreen = true;
        issues.push({
          severity: 'warning',
          line: lineNum,
          message: `Control '${currentControlName}' is a Screen. PowerPilot will create/select the screen first and paste its child controls.`
        });
      }
      extractedControls.push({ name: currentControlName, controlType, isScreen });

      const baseType = controlType.split('@')[0];
      if (!POWERAPPS_CONTROL_CATALOG[controlType] && !POWERAPPS_CONTROL_CATALOG[baseType]) {
        issues.push({
          severity: 'warning',
          line: lineNum,
          message: `Unrecognized control type '${controlType}'. Verify it exists in Power Apps Canvas Studio.`
        });
      }

      outLines.push(rawLine);
      continue;
    }

    // Properties:
    if (/^Properties\s*:\s*$/.test(trimmed)) {
      const ctrlFrame = getNearestKind('control');
      stack.push({ indent, kind: 'properties', controlName: ctrlFrame?.name || currentControlName });
      outLines.push(rawLine);
      continue;
    }

    // Children:
    if (/^Children\s*:\s*$/.test(trimmed)) {
      stack.push({ indent, kind: 'children' });
      outLines.push(rawLine);
      continue;
    }

    // Property assignment inside Properties:
    const propsFrame = stack[stack.length - 1];
    if (propsFrame && propsFrame.kind === 'properties') {
      const propMatch = trimmed.match(/^([A-Za-z_][A-Za-z0-9_]*)\s*:(.*)$/);
      if (propMatch) {
        const propName = propMatch[1];
        const rawVal = propMatch[2].trim();

        // Multiline scalar
        if (rawVal === '|' || rawVal === '|-' || rawVal === '|+' || rawVal === '>' || rawVal === '>-') {
          stack.push({
            indent,
            kind: 'multiline_prop',
            controlName: propsFrame.controlName,
            propName,
            startLine: lineNum,
            sawFirstContentLine: false,
            buffer: []
          });
          outLines.push(rawLine);
          continue;
        }

        let finalVal = rawVal;
        if (needsLeadingEquals(finalVal)) {
          if (autoFix) {
            finalVal = `=${finalVal}`;
            issues.push({
              severity: 'fixed',
              line: lineNum,
              message: `Added missing leading '=' to property '${propsFrame.controlName}.${propName}'.`
            });
          } else {
            issues.push({
              severity: 'error',
              line: lineNum,
              message: `Property '${propsFrame.controlName}.${propName}' must begin with '=' in Power Apps YAML.`
            });
          }
        }

        // Convert single-line formulas containing ':' or '#' to YAML block scalar '|' so Power Apps parser won't throw PA1001
        if (autoFix && hasYamlUnsafeSingleLineChars(finalVal)) {
          const pad = ' '.repeat(indent);
          outLines.push(`${pad}${propName}: |`);
          outLines.push(`${pad}  ${finalVal}`);
          issues.push({
            severity: 'fixed',
            line: lineNum,
            message: `Converted '${propsFrame.controlName}.${propName}' to multiline YAML block ('|') because the Power Fx formula contains ':' or '#'.`
          });
        } else {
          outLines.push(`${' '.repeat(indent)}${propName}: ${finalVal}`);
        }

        extractedFormulas.push({
          control: propsFrame.controlName,
          property: propName,
          formula: finalVal.replace(/^=/, ''),
          line: lineNum
        });
        continue;
      }
    }

    // Detect common mistake: missing leading '-' before top-level control name
    if (
      indent === 0 &&
      bareMappingMatch &&
      !STRUCTURAL_KEYS.has(bareMappingMatch[1].trim()) &&
      idx + 1 < lines.length &&
      /^\s+Control\s*:/.test(lines[idx + 1])
    ) {
      const ctrlName = bareMappingMatch[1].trim();
      currentControlName = ctrlName;
      if (autoFix) {
        outLines.push(`- ${ctrlName}:`);
        stack.push({ indent: 0, kind: 'control', name: ctrlName });
        issues.push({
          severity: 'fixed',
          line: lineNum,
          message: `Added missing list hyphen '- ' before root control '${ctrlName}'.`
        });
      } else {
        outLines.push(rawLine);
        issues.push({
          severity: 'error',
          line: lineNum,
          message: `Root control '${ctrlName}' must start with '- ' in Power Apps YAML.`
        });
      }
      continue;
    }

    outLines.push(rawLine);
  }

  // Flush any trailing open multiline_prop at EOF
  while (stack.length > 0) {
    const popped = stack.pop();
    if (popped.kind === 'multiline_prop') {
      extractedFormulas.push({
        control: popped.controlName,
        property: popped.propName,
        formula: popped.buffer.join('\n').replace(/^=/, ''),
        line: popped.startLine
      });
    }
  }

  if (extractedControls.length === 0) {
    issues.push({
      severity: 'error',
      line: 1,
      message: 'No Power Apps controls ("Control: ...") were found in the YAML snippet.'
    });
  }

  const hasErrors = issues.some((i) => i.severity === 'error');
  return {
    valid: !hasErrors,
    normalizedYaml: outLines.join('\n'),
    issues,
    extractedControls,
    extractedFormulas,
    hasRootScreen
  };
}

/**
 * Dedent a block of YAML lines by removing common leading indentation.
 */
function dedentLines(blockLines) {
  const nonEmpty = blockLines.filter((l) => l.trim().length > 0);
  if (nonEmpty.length === 0) return '';
  const minIndent = Math.min(...nonEmpty.map((l) => l.length - l.trimStart().length));
  return blockLines
    .map((l) => (l.length >= minIndent ? l.slice(minIndent) : l.trimStart()))
    .join('\n')
    .replace(/^\n+|\n+$/g, '');
}

/**
 * If a YAML block defines one or more Screen objects (either under `Screens:` or `- scrName:\n  Control: Screen`),
 * split it cleanly into Power Apps Studio executable steps:
 *   1) create_screen (with name)
 *   2) set_property for any Screen-level Properties (Fill, OnVisible, etc.)
 *   3) paste_yaml targeting that screen with only its dedented Children controls!
 *
 * Returns null if the YAML does NOT contain root screens (so caller can use it directly as a single paste_yaml step).
 */
export function splitScreenYamlToSteps(normalizedYaml) {
  const lines = normalizedYaml.split('\n');
  const screens = [];

  let i = 0;
  // Detect optional top-level "Screens:" header
  while (i < lines.length && (!lines[i].trim() || lines[i].trim().startsWith('#'))) i++;
  let insideScreensMap = false;
  if (i < lines.length && /^Screens\s*:\s*$/.test(lines[i].trim())) {
    insideScreensMap = true;
    i++;
  }

  const parseScreenBlock = (startIdx, screenName, baseIndent) => {
    let cursor = startIdx;
    const screenProps = [];
    let childrenLines = [];

    while (cursor < lines.length) {
      const line = lines[cursor];
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith('#')) {
        cursor++;
        continue;
      }
      const indent = line.length - line.trimStart().length;
      if (indent <= baseIndent) break;

      // Skip "Control: Screen"
      if (/^Control\s*:\s*Screen(@[\d.]+)?$/i.test(trimmed)) {
        cursor++;
        continue;
      }

      if (/^Properties\s*:\s*$/.test(trimmed)) {
        const propsIndent = indent;
        cursor++;
        while (cursor < lines.length) {
          const pLine = lines[cursor];
          const pTrim = pLine.trim();
          if (!pTrim || pTrim.startsWith('#')) {
            cursor++;
            continue;
          }
          const pIndent = pLine.length - pLine.trimStart().length;
          if (pIndent <= propsIndent) break;

          const pm = pTrim.match(/^([A-Za-z_][A-Za-z0-9_]*)\s*:(.*)$/);
          if (pm) {
            const propName = pm[1];
            const valPart = pm[2].trim();
            if (valPart === '|' || valPart === '|-' || valPart === '|+' || valPart === '>' || valPart === '>-') {
              const blockStartIndent = pIndent;
              const multi = [];
              cursor++;
              while (cursor < lines.length) {
                const mLine = lines[cursor];
                const mTrim = mLine.trim();
                const mIndent = mLine.length - mLine.trimStart().length;
                if (mTrim && mIndent <= blockStartIndent) break;
                multi.push(mLine);
                cursor++;
              }
              const formula = dedentLines(multi).replace(/^=/, '');
              screenProps.push({ property: propName, formula });
            } else {
              screenProps.push({ property: propName, formula: valPart.replace(/^=/, '') });
              cursor++;
            }
          } else {
            cursor++;
          }
        }
        continue;
      }

      if (/^Children\s*:\s*$/.test(trimmed)) {
        const childrenIndent = indent;
        cursor++;
        while (cursor < lines.length) {
          const cLine = lines[cursor];
          const cTrim = cLine.trim();
          const cIndent = cLine.length - cLine.trimStart().length;
          if (cTrim && cIndent <= childrenIndent) break;
          childrenLines.push(cLine);
          cursor++;
        }
        continue;
      }

      cursor++;
    }

    return {
      nextIndex: cursor,
      screen: {
        name: screenName,
        properties: screenProps,
        childrenYaml: dedentLines(childrenLines)
      }
    };
  };

  while (i < lines.length) {
    const line = lines[i];
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) {
      i++;
      continue;
    }
    const indent = line.length - line.trimStart().length;

    // Case 1: "- ScreenName:" followed by "Control: Screen" (or inside Screens:)
    const listMatch = trimmed.match(/^-\s+([A-Za-z_][A-Za-z0-9_ ]*)\s*:\s*$/);
    if (listMatch) {
      const lookahead = lines.slice(i + 1, i + 5).join('\n');
      if (insideScreensMap || /^\s*Control\s*:\s*Screen(@[\d.]+)?$/im.test(lookahead)) {
        const res = parseScreenBlock(i + 1, listMatch[1].trim(), indent);
        screens.push(res.screen);
        i = res.nextIndex;
        continue;
      }
    }

    // Case 2: Mapping entry directly under "Screens:": "  ScreenName:"
    const mapMatch = trimmed.match(/^([A-Za-z_][A-Za-z0-9_ ]*)\s*:\s*$/);
    if (insideScreensMap && mapMatch && indent > 0) {
      const res = parseScreenBlock(i + 1, mapMatch[1].trim(), indent);
      screens.push(res.screen);
      i = res.nextIndex;
      continue;
    }

    // Not a screen-based YAML
    break;
  }

  if (screens.length === 0) return null;

  const steps = [];
  for (const scr of screens) {
    steps.push({
      type: ACTION_TYPES.CREATE_SCREEN,
      title: `Create screen '${scr.name}'`,
      name: scr.name,
      layout: 'Blank',
      skipIfExists: true
    });

    for (const prop of scr.properties) {
      steps.push({
        type: ACTION_TYPES.SET_PROPERTY,
        title: `Set ${scr.name}.${prop.property}`,
        control: scr.name,
        property: prop.property,
        formula: prop.formula
      });
    }

    if (scr.childrenYaml) {
      steps.push({
        type: ACTION_TYPES.PASTE_YAML,
        title: `Paste controls into '${scr.name}'`,
        target: scr.name,
        yaml: scr.childrenYaml
      });
    }
  }

  return steps;
}
