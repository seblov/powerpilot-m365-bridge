import test from 'node:test';
import assert from 'node:assert/strict';
import { parseCopilotOutput } from '../extension/shared/parser.js';

test('parseCopilotOutput extracts fenced powerpilot JSON from conversational M365 Copilot markdown', () => {
  const copilotReply = `Sure! Here is your responsive SharePoint app plan:

\`\`\`powerpilot
{
  "powerpilot": "1.0",
  "appName": "Leave Requests",
  "formFactor": "responsive",
  "dataSources": ["SharePoint: LeaveRequests"],
  "steps": [
    {
      "type": "set_property",
      "control": "App",
      "property": "Formulas",
      "formula": "=nfPrimary = ColorValue(\\"#0F6CBD\\");",
    },
    {
      "type": "create_screen",
      "name": "scrLeave",
    }
  ]
}
\`\`\`

Let me know if you want to add an approval flow!`;

  const res = parseCopilotOutput(copilotReply);
  assert.equal(res.ok, true);
  assert.equal(res.sourceFormat, 'powerpilot-json-block');
  assert.equal(res.plan.appName, 'Leave Requests');
  assert.equal(res.plan.steps.length, 2);
  // Leading '=' stripped for Monaco formula bar set_property
  assert.equal(res.plan.steps[0].formula, 'nfPrimary = ColorValue("#0F6CBD");');
});

test('parseCopilotOutput auto-splits paste_yaml containing a Screen node', () => {
  const yamlBlock = `\`\`\`yaml
- scrHome:
    Control: Screen
    Properties:
      Fill: =Color.White
    Children:
      - btnGo:
          Control: Classic/Button@2.2.0
          Properties:
            Text: ="Go"
\`\`\``;

  const res = parseCopilotOutput(yamlBlock);
  assert.equal(res.ok, true);
  assert.equal(res.plan.steps[0].type, 'create_screen');
  assert.equal(res.plan.steps[0].name, 'scrHome');
  assert.equal(res.plan.steps[1].type, 'set_property');
  assert.equal(res.plan.steps[1].property, 'Fill');
  assert.equal(res.plan.steps[2].type, 'paste_yaml');
  assert.equal(res.plan.steps[2].target, 'scrHome');
  assert.ok(res.plan.steps[2].yaml.startsWith('- btnGo:'));
});

test('parseCopilotOutput parses bare Power Fx expression into set_formula step', () => {
  const res = parseCopilotOutput('Filter(EquipmentRequests, StartsWith(Title, txtSearch.Text))');
  assert.equal(res.ok, true);
  assert.equal(res.sourceFormat, 'raw-powerfx');
  assert.equal(res.plan.steps.length, 1);
  assert.equal(res.plan.steps[0].type, 'set_formula');
});

test('parseCopilotOutput rejects empty or unrelated prose cleanly', () => {
  assert.equal(parseCopilotOutput('').ok, false);
  assert.equal(parseCopilotOutput('Hello, how can I help you today?').ok, false);
});
