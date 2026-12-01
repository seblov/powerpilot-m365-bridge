import test from 'node:test';
import assert from 'node:assert/strict';
import {
  cleanRawYaml,
  validateAndNormalizePowerAppsYaml,
  splitScreenYamlToSteps
} from '../extension/shared/yaml-validator.js';

test('cleanRawYaml strips fences, tabs, and smart quotes', () => {
  const dirty = '```yaml\n-\tlblHello:\n\t\tControl: Label@2.5.1\n\t\tProperties:\n\t\t\tText: =“Hello”\n```';
  const cleaned = cleanRawYaml(dirty);
  assert.ok(!cleaned.includes('```'));
  assert.ok(!cleaned.includes('\t'));
  assert.ok(cleaned.includes('="Hello"'));
});

test('validateAndNormalizePowerAppsYaml adds missing leading = and fixes colon records to multiline block', () => {
  const raw = `- btnSave:
    Control: Classic/Button@2.2.0
    Properties:
      Text: "Save"
      Height: 44
      OnSelect: =UpdateContext({ locSaved: true })`;

  const res = validateAndNormalizePowerAppsYaml(raw, { autoFix: true });
  assert.equal(res.valid, true);
  assert.ok(res.normalizedYaml.includes('Text: ="Save"'));
  assert.ok(res.normalizedYaml.includes('Height: =44'));
  // Single-line formula containing { locSaved: true } must convert to '|' multiline scalar to avoid PA1001
  assert.ok(res.normalizedYaml.includes('OnSelect: |\n        =UpdateContext({ locSaved: true })'));
  assert.equal(res.extractedControls.length, 1);
  assert.equal(res.extractedFormulas.length, 3);
});

test('validateAndNormalizePowerAppsYaml fixes missing root hyphen before control', () => {
  const raw = `lblBanner:
    Control: Label@2.5.1
    Properties:
      Text: ="Welcome"`;

  const res = validateAndNormalizePowerAppsYaml(raw, { autoFix: true });
  assert.equal(res.valid, true);
  assert.ok(res.normalizedYaml.startsWith('- lblBanner:'));
});

test('splitScreenYamlToSteps splits Screens wrapper into create_screen, set_property, and paste_yaml', () => {
  const raw = `Screens:
  scrDashboard:
    Properties:
      Fill: =RGBA(245, 247, 250, 1)
      OnVisible: |
        =ClearCollect(colStatus, ["Open", "Closed"])
    Children:
      - lblHeader:
          Control: Label@2.5.1
          Properties:
            Text: ="Dashboard"`;

  const val = validateAndNormalizePowerAppsYaml(raw, { autoFix: true });
  assert.equal(val.hasRootScreen, true);

  const steps = splitScreenYamlToSteps(val.normalizedYaml);
  assert.ok(Array.isArray(steps));
  assert.equal(steps[0].type, 'create_screen');
  assert.equal(steps[0].name, 'scrDashboard');

  assert.equal(steps[1].type, 'set_property');
  assert.equal(steps[1].control, 'scrDashboard');
  assert.equal(steps[1].property, 'Fill');
  assert.equal(steps[1].formula, 'RGBA(245, 247, 250, 1)');

  assert.equal(steps[2].type, 'set_property');
  assert.equal(steps[2].property, 'OnVisible');
  assert.ok(steps[2].formula.includes('ClearCollect(colStatus'));

  assert.equal(steps[3].type, 'paste_yaml');
  assert.equal(steps[3].target, 'scrDashboard');
  assert.ok(steps[3].yaml.startsWith('- lblHeader:'));
});
