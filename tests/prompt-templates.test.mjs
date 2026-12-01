import test from 'node:test';
import assert from 'node:assert/strict';
import { buildCopilotSystemPrompt, buildErrorFeedbackPrompt } from '../extension/shared/prompt-templates.js';

test('buildCopilotSystemPrompt includes form factor, selected baseline M365 connectors, and studio context', () => {
  const prompt = buildCopilotSystemPrompt({
    formFactor: 'mobile',
    connectors: ['sharepoint', 'teams'],
    userGoal: 'Build a shift handover app for warehouse technicians.',
    studioContext: {
      activeControl: 'galShifts',
      activeProperty: 'Items',
      currentFormula: 'ShiftsList',
      treeItems: [{ name: 'App', level: 1 }, { name: 'scrShifts', level: 1, selected: true }],
      errors: ['[Formula Line 1:1] Name isn\'t valid. \'ShiftsList\' isn\'t recognized.']
    }
  });

  assert.ok(prompt.includes('MOBILE'));
  assert.ok(prompt.includes('SharePoint'));
  assert.ok(prompt.includes('Microsoft Teams'));
  assert.ok(prompt.includes('NEVER** use Premium connectors'));
  assert.ok(prompt.includes('galShifts.Items'));
  assert.ok(prompt.includes('ShiftsList'));
  assert.ok(prompt.includes('warehouse technicians'));
});

test('buildErrorFeedbackPrompt formats errors and tree items for M365 Copilot follow-up', () => {
  const feedback = buildErrorFeedbackPrompt({
    errors: ['Invalid argument type (Table). Expecting a Record value instead.'],
    activeControl: 'btnSubmit',
    activeProperty: 'OnSelect',
    currentFormula: 'Patch(Tasks, Tasks, { Title: "Test" })',
    treeItems: [{ name: 'scrTasks', level: 1 }, { name: 'btnSubmit', level: 2 }],
    userNote: 'Fix the Patch formula for updating the selected gallery item.'
  });

  assert.ok(feedback.includes('Invalid argument type'));
  assert.ok(feedback.includes('btnSubmit.OnSelect'));
  assert.ok(feedback.includes('Fix the Patch formula'));
  assert.ok(feedback.includes('baseline M365 free-tier'));
});
