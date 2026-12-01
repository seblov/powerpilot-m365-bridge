import test from 'node:test';
import assert from 'node:assert/strict';
import {
  sanitizeInternalName,
  normalizeSharePointListSpec,
  buildSharePointFieldPayload,
  generateSharePointConsoleScript
} from '../extension/shared/sharepoint-builder.js';
import { parseCopilotOutput } from '../extension/shared/parser.js';

test('sanitizeInternalName removes spaces and special chars cleanly', () => {
  assert.equal(sanitizeInternalName('Warehouse Zone #1'), 'WarehouseZone1');
  assert.equal(sanitizeInternalName('Assigned_To'), 'Assigned_To');
});

test('normalizeSharePointListSpec deduplicates columns, skips Title, and normalizes types', () => {
  const spec = normalizeSharePointListSpec({
    listName: 'WMSTickets',
    columns: [
      { name: 'Title', type: 'Text' },
      { name: 'Warehouse Zone', type: 'dropdown', choices: ['Receiving', 'Picking'], required: true },
      { name: 'Due Date', type: 'date' },
      { name: 'Details', type: 'multiline' },
      { name: 'IsUrgent', type: 'yesno', defaultValue: 'true' },
      { name: 'AssignedTo', type: 'person' }
    ],
    seedItems: [{ Title: 'Scanner broken', WarehouseZone: 'Picking' }]
  });

  assert.equal(spec.listName, 'WMSTickets');
  assert.equal(spec.columns.length, 5);
  assert.equal(spec.columns[0].name, 'WarehouseZone');
  assert.equal(spec.columns[0].type, 'Choice');
  assert.equal(spec.columns[1].type, 'Date');
  assert.equal(spec.columns[2].type, 'Note');
  assert.equal(spec.columns[3].type, 'Boolean');
  assert.equal(spec.columns[4].type, 'Person');
  assert.equal(spec.seedItems.length, 1);
});

test('buildSharePointFieldPayload produces valid SharePoint REST SP.Field* objects', () => {
  const choice = buildSharePointFieldPayload({
    name: 'Priority',
    type: 'Choice',
    choices: ['Low', 'High'],
    required: true,
    defaultValue: 'Low'
  });
  assert.equal(choice.__metadata.type, 'SP.FieldChoice');
  assert.equal(choice.FieldTypeKind, 6);
  assert.deepEqual(choice.Choices.results, ['Low', 'High']);
  assert.equal(choice.DefaultValue, 'Low');

  const note = buildSharePointFieldPayload({ name: 'Description', type: 'Note', indexed: true });
  assert.equal(note.__metadata.type, 'SP.FieldMultiLineText');
  assert.equal(note.FieldTypeKind, 3);
  assert.equal(note.Indexed, false);

  const dateOnly = buildSharePointFieldPayload({ name: 'DueDate', type: 'Date' });
  assert.equal(dateOnly.FieldTypeKind, 4);
  assert.equal(dateOnly.DisplayFormat, 0);
});

test('generateSharePointConsoleScript outputs runnable fetch script with REST endpoints', () => {
  const script = generateSharePointConsoleScript({
    listName: 'WMSTickets',
    columns: [{ name: 'Status', type: 'Choice', choices: ['Open', 'Closed'] }],
    seedItems: [{ Title: 'Test Ticket', Status: 'Open' }]
  });

  assert.ok(script.includes('/_api/contextinfo'));
  assert.ok(script.includes('/_api/web/lists'));
  assert.ok(script.includes('AddViewField'));
  assert.ok(script.includes('WMSTickets'));
  assert.ok(script.includes('Test Ticket'));
});

test('parseCopilotOutput parses create_sharepoint_list action with columnPayloads and consoleScript', () => {
  const planJson = JSON.stringify({
    powerpilot: '1.0',
    appName: 'WMS Tickets',
    steps: [
      {
        type: 'create_sharepoint_list',
        listName: 'WMSTickets',
        columns: [
          { name: 'Zone', type: 'Choice', choices: ['Receiving', 'Shipping'] },
          { name: 'Notes', type: 'Note' }
        ]
      }
    ]
  });

  const parsed = parseCopilotOutput(planJson);
  assert.equal(parsed.ok, true);
  assert.equal(parsed.plan.steps[0].type, 'create_sharepoint_list');
  assert.equal(parsed.plan.steps[0].columnPayloads.length, 2);
  assert.ok(parsed.plan.steps[0].consoleScript.includes('WMSTickets'));
});
