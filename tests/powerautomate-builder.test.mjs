import test from 'node:test';
import assert from 'node:assert/strict';
import { createZipBytes } from '../extension/shared/mini-zip.js';
import { buildPowerAutomatePackage } from '../extension/shared/powerautomate-builder.js';
import { parseCopilotOutput } from '../extension/shared/parser.js';
import { lintPowerPilotPlan } from '../extension/shared/m365-linter.js';

test('createZipBytes produces valid PKZIP local headers and EOCD signature', () => {
  const zip = createZipBytes([
    { path: 'manifest.json', content: '{"schema":"1.0"}' },
    { path: 'Microsoft.Flow/flows/manifest.json', content: '{"packageSchemaVersion":"1.0"}' }
  ]);
  // Local file header signature PK\x03\x04
  assert.equal(zip[0], 0x50);
  assert.equal(zip[1], 0x4b);
  assert.equal(zip[2], 0x03);
  assert.equal(zip[3], 0x04);

  // End of Central Directory signature PK\x05\x06 at tail
  const eocdOffset = zip.length - 22;
  assert.equal(zip[eocdOffset], 0x50);
  assert.equal(zip[eocdOffset + 1], 0x4b);
  assert.equal(zip[eocdOffset + 2], 0x05);
  assert.equal(zip[eocdOffset + 3], 0x06);
});

test('buildPowerAutomatePackage builds valid 5-file Legacy Export package for SharePoint + Outlook flow', () => {
  const pkg = buildPowerAutomatePackage(
    {
      flowName: 'WMS_NotifyUrgentTicket',
      trigger: {
        type: 'sharepoint_item_created',
        siteUrl: '{{SITE_URL}}',
        listName: 'WMSTickets'
      },
      actions: [
        {
          type: 'condition',
          name: 'Check_Critical',
          left: "@triggerOutputs()?['body/Priority/Value']",
          operator: 'equals',
          right: 'Critical',
          ifTrue: [
            {
              type: 'outlook_send_email',
              name: 'Send_Alert',
              to: 'lead@contoso.com',
              subject: 'Critical WMS Ticket',
              body: 'Check queue immediately.'
            }
          ]
        }
      ]
    },
    { siteUrlOverride: 'https://contoso.sharepoint.com/sites/WMS' }
  );

  assert.equal(pkg.fileName, 'WMS_NotifyUrgentTicket.zip');
  assert.equal(pkg.files.length, 5);
  assert.deepEqual(pkg.connectors.sort(), ['shared_office365', 'shared_sharepointonline']);

  const paths = pkg.files.map((f) => f.path);
  assert.ok(paths.includes('manifest.json'));
  assert.ok(paths.includes('Microsoft.Flow/flows/manifest.json'));
  assert.ok(paths.some((p) => p.endsWith('/definition.json')));
  assert.ok(paths.some((p) => p.endsWith('/apisMap.json')));
  assert.ok(paths.some((p) => p.endsWith('/connectionsMap.json')));

  const defStr = pkg.files.find((f) => f.path.endsWith('/definition.json')).content;
  assert.ok(defStr.includes('https://contoso.sharepoint.com/sites/WMS'));
  assert.ok(defStr.includes('WMSTickets'));
  assert.ok(defStr.includes('SendEmailV2'));
  assert.ok(pkg.zipBytes.length > 500);
  assert.ok(pkg.zipBase64.length > 500);
});

test('buildPowerAutomatePackage supports PowerApps V2 trigger + Respond to PowerApps action', () => {
  const pkg = buildPowerAutomatePackage({
    flowName: 'WMS_EscalateTicket',
    trigger: {
      type: 'powerapps_v2',
      inputs: [
        { name: 'TicketID', type: 'number' },
        { name: 'Reason', type: 'text' }
      ]
    },
    actions: [
      {
        type: 'teams_post_message',
        name: 'Alert_Warehouse_Channel',
        message: 'Ticket escalated!'
      },
      {
        type: 'respond_to_powerapps',
        name: 'Return_Status',
        outputs: { ok: true, message: 'Escalated' }
      }
    ]
  });

  const def = pkg.definitionFile.properties.definition;
  assert.equal(def.triggers.manual.kind, 'PowerAppV2');
  assert.ok(def.actions.Return_Status.kind === 'PowerApp');
  assert.deepEqual(pkg.connectors, ['shared_teams']);
});

test('parser + m365-linter validates standard flows and catches Premium HTTP flows', () => {
  const cleanPlan = parseCopilotOutput(
    JSON.stringify({
      powerpilot: '1.0',
      appName: 'WMS Flow',
      steps: [
        {
          type: 'create_powerautomate_flow',
          flowName: 'WMS_EmailAlert',
          trigger: { type: 'sharepoint_item_created', listName: 'WMSTickets' },
          actions: [{ type: 'outlook_send_email', to: 'a@b.com', subject: 'Hi', body: 'Test' }]
        }
      ]
    })
  );
  assert.equal(cleanPlan.ok, true);
  assert.equal(cleanPlan.plan.steps[0].type, 'create_powerautomate_flow');
  const cleanLint = lintPowerPilotPlan(cleanPlan.plan);
  assert.equal(cleanLint.compliantM365FreeTier, true);

  const premiumPlan = parseCopilotOutput(
    JSON.stringify({
      powerpilot: '1.0',
      appName: 'Premium Flow',
      steps: [
        {
          type: 'create_powerautomate_flow',
          flowName: 'Bad_Http_Flow',
          definition: {
            triggers: { manual: { type: 'Request', kind: 'PowerAppV2' } },
            actions: { Call_External_API: { type: 'Http', inputs: { method: 'GET', uri: 'https://example.com' } } }
          }
        }
      ]
    })
  );
  const premLint = lintPowerPilotPlan(premiumPlan.plan);
  assert.equal(premLint.compliantM365FreeTier, false);
  assert.ok(premLint.findings.some((f) => f.message.includes('HTTP')));
});
