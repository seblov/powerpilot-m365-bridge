import test from 'node:test';
import assert from 'node:assert/strict';
import { lintPowerPilotPlan } from '../extension/shared/m365-linter.js';

test('lintPowerPilotPlan passes clean Baseline M365 SharePoint responsive plan with score 100', () => {
  const plan = {
    formFactor: 'responsive',
    dataSources: ['SharePoint: Tasks', 'Office 365 Users'],
    steps: [
      {
        id: 'step-1',
        type: 'set_property',
        control: 'galTasks',
        property: 'Items',
        formula: 'SortByColumns(Filter(Tasks, StartsWith(Title, txtSearch.Text)), "Modified", SortOrder.Descending)'
      },
      {
        id: 'step-2',
        type: 'paste_yaml',
        target: 'scrTasks',
        yaml: `- lblTitle:\n    Control: Label@2.5.1\n    Properties:\n      Width: =Parent.Width\n      Text: =Office365Users.MyProfileV2().displayName`
      }
    ]
  };

  const report = lintPowerPilotPlan(plan);
  assert.equal(report.compliantM365FreeTier, true);
  assert.equal(report.score, 100);
  assert.equal(report.findings.length, 0);
});

test('lintPowerPilotPlan catches Premium connectors (Dataverse, SQL, HTTP)', () => {
  const plan = {
    formFactor: 'desktop',
    dataSources: ['Dataverse: cr4a1_projects', 'SQLServer: dbo.Orders'],
    steps: [
      {
        id: 'step-1',
        type: 'set_property',
        control: 'btnSync',
        property: 'OnSelect',
        formula: 'HTTPWithAzureAD.InvokeHttpRequest("GET", "https://api.example.com")'
      }
    ]
  };

  const report = lintPowerPilotPlan(plan);
  assert.equal(report.compliantM365FreeTier, false);
  assert.ok(report.counts.error >= 3);
  assert.ok(report.findings.some((f) => f.message.includes('Dataverse')));
  assert.ok(report.findings.some((f) => f.message.includes('SQL Server')));
  assert.ok(report.findings.some((f) => f.message.includes('HTTP')));
});

test('lintPowerPilotPlan catches SharePoint non-delegable formulas and ignores local collections', () => {
  const plan = {
    formFactor: 'responsive',
    dataSources: ['SharePoint: Assets'],
    steps: [
      {
        id: 'step-1',
        type: 'set_property',
        control: 'galAssets',
        property: 'Items',
        formula: 'Search(Assets, txtSearch.Text, "Title")'
      },
      {
        id: 'step-2',
        type: 'set_property',
        control: 'lblCount',
        property: 'Text',
        formula: 'CountRows(Filter(Assets, Lower(Title) = Lower(txtSearch.Text)))'
      },
      {
        id: 'step-3',
        type: 'set_property',
        control: 'galLocal',
        property: 'Items',
        formula: 'Search(colCachedAssets, txtSearch.Text, "Title")'
      }
    ]
  };

  const report = lintPowerPilotPlan(plan);
  assert.equal(report.compliantM365FreeTier, true);
  // Step 1 triggers Search() warning; Step 2 triggers CountRows(Filter()) + Lower() inside Filter(); Step 3 (col*) is ignored
  assert.ok(report.findings.some((f) => f.control === 'galAssets' && f.category === 'sharepoint-delegation'));
  assert.ok(report.findings.some((f) => f.control === 'lblCount' && f.message.includes('Lower()')));
  assert.ok(report.findings.some((f) => f.control === 'lblCount' && f.message.includes('CountRows')));
  assert.ok(!report.findings.some((f) => f.control === 'galLocal'));
});

test('lintPowerPilotPlan flags Navigate() in App.OnStart and hardcoded width in responsive apps', () => {
  const plan = {
    formFactor: 'responsive',
    steps: [
      {
        id: 'step-1',
        type: 'set_property',
        control: 'App',
        property: 'OnStart',
        formula: 'Navigate(scrHome)'
      },
      {
        id: 'step-2',
        type: 'set_property',
        control: 'conMain',
        property: 'Width',
        formula: '1366'
      }
    ]
  };

  const report = lintPowerPilotPlan(plan);
  assert.ok(report.findings.some((f) => f.message.includes('App.OnStart')));
  assert.ok(report.findings.some((f) => f.message.includes('Hardcoded Width')));
});
