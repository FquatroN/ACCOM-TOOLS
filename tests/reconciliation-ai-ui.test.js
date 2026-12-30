const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
let render;
try { render = require('../reconciliation-ai-ui').renderProposal; } catch (error) { if (error.code !== 'MODULE_NOT_FOUND') throw error; }

test('a nonzero proposal asks for an explicit comment and escapes untrusted descriptions', () => {
  assert.equal(typeof render, 'function');
  const html = render({ id: 'one', status: 'proposed', reason: '<script>bad</script>', supplier: 'Test',
    document_amount: 100, bank_amount: -99.99, document_description: '<img src=x>', bank_description: 'Bank' });
  assert.match(html, /required/);
  assert.match(html, /Execute/);
  assert.doesNotMatch(html, /<script>|<img/);
  assert.match(html, /0\.01/);
});

test('ambiguous and skipped matches cannot be executed', () => {
  assert.equal(typeof render, 'function');
  for (const status of ['ambiguous', 'skipped']) {
    assert.doesNotMatch(render({ id: 'one', status, document_amount: 10, bank_amount: -10 }), /data-ai-execute/);
  }
});

test('execution refuses a nonzero proposal without a comment before contacting the server', async () => {
  const { executeProposal } = require('../reconciliation-ai-ui');
  assert.equal(typeof executeProposal, 'function');
  let called = false;
  const proposal = { id: 'one', status: 'proposed', document_amount: 10, bank_amount: -9.99 };
  await assert.rejects(() => executeProposal(proposal, '  ', async () => { called = true; }));
  assert.equal(called, false);
  await executeProposal(proposal, 'Verified', async payload => { called = true; assert.equal(payload.comment, 'Verified'); });
  assert.equal(called, true);
});

test('retrying a failed analysis reuses its request id', async () => {
  const source = fs.readFileSync(path.join(__dirname, '../app-main.js'), 'utf8');
  const start = source.indexOf('async function analyzeFinancialReconciliationAi()');
  const end = source.indexOf('\nasync function executeFinancialReconciliationAiProposal', start);
  assert.ok(start >= 0 && end > start);
  const elements = { 'financial-reconciliation-ai-analyze': { disabled: false }, 'financial-reconciliation-ai-status': {}, 'financial-reconciliation-ai-proposals': {} };
  const state = { busy: false, proposals: [] };
  const ids = [];
  const analyze = new Function('document', 'financialReconciliationAi', 'api', 'crypto', 'FinancialReconciliationAiUi', `${source.slice(start, end)}; return analyzeFinancialReconciliationAi;`)(
    { getElementById: id => elements[id] }, state,
    async (_, options) => { ids.push(options.body.clientRequestId); if (ids.length === 1) throw new Error('network'); return { proposals: [] }; },
    { randomUUID: () => `request-${ids.length}` }, { renderProposal: () => '' });
  await analyze();
  await analyze();
  assert.equal(ids.length, 2);
  assert.equal(ids[0], ids[1]);
});

test('a definitively stale analysis starts a fresh request on retry', async () => {
  const source = fs.readFileSync(path.join(__dirname, '../app-main.js'), 'utf8');
  const start = source.indexOf('async function analyzeFinancialReconciliationAi()');
  const end = source.indexOf('\nasync function executeFinancialReconciliationAiProposal', start);
  const elements = { 'financial-reconciliation-ai-analyze': { disabled: false }, 'financial-reconciliation-ai-status': {}, 'financial-reconciliation-ai-proposals': {} };
  const state = { busy: false, proposals: [] };
  const ids = [];
  const analyze = new Function('document', 'financialReconciliationAi', 'api', 'crypto', 'FinancialReconciliationAiUi', `${source.slice(start, end)}; return analyzeFinancialReconciliationAi;`)(
    { getElementById: id => elements[id] }, state,
    async (_, options) => { ids.push(options.body.clientRequestId); if (ids.length === 1) throw new Error('AI reconciliation state changed or could not be processed. Refresh and try again.'); return { proposals: [] }; },
    { randomUUID: () => `request-${ids.length}` }, { renderProposal: () => '' });
  await analyze();
  await analyze();
  assert.notEqual(ids[0], ids[1]);
});

test('opening the Automatic tab loads the AI rule availability', async () => {
  const source = fs.readFileSync(path.join(__dirname, '../app-main.js'), 'utf8');
  const start = source.indexOf('async function setFinancialReconciliationTab(');
  const end = source.indexOf('\nfunction onFinancialReconciliationTabKeydown', start);
  const current = { loaded: true, automation: { loaded: true }, historySearch: { loaded: true } };
  let aiLoaded = false;
  const setTab = new Function('normalizeFinancialReconciliationTab', 'financialReconciliationState', 'renderFinancialReconciliation', 'els', 'loadFinancialReconciliationAutomationRules', 'loadFinancialReconciliationHistory', 'loadFinancialReconciliationWorkspace', 'loadFinancialReconciliationAiRule', `${source.slice(start, end)}; return setFinancialReconciliationTab;`)(
    value => value, () => current, () => {}, {}, async () => {}, async () => {}, async () => {}, async () => { aiLoaded = true; });
  await setTab('automatic');
  assert.equal(aiLoaded, true);
});
