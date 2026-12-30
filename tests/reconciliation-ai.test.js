const test = require('node:test');
const assert = require('node:assert/strict');

let validator, analyze;
try { ({ validateAiDecisions: validator, analyzeCandidateBatch: analyze } = require('../api/_reconciliation-ai')); } catch (error) {
  if (error.code !== 'MODULE_NOT_FOUND') throw error;
}

test('AI matching validates complete responses against candidate IDs', () => {
  assert.equal(typeof validator, 'function', 'AI decision validator must exist');
  const pairs = [{ id: 'one', documentId: 'd1', bankId: 'b1' }];
  assert.deepEqual(validator(pairs, { decisions: [{ id: 'one', decision: 'match', reason: 'Supplier matches' }] }),
    [{ id: 'one', status: 'proposed', reason: 'Supplier matches' }]);
  assert.throws(() => validator(pairs, { decisions: [{ id: 'invented', decision: 'match', reason: 'x' }] }));
  assert.throws(() => validator(pairs, { decisions: [] }));
});

test('model request excludes unrelated fields and validates provider output', async () => {
  assert.equal(typeof analyze, 'function', 'AI analysis adapter must exist');
  let outbound;
  const result = await analyze({
    apiKey: 'test-key', model: 'test-model',
    candidates: [{ id: 'one', documentId: 'd1', bankId: 'b1',
      documentDate: '2026-01-01', bankDate: '2026-01-02', documentAmount: 12, bankAmount: -12,
      supplier: 'Bakery', documentNumber: 'F123', documentDescription: 'Bread', bankDescription: 'Bakery',
      attachment: 'PRIVATE ATTACHMENT', privateField: 'SECRET' }],
    fetchImpl: async (url, options) => {
      outbound = JSON.parse(options.body);
      return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ decisions: [{ id: 'one', decision: 'match', reason: 'Supplier matches' }] }) }] }] }) };
    },
  });
  assert.deepEqual(result, [{ id: 'one', status: 'proposed', reason: 'Supplier matches' }]);
  assert.equal(JSON.stringify(outbound).includes('PRIVATE ATTACHMENT'), false);
  assert.equal(JSON.stringify(outbound).includes('SECRET'), false);
  assert.equal(outbound.store, false);
});

test('provider failures and incomplete responses cannot produce proposals', async () => {
  assert.equal(typeof analyze, 'function', 'AI analysis adapter must exist');
  const candidates = [{ id: 'one', documentId: 'd1', bankId: 'b1' }];
  await assert.rejects(() => analyze({ candidates, apiKey: 'test', fetchImpl: async () => ({ ok: false }) }));
  await assert.rejects(() => analyze({ candidates, apiKey: 'test', fetchImpl: async () => ({ ok: true, json: async () => ({ status: 'incomplete', output: [] }) }) }));
});

test('AI analysis classifies configuration, provider, timeout and invalid responses without exposing details', async () => {
  const candidates = [{ id: 'one', documentId: 'd1', bankId: 'b1' }];
  const cases = [
    { key: '', fetchImpl: async () => { throw new Error('should not call'); }, code: 'missing_api_key' },
    { key: 'secret-key', fetchImpl: async () => ({ ok: false, status: 401 }), code: 'provider_authentication' },
    { key: 'secret-key', fetchImpl: async () => ({ ok: false, status: 429 }), code: 'provider_rate_limit' },
    { key: 'secret-key', fetchImpl: async () => ({ ok: false, status: 400 }), code: 'provider_request' },
    { key: 'secret-key', fetchImpl: async () => ({ ok: false, status: 503 }), code: 'provider_unavailable' },
    { key: 'secret-key', fetchImpl: async () => { const error = new Error('private data'); error.name = 'TimeoutError'; throw error; }, code: 'provider_timeout' },
    { key: 'secret-key', fetchImpl: async () => { throw new Error('private data'); }, code: 'provider_network' },
    { key: 'secret-key', fetchImpl: async () => ({ ok: true, json: async () => ({ status: 'incomplete', output: [] }) }), code: 'provider_incomplete' },
    { key: 'secret-key', fetchImpl: async () => ({ ok: true, json: async () => ({ status: 'completed', output: [] }) }), code: 'provider_invalid_response' },
  ];
  for (const entry of cases) {
    await assert.rejects(() => analyze({ candidates, apiKey: entry.key, fetchImpl: entry.fetchImpl }), error => {
      assert.equal(error.aiFailureCode, entry.code);
      assert.doesNotMatch(error.message, /secret-key|private data/);
      return true;
    });
  }
});

test('AI matches competing for the same document or bank remain ambiguous', () => {
  assert.equal(typeof validator, 'function', 'AI decision validator must exist');
  const pairs = [
    { id: 'one', documentId: 'd1', bankId: 'b1' },
    { id: 'two', documentId: 'd2', bankId: 'b1' },
  ];
  const decisions = pairs.map(({ id }) => ({ id, decision: 'match', reason: 'Plausible' }));
  assert.deepEqual(validator(pairs, { decisions }).map(row => row.status), ['ambiguous', 'ambiguous']);
});

test('an uncertain candidate prevents an overlapping match from being proposed', () => {
  assert.equal(typeof validator, 'function', 'AI decision validator must exist');
  const pairs = [
    { id: 'one', documentId: 'd1', bankId: 'b1' },
    { id: 'two', documentId: 'd1', bankId: 'b2' },
  ];
  const decisions = [
    { id: 'one', decision: 'match', reason: 'Likely' },
    { id: 'two', decision: 'uncertain', reason: 'Cannot rule out' },
  ];
  assert.deepEqual(validator(pairs, { decisions }).map(row => row.status), ['ambiguous', 'ambiguous']);
});

test('duplicate document-bank pairs are rejected before contacting the model', async () => {
  let contacted = false;
  const candidates = [
    { id: 'one', documentId: 'd1', bankId: 'b1' },
    { id: 'two', documentId: 'd1', bankId: 'b1' },
  ];
  await assert.rejects(() => analyze({ candidates, apiKey: 'test', fetchImpl: async () => {
    contacted = true;
    throw new Error('must not contact provider');
  } }));
  assert.equal(contacted, false);
});

test('an oversized batch is rejected rather than silently dropping candidates', async () => {
  let contacted = false;
  const candidates = Array.from({ length: 101 }, (_, index) => ({ id: String(index), documentId: String(index), bankId: String(index) }));
  await assert.rejects(() => analyze({ candidates, apiKey: 'test', fetchImpl: async () => {
    contacted = true;
    throw new Error('must not contact provider');
  } }));
  assert.equal(contacted, false);
});

test('AI rule accepts editable limits but never accepts scheduled execution', () => {
  const { normalizeAiRuleSettings } = require('../api/_reconciliation-ai');
  assert.equal(typeof normalizeAiRuleSettings, 'function');
  const rule = { ruleKey: 'ai_financial_documents_cgd_bank_statement', ruleVersion: 1,
    enabled: true, allowManualExecution: true, includeInScheduledBatch: false,
    differenceAllowed: '1.50', maxDifferenceDays: 30, priority: 8 };
  const normalized = normalizeAiRuleSettings(rule);
  assert.equal(normalized.differenceAllowedCents, 150);
  assert.throws(() => normalizeAiRuleSettings({ ...rule, includeInScheduledBatch: true }));
  assert.throws(() => normalizeAiRuleSettings({ ...rule, maxDifferenceDays: 91 }));
});
