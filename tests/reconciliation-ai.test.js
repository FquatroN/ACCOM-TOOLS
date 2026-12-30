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
      const requestId = JSON.parse(outbound.input)[0].id;
      return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ decisions: [{ id: requestId, decision: 'match', reason: 'Supplier matches' }] }) }] }] }) };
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

test('incomplete model batches retry in smaller groups and preserve cross-group ambiguity', async () => {
  const candidates = [
    { id: 'real-one', documentId: 'doc-shared', bankId: 'b1' },
    { id: 'real-two', documentId: 'd2', bankId: 'b2' },
    { id: 'real-three', documentId: 'doc-shared', bankId: 'b3' },
    { id: 'real-four', documentId: 'd4', bankId: 'b4' },
  ];
  const batchSizes = [];
  const result = await analyze({ candidates, apiKey: 'synthetic-key', fetchImpl: async (_, options) => {
    const request = JSON.parse(options.body);
    const rows = JSON.parse(request.input);
    batchSizes.push(rows.length);
    const chosen = batchSizes.length === 1 ? rows.slice(0, -1) : rows;
    return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ decisions: chosen.map(row => ({ id: row.id, decision: 'match', reason: 'Potential match' })) }) }] }] }) };
  } });
  assert.deepEqual(batchSizes, [4, 2, 2]);
  assert.deepEqual(result.map(row => row.id), ['real-one', 'real-two', 'real-three', 'real-four']);
  assert.deepEqual(result.map(row => row.status), ['ambiguous', 'proposed', 'ambiguous', 'proposed']);
});

test('retries are bounded and incomplete results never become partial proposals', async () => {
  const candidates = Array.from({ length: 4 }, (_, index) => ({ id: `real-${index}`, documentId: `d${index}`, bankId: `b${index}` }));
  let calls = 0;
  await assert.rejects(() => analyze({ candidates, apiKey: 'synthetic-key', fetchImpl: async () => {
    calls++;
    return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: '{"decisions":[]}' }] }] }) };
  } }), error => error.aiFailureCode === 'provider_invalid_response' && error.aiResponseIssue === 'decision_count_mismatch');
  assert.ok(calls <= 3, 'a failed batch must not cause unbounded provider calls');
});

test('provider receives short opaque pair IDs and never receives real record IDs', async () => {
  const candidates = [{ id: 'private-pair-id', documentId: 'private-document-id', bankId: 'private-bank-id' }];
  let requestText;
  const result = await analyze({ candidates, apiKey: 'synthetic-key', fetchImpl: async (_, options) => {
    const request = JSON.parse(options.body);
    requestText = request.input;
    const rows = JSON.parse(request.input);
    return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ decisions: [{ id: rows[0].id, decision: 'match', reason: 'Plausible' }] }) }] }] }) };
  } });
  assert.doesNotMatch(requestText, /private-pair-id|private-document-id|private-bank-id/);
  assert.equal(result[0].id, 'private-pair-id');
});

test('multiple output text fragments are combined before validating a complete response', async () => {
  const candidates = [{ id: 'real-one', documentId: 'd1', bankId: 'b1' }];
  const result = await analyze({ candidates, apiKey: 'synthetic-key', fetchImpl: async (_, options) => {
    const alias = JSON.parse(JSON.parse(options.body).input)[0].id;
    const text = JSON.stringify({ decisions: [{ id: alias, decision: 'match', reason: 'Matching' }] });
    const midpoint = Math.floor(text.length / 2);
    return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [
      { type: 'output_text', text: text.slice(0, midpoint) }, { type: 'output_text', text: text.slice(midpoint) },
    ] }] }) };
  } });
  assert.equal(result[0].id, 'real-one');
  assert.equal(result[0].status, 'proposed');
});

test('provider refusals fail closed and are not retried as partial matches', async () => {
  let calls = 0;
  const candidates = [{ id: 'one', documentId: 'd1', bankId: 'b1' }, { id: 'two', documentId: 'd2', bankId: 'b2' }];
  await assert.rejects(() => analyze({ candidates, apiKey: 'synthetic-key', fetchImpl: async () => {
    calls++;
    return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'refusal', refusal: 'private text' }] }] }) };
  } }), error => error.aiFailureCode === 'provider_invalid_response' && error.aiResponseIssue === 'provider_refusal');
  assert.equal(calls, 1);
});

test('duplicate and invented response IDs trigger a bounded retry without logging IDs', async () => {
  for (const problem of ['duplicate', 'invented']) {
    const candidates = Array.from({ length: 4 }, (_, index) => ({ id: `secret-pair-${index}`, documentId: `d${index}`, bankId: `b${index}` }));
    const originalWarn = console.warn;
    const logs = [];
    console.warn = (...args) => logs.push(args);
    let calls = 0;
    try {
      const result = await analyze({ candidates, apiKey: 'secret-key', fetchImpl: async (_, options) => {
        calls++;
        const rows = JSON.parse(JSON.parse(options.body).input);
        const decisions = rows.map(row => ({ id: row.id, decision: 'no_match', reason: 'Different' }));
        if (calls === 1) decisions[1].id = problem === 'duplicate' ? decisions[0].id : 'unknown-secret';
        return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ decisions }) }] }] }) };
      } });
      assert.equal(calls, 3);
      assert.equal(result.length, 4);
      assert.match(JSON.stringify(logs), problem === 'duplicate' ? /duplicate_id/ : /unknown_id/);
      assert.doesNotMatch(JSON.stringify(logs), /secret-pair|secret-key|unknown-secret/);
    } finally { console.warn = originalWarn; }
  }
});
