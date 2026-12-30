const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const handlerPath = path.resolve(__dirname, '../api/reconciliation-ai.js');
const supabasePath = require.resolve('../api/_supabase');
const aiPath = require.resolve('../api/_reconciliation-ai');
const realAnalyze = require('../api/_reconciliation-ai').analyzeCandidateBatch;

async function exercise({ request, rpc, authorize, analyze }) {
  const previous = [handlerPath, supabasePath, aiPath].map(key => require.cache[key]);
  delete require.cache[handlerPath];
  require.cache[supabasePath] = { id: supabasePath, filename: supabasePath, loaded: true, exports: {
    cleanText: value => String(value ?? '').trim(), parseBody: async req => req.body || {},
    requireFeature: authorize || (async () => ({ user: { email: 'user@example.test' }, access: { profile: { id: 'profile' } } })),
    restQuery: rpc, sendError: (res, error) => res.status(error.statusCode || 500).json({ error: error.message }),
  } };
  require.cache[aiPath] = { id: aiPath, filename: aiPath, loaded: true, exports: { analyzeCandidateBatch: analyze } };
  let handler;
  try { handler = require(handlerPath); } catch (error) { if (error.code !== 'MODULE_NOT_FOUND') throw error; }
  try {
    assert.equal(typeof handler, 'function', 'AI reconciliation endpoint must exist');
    const response = { statusCode: 0, status(code) { this.statusCode = code; return this; }, json(value) { this.body = value; return this; }, setHeader() {} };
    await handler(request, response);
    return response;
  } finally {
    [handlerPath, supabasePath, aiPath].forEach((key, index) => { if (previous[index]) require.cache[key] = previous[index]; else delete require.cache[key]; });
  }
}

test('AI analysis invokes provider only for authenticated app users', async () => {
  const runId = '00000000-0000-0000-0000-000000000001';
  const pairId = '00000000-0000-0000-0000-000000000002';
  const calls = [];
  const response = await exercise({
    request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
    rpc: async (name, options) => {
      calls.push({ name, options });
      if (name.includes('create_')) return { runId, status: 'analyzing', candidates: [{ id: pairId, document_id: runId, bank_id: pairId, document_date: '2026-01-01', bank_date: '2026-01-01', document_amount: 10, bank_amount: -10, supplier: 'Test', document_number: 'F1', document_description: 'Test', bank_description: 'Test' }] };
      return { runId, status: 'ready', proposals: [] };
    },
    analyze: async candidates => { assert.equal(candidates.candidates.length, 1); return [{ id: pairId, status: 'proposed', reason: 'matching supplier' }]; },
  });
  assert.equal(response.statusCode, 200);
  assert.equal(calls[0].options.body.p_actor, 'user@example.test');
  assert.equal(calls[1].options.body.p_decisions[0].decision, 'match');
});

test('unauthorized users cannot initiate AI matching', async () => {
  let accessed = false;
  const response = await exercise({ request: { method: 'POST', body: { action: 'analyze' } },
    authorize: async () => { const error = new Error('Forbidden'); error.statusCode = 403; throw error; },
    rpc: async () => { accessed = true; }, analyze: async () => { accessed = true; } });
  assert.equal(response.statusCode, 403);
  assert.equal(accessed, false);
});

test('only an explicitly selected proposal can be executed and actor comes from authentication', async () => {
  const proposalId = '00000000-0000-0000-0000-000000000002';
  let invocation;
  const response = await exercise({ request: { method: 'POST', body: { action: 'execute', proposalId, comment: 'Approved difference' } },
    rpc: async (name, options) => { invocation = { name, options }; return { status: 'completed', reconciliationId: proposalId }; } });
  assert.equal(response.statusCode, 200);
  assert.equal(invocation.name, 'rpc/execute_financial_reconciliation_ai_proposal');
  assert.deepEqual(invocation.options.body, { p_candidate_id: proposalId, p_actor: 'user@example.test', p_comment: 'Approved difference' });
});

test('settings updates require settings access and never permit scheduling', async () => {
  let requiredArea, call;
  const response = await exercise({
    request: { method: 'PUT', body: { enabled: true, allowManualExecution: true, maxDifferenceDays: 30, differenceAllowed: '0.00' } },
    authorize: async (_, area) => { requiredArea = area; return { user: { email: 'settings@example.test' }, access: { profile: { id: 'profile' } } }; },
    rpc: async (name, options) => { call = { name, options }; return { enabled: true, allow_manual_execution: true, max_difference_days: 30, difference_allowed: 0, include_in_scheduled_batch: false }; },
  });
  assert.equal(response.statusCode, 200);
  assert.equal(requiredArea, 'settings');
  assert.equal(call.name, 'rpc/update_financial_reconciliation_ai_rule');
  assert.equal(call.options.body.p_actor, 'settings@example.test');
  const invalid = await exercise({ request: { method: 'PUT', body: { enabled: true, allowManualExecution: true, maxDifferenceDays: 30, differenceAllowed: '0.00', includeInScheduledBatch: true } }, rpc: async () => { throw new Error('must not save'); } });
  assert.equal(invalid.statusCode, 400);
});

test('more than one model batch is analyzed without silently dropping candidates', async () => {
  const runId = '00000000-0000-0000-0000-000000000001';
  const candidates = Array.from({ length: 101 }, (_, index) => ({ id: String(index), document_id: String(index), bank_id: String(index) }));
  let total = 0, persisted = 0;
  const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
    rpc: async (name, options) => {
      if (name.includes('create_')) return { runId, status: 'analyzing', candidates };
      persisted = options.body.p_decisions.length;
      return { runId, status: 'ready', proposals: [] };
    },
    analyze: async ({ candidates: page }) => { total += page.length; return page.map(c => ({ id: c.id, status: 'skipped', reason: 'Different' })); },
  });
  assert.equal(response.statusCode, 200);
  assert.equal(total, 101);
  assert.equal(persisted, 101);
});

test('database diagnostics are never exposed to users', async () => {
  const response = await exercise({ request: { method: 'POST', body: { action: 'execute', proposalId: '00000000-0000-0000-0000-000000000002' } },
    rpc: async () => { const error = new Error('private database details'); error.statusCode = 400; error.supabasePayload = { message: 'private database details' }; throw error; } });
  assert.equal(response.body.error.includes('private database details'), false);
});

test('candidate limits are reported without exposing database diagnostics', async () => {
  const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: '00000000-0000-0000-0000-000000000001' } },
    rpc: async () => { const error = new Error('sensitive details'); error.statusCode = 400; error.supabasePayload = { message: 'AI candidate limit exceeded; analysis was not performed.' }; throw error; } });
  assert.match(response.body.error, /candidate limit/i);
  assert.doesNotMatch(response.body.error, /sensitive/);
});

test('retrying a ready run returns its saved proposals without resending records to the model', async () => {
  let contacted = false;
  const runId = '00000000-0000-0000-0000-000000000001';
  const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
    rpc: async () => ({ runId, status: 'ready', proposals: [{ id: 'existing', status: 'proposed' }] }),
    analyze: async () => { contacted = true; throw new Error('must not contact provider'); },
  });
  assert.equal(response.statusCode, 200);
  assert.equal(response.body.proposals[0].id, 'existing');
  assert.equal(contacted, false);
});

test('AI provider failures return useful categories and log no private details', async () => {
  const runId = '00000000-0000-0000-0000-000000000001';
  const pairId = '00000000-0000-0000-0000-000000000002';
  const originalError = console.error;
  const logs = [];
  console.error = (...args) => logs.push(args);
  try {
    const cases = [
      { code: 'missing_api_key', message: /not configured/i },
      { code: 'provider_authentication', message: /authentication/i, status: 401 },
      { code: 'provider_rate_limit', message: /rate limit/i, status: 429 },
      { code: 'provider_request', message: /request/i, status: 400 },
      { code: 'provider_unavailable', message: /unavailable/i, status: 503 },
      { code: 'provider_timeout', message: /timed out/i },
      { code: 'provider_network', message: /connect/i },
      { code: 'provider_incomplete', message: /incomplete/i },
      { code: 'provider_invalid_response', message: /invalid response/i },
      { code: 'invalid_candidate', message: /candidate/i },
    ];
    for (const entry of cases) {
      const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
        rpc: async () => ({ runId, status: 'analyzing', candidates: [{ id: pairId, document_id: runId, bank_id: pairId }] }),
        analyze: async () => { const error = new Error('PRIVATE TRANSACTION secret-key'); error.aiFailureCode = entry.code; error.providerStatus = entry.status; throw error; },
      });
      assert.equal(response.statusCode, 500);
      assert.match(response.body.error, entry.message);
      assert.doesNotMatch(response.body.error, /PRIVATE TRANSACTION|secret-key/);
    }
    const rendered = JSON.stringify(logs);
    assert.match(rendered, /provider_timeout/);
    assert.match(rendered, /provider_rate_limit/);
    assert.doesNotMatch(rendered, /PRIVATE TRANSACTION|secret-key|user@example|00000000/);
  } finally { console.error = originalError; }
});

test('unrecognized diagnostics are reduced to a generic category', async () => {
  const originalError = console.error;
  const logs = [];
  console.error = (...args) => logs.push(args);
  try {
    const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: '00000000-0000-0000-0000-000000000001' } },
      rpc: async () => { const error = new Error('secret private data'); error.aiFailureCode = 'ATTACKER secret private data'; throw error; },
    });
    assert.equal(response.statusCode, 500);
    assert.doesNotMatch(JSON.stringify({ response: response.body, logs }), /secret private data|ATTACKER/);
  } finally { console.error = originalError; }
});

test('a provider authentication error flows from the real adapter to a safe app response', async () => {
  const originalError = console.error, originalFetch = global.fetch, originalKey = process.env.OPENAI_API_KEY;
  const logs = [];
  console.error = (...args) => logs.push(args);
  global.fetch = async () => ({ ok: false, status: 401 });
  process.env.OPENAI_API_KEY = 'synthetic-secret';
  try {
    const runId = '00000000-0000-0000-0000-000000000001';
    const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
      rpc: async () => ({ runId, status: 'analyzing', candidates: [{ id: 'one', document_id: 'doc', bank_id: 'bank', supplier: 'private-supplier' }] }),
      analyze: realAnalyze,
    });
    assert.equal(response.statusCode, 500);
    assert.match(response.body.error, /authentication/i);
    assert.match(JSON.stringify(logs), /provider_authentication/);
    assert.doesNotMatch(JSON.stringify({ logs, response: response.body }), /synthetic-secret|private-supplier/);
  } finally {
    console.error = originalError;
    global.fetch = originalFetch;
    if (originalKey === undefined) delete process.env.OPENAI_API_KEY;
    else process.env.OPENAI_API_KEY = originalKey;
  }
});

test('invalid response diagnostics distinguish missing decisions without leaking untrusted issue text', async () => {
  const originalError = console.error;
  const logs = [];
  console.error = (...args) => logs.push(args);
  try {
    const request = { method: 'POST', body: { action: 'analyze', clientRequestId: '00000000-0000-0000-0000-000000000001' } };
    const rpc = async () => ({ runId: request.body.clientRequestId, status: 'analyzing', candidates: [{ id: 'one', document_id: 'doc', bank_id: 'bank' }] });
    const response = await exercise({ request, rpc, analyze: async () => {
      const error = new Error('confidential'); error.aiFailureCode = 'provider_invalid_response'; error.aiResponseIssue = 'decision_count_mismatch'; throw error;
    } });
    assert.match(response.body.error, /incomplete.*list/i);
    assert.match(JSON.stringify(logs), /decision_count_mismatch/);
    const malicious = await exercise({ request, rpc, analyze: async () => {
      const error = new Error('private data'); error.aiFailureCode = 'provider_invalid_response'; error.aiResponseIssue = 'ATTACK private data'; throw error;
    } });
    assert.doesNotMatch(JSON.stringify({ logs, body: malicious.body }), /ATTACK|private data|confidential/);
  } finally { console.error = originalError; }
});

test('a failed provider batch never writes partial decisions to the database', async () => {
  const runId = '00000000-0000-0000-0000-000000000001';
  let finishCalls = 0;
  const originalError = console.error;
  console.error = () => {};
  try {
    const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
      rpc: async (name) => { if (name.includes('finish_')) finishCalls++; return { runId, status: 'analyzing', candidates: [{ id: 'one', document_id: 'doc', bank_id: 'bank' }] }; },
      analyze: async () => { const error = new Error('invalid'); error.aiFailureCode = 'provider_invalid_response'; error.aiResponseIssue = 'duplicate_id'; throw error; },
    });
    assert.equal(response.statusCode, 500);
    assert.equal(finishCalls, 0);
  } finally { console.error = originalError; }
});

test('a recovered incomplete batch passes every original candidate to the database with overlaps marked uncertain', async () => {
  const originalWarn = console.warn, originalFetch = global.fetch, originalKey = process.env.OPENAI_API_KEY;
  const runId = '00000000-0000-0000-0000-000000000001';
  const candidates = [
    { id: 'one', document_id: 'shared', bank_id: 'b1' },
    { id: 'two', document_id: 'd2', bank_id: 'b2' },
    { id: 'three', document_id: 'shared', bank_id: 'b3' },
    { id: 'four', document_id: 'd4', bank_id: 'b4' },
  ];
  let calls = 0, persisted;
  console.warn = () => {};
  process.env.OPENAI_API_KEY = 'synthetic-key';
  global.fetch = async (_, options) => {
    const rows = JSON.parse(JSON.parse(options.body).input);
    calls++;
    const chosen = calls === 1 ? rows.slice(0, -1) : rows;
    return { ok: true, json: async () => ({ status: 'completed', output: [{ type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ decisions: chosen.map(row => ({ id: row.id, decision: 'match', reason: 'Potential match' })) }) }] }] }) };
  };
  try {
    const response = await exercise({ request: { method: 'POST', body: { action: 'analyze', clientRequestId: runId } },
      rpc: async (name, options) => {
        if (name.includes('create_')) return { runId, status: 'analyzing', candidates };
        persisted = options.body.p_decisions;
        return { runId, status: 'ready', proposals: [] };
      }, analyze: realAnalyze,
    });
    assert.equal(response.statusCode, 200);
    assert.equal(calls, 3);
    assert.deepEqual(persisted.map(item => item.id), ['one', 'two', 'three', 'four']);
    assert.deepEqual(persisted.map(item => item.decision), ['uncertain', 'match', 'uncertain', 'match']);
  } finally {
    console.warn = originalWarn;
    global.fetch = originalFetch;
    if (originalKey === undefined) delete process.env.OPENAI_API_KEY;
    else process.env.OPENAI_API_KEY = originalKey;
  }
});
