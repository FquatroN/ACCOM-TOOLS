const test = require('node:test');
const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');

test('initial configuration contains the requested tasks in their original order', () => {
  const { DEFAULT_NIGHT_REPORT_SETTINGS } = require('../api/_night-report');
  const items = DEFAULT_NIGHT_REPORT_SETTINGS.items;
  assert.equal(items.length, 17);
  assert.deepEqual(items.map(i => i.type), [...Array(10).fill('Task'), ...Array(5).fill('Check'), ...Array(2).fill('Other')]);
  assert.equal(items[0].text, 'Noshows cancelados – indicar números');
  assert.equal(items[16].text, 'Outros temas a reportar (manutenção, etc..)');
  assert.deepEqual(items.map(i => i.text), [
    'Noshows cancelados – indicar números', 'Noshows booking e expedia cancelados nos backoffices respetivos',
    'Quadro da receção atualizado', 'Emails de agradecimento para hostel', 'Emails de agradecimento para apartamentos',
    'Enviar email de boas vindas hostel', 'Tratar releases do dia', 'Pão e Bolos recebidos da panificação mecânica',
    'Pequeno Almoço colocado', 'Cobrar cartões virtuais booking, expedia, agoda e edreams (hostel e apartamentos)',
    'Emails respondidos no dia verificados', 'Transfers marcados no dia corretos (email correto, google drive e charge)',
    'Tours marcados no dia corretos (cityaccess/plataforma empresa, e charge na reserva)', 'Verificar valor FDM corresponde ao Fact (excel controlo)',
    'Diferenças existentes na lavandaria recebida no dia anterior (colocar enviados e recebidos)',
    'Comportamentos incorretos a reportar', 'Outros temas a reportar (manutenção, etc..)',
  ]);
  assert.equal(new Set(items.map(i => i.id)).size, 17);
  assert.ok(items.every(i => i.observationsRequired === false));
});

test('configuration rejects invalid recipients and task types without losing valid ordering', () => {
  const { normalizeNightReportSettings } = require('../api/_night-report');
  const items = [{ id: 'b', type: 'Check', text: 'B', observationsRequired: true }, { id: 'a', type: 'Task', text: 'A', observationsRequired: false }];
  assert.deepEqual(normalizeNightReportSettings({ recipients: ['A@example.com'], items }).items.map(x => x.id), ['b', 'a']);
  assert.throws(() => normalizeNightReportSettings({ recipients: ['bad'], items }), /email/i);
  assert.throws(() => normalizeNightReportSettings({ recipients: [], items: [{ id: 'x', type: 'unknown', text: 'X' }] }), /type/i);
  assert.throws(() => normalizeNightReportSettings({ recipients: [], items: [items[0], items[0]] }), /unique/i);
});

test('submission requires all checks and required observations', () => {
  const { validateNightReportItems } = require('../api/_night-report');
  assert.throws(() => validateNightReportItems([{ id: 'a', type: 'Task', text: 'A', checked: false }], true), /check/i);
  assert.throws(() => validateNightReportItems([{ id: 'a', type: 'Task', text: 'A', checked: true, observationsRequired: true, observations: ' ' }], true), /observation/i);
  assert.doesNotThrow(() => validateNightReportItems([{ id: 'a', type: 'Task', text: 'A', checked: true, observationsRequired: true, observations: 'Done' }], true));
});

test('migration enforces one report per date and one open draft', () => {
  const sql = readFileSync('supabase-migrations/2026-11-27-night-report.sql', 'utf8');
  assert.match(sql, /report_date\s+date\s+not null\s+unique/i);
  assert.match(sql, /unique\s+index[\s\S]*?where\s+status\s*=\s*'open'/i);
  assert.match(sql, /revoke all on table public\.night_reports from public, anon, authenticated/i);
});

test('date validation rejects impossible calendar dates', () => {
  const { validateReportDate } = require('../api/_night-report');
  assert.equal(validateReportDate('2026-11-27'), '2026-11-27');
  assert.throws(() => validateReportDate('2026-02-30'), /date/i);
  assert.throws(() => validateReportDate('27/11/2026'), /date/i);
});

test('answer updates retain the saved task definitions and require every item', () => {
  const { mergeNightReportAnswers } = require('../api/_night-report');
  const snapshot = [{ id: 'a', type: 'Task', text: 'Original', observationsRequired: true, checked: false, observations: '' }];
  assert.throws(() => mergeNightReportAnswers(snapshot, [], true), /task/i);
  assert.throws(() => mergeNightReportAnswers(snapshot, [{ id: 'a', checked: true, observations: '', observationsRequired: false }], true), /observation/i);
  const result = mergeNightReportAnswers(snapshot, [{ id: 'a', checked: true, observations: 'done', text: 'Forged' }], true);
  assert.equal(result[0].text, 'Original');
  assert.equal(result[0].observationsRequired, true);
});

test('settings API saves the ordered configuration only for authorized settings users', async () => {
  const supa = require.resolve('../api/_supabase');
  const handlerPath = require.resolve('../api/night-report-settings');
  const previous = require.cache[supa];
  const writes = [];
  require.cache[supa] = { id: supa, filename: supa, loaded: true, exports: {
    requireAssignedFeature: async (req, area, feature) => { if (!req.authorized || area !== 'settings' || feature !== 'night-report') { const e = new Error('forbidden'); e.statusCode = 403; throw e; } },
    parseBody: async req => req.body,
    restQuery: async (path, options) => { if (options.method === 'POST') writes.push(options.body); return []; },
    sendError: (res, error) => res.status(error.statusCode || 500).json({ error: error.message }),
  }};
  delete require.cache[handlerPath];
  const makeRes = () => ({ status(code) { this.code = code; return this; }, json(value) { this.body = value; return this; } });
  try {
    const handler = require(handlerPath);
    const payload = { recipients: ['a@example.com'], items: [{ id: 'a', type: 'Task', text: 'Task', observationsRequired: true }] };
    let res = makeRes(); await handler({ method: 'PUT', authorized: false, body: { settings: payload } }, res); assert.equal(res.code, 403); assert.equal(writes.length, 0);
    res = makeRes(); await handler({ method: 'PUT', authorized: true, body: { settings: payload } }, res); assert.equal(res.code, 200); assert.deepEqual(writes[0].payload, payload);
  } finally { delete require.cache[handlerPath]; if (previous) require.cache[supa] = previous; else delete require.cache[supa]; }
});

test('report creation requires the Night Report app permission and snapshots configured tasks', async () => {
  const supa = require.resolve('../api/_supabase');
  const path = require.resolve('../api/night-report');
  const previous = require.cache[supa];
  const created = [];
  require.cache[supa] = { id: supa, filename: supa, loaded: true, exports: {
    cleanText: x => String(x ?? '').trim(),
    requireAssignedFeature: async (req, area, feature) => { if (!req.authorized || area !== 'app' || feature !== 'night-report') { const e = new Error('forbidden'); e.statusCode = 403; throw e; } return { user: { id: 'user', email: 'a@example.com' } }; },
    parseBody: async req => req.body || {},
    restQuery: async (resource, options) => { if (resource.startsWith('night_report_settings?')) return []; if (options.method === 'POST') { created.push(options.body); return [{ ...options.body, id: 'report-1' }]; } return []; },
    sendError: (res, e) => res.status(e.statusCode || 500).json({ error: e.message }),
  }};
  delete require.cache[path]; delete require.cache[require.resolve('../api/night-report-settings')];
  const response = () => ({ status(n) { this.code = n; return this; }, json(body) { this.body = body; return this; } });
  try {
    const handler = require(path);
    let res = response(); await handler({ method: 'POST', authorized: false, body: {} }, res); assert.equal(res.code, 403); assert.equal(created.length, 0);
    res = response(); await handler({ method: 'POST', authorized: true, body: { reportDate: '2026-11-26' } }, res); assert.equal(res.code, 201); assert.equal(created[0].report_date, '2026-11-26'); assert.equal(created[0].items.length, 17); assert.ok(created[0].items.every(x => x.checked === false));
  } finally { delete require.cache[path]; delete require.cache[require.resolve('../api/night-report-settings')]; if (previous) require.cache[supa] = previous; else delete require.cache[supa]; }
});

test('report email escapes task and observations and uses a stable revision key', async () => {
  const { sendNightReportEmail } = require('../api/_night-report-email');
  let sent;
  await sendNightReportEmail({ id: 'report-1', report_date: '2026-11-27', revision: 2, reporter_name: 'Maria <M>', items: [{ type: 'Task', text: '<script>', checked: true, observations: '<hello>' }] }, ['a@example.com'], {
    env: { RESEND_API_KEY: 'key', EMAIL_FROM: 'noreply@example.com' },
    fetchImpl: async (_url, options) => { sent = options; return { ok: true, json: async () => ({ id: 'sent-1' }) }; },
  });
  assert.equal(sent.headers['Idempotency-Key'], 'night-report/report-1/2');
  assert.ok(JSON.parse(sent.body).html.includes('&lt;script&gt;'));
  assert.ok(JSON.parse(sent.body).html.includes('Maria &lt;M&gt;'));
  assert.ok(!JSON.parse(sent.body).html.includes('<script>'));
  assert.deepEqual(JSON.parse(sent.body).to, ['a@example.com']);
});

test('report email shows grouped tasks, completion and observations as tables', async () => {
  const { sendNightReportEmail } = require('../api/_night-report-email');
  let message;
  await sendNightReportEmail({ id: 'report-1', report_date: '2026-11-27', revision: 1, items: [
    { type: 'Task', text: 'Close <doors>', checked: true, observations: 'First\nSecond' },
    { type: 'Check', text: 'Count', checked: false, observations: '' },
  ] }, ['a@example.com'], { env: { RESEND_API_KEY: 'key', EMAIL_FROM: 'noreply@example.com' }, fetchImpl: async (_url, options) => { message = JSON.parse(options.body); return { ok: true, json: async () => ({ id: '1' }) }; } });
  assert.match(message.html, /<table\b/i);
  assert.match(message.html, /<th[^>]*>Task<\/th>/i);
  assert.match(message.html, /<th[^>]*>Done<\/th>/i);
  assert.match(message.html, /<th[^>]*>Observations<\/th>/i);
  assert.match(message.html, /Close &lt;doors&gt;/);
  assert.match(message.html, /First<br\s*\/?\s*>Second/i);
  assert.match(message.html, /<h3[^>]*>Task<\/h3>/i);
  assert.match(message.html, /<h3[^>]*>Check<\/h3>/i);
  assert.doesNotMatch(message.html, /<ul\b|<li\b/i);
});

test('email delivery failure is recorded without discarding the report and retry reuses its snapshot', async () => {
  const { deliverNightReport } = require('../api/_night-report-delivery');
  const records = [];
  const delivery = { id: 'delivery-1', report_id: 'report-1', revision: 2, status: 'pending', recipients: ['a@example.com'], report_snapshot: { id: 'report-1', report_date: '2026-11-27', revision: 2, items: [] } };
  const query = async (resource, options) => { records.push({ resource, options }); if (options.method === 'PATCH' && options.body.status === 'sending') return [delivery]; return []; };
  const failed = await deliverNightReport('report-1', 2, { restQuery: query, send: async () => { const error = new Error('rejected'); error.code = 'RESEND_REJECTED'; throw error; } });
  assert.equal(failed.status, 'failed');
  assert.equal(records.at(-1).options.body.status, 'failed');
  let snapshot;
  const sent = await deliverNightReport('report-1', 2, { restQuery: query, send: async (report, recipients) => { snapshot = { report, recipients }; return { id: 'provider-id' }; } });
  assert.equal(sent.status, 'sent'); assert.equal(snapshot.report.revision, 2); assert.deepEqual(snapshot.recipients, ['a@example.com']);
});

test('uncertain transport leaves the delivery claim intact rather than assuming failure', async () => {
  const { deliverNightReport } = require('../api/_night-report-delivery');
  const states = [];
  const query = async (_path, options) => { states.push(options.body.status); return [{ report_snapshot: { id: 'x', revision: 1, items: [] }, recipients: ['a@example.com'] }]; };
  const result = await deliverNightReport('x', 1, { restQuery: query, send: async () => { throw new Error('connection lost'); } });
  assert.equal(result.status, 'uncertain'); assert.deepEqual(states, ['sending']);
});
test('missing email configuration is a known failure that can be retried', async () => {
  const { sendNightReportEmail } = require('../api/_night-report-email');
  await assert.rejects(sendNightReportEmail({ id: 'x', revision: 1, items: [] }, ['a@example.com'], { env: {} }), { code: 'RESEND_REJECTED' });
});

test('submission persists the report and delivery atomically before attempting email', async () => {
  const supa = require.resolve('../api/_supabase'), settingsPath = require.resolve('../api/night-report-settings'), deliveryPath = require.resolve('../api/_night-report-delivery'), handlerPath = require.resolve('../api/night-report');
  const originals = [supa, settingsPath, deliveryPath].map(p => require.cache[p]);
  const id = '00000000-0000-4000-8000-000000000001';
  const item = { id: 'a', type: 'Task', text: 'A', observationsRequired: false, checked: false, observations: '' };
  const calls = [];
  let submitted;
  function mock(path, exports) { require.cache[path] = { id: path, filename: path, loaded: true, exports }; }
  mock(supa, { cleanText: x => String(x ?? '').trim(), requireAssignedFeature: async () => ({ user: { id, email: 'a@example.com' } }), parseBody: async req => req.body,
    restQuery: async (path, options) => { calls.push(path); if (path.startsWith('night_reports?')) return [{ id, status: 'open', updated_at: 'version', revision: 0, items: [item] }]; if (path === 'rpc/submit_night_report') { submitted = options.body; return { id, revision: 1, status: 'submitted' }; } throw new Error(path); },
    sendError: (res, e) => res.status(e.statusCode || 500).json({ error: e.message }) });
  mock(settingsPath, { loadNightReportSettings: async () => ({ recipients: ['a@example.com'] }) });
  mock(deliveryPath, { deliverNightReport: async () => { calls.push('deliver'); return { status: 'sent' }; } });
  delete require.cache[handlerPath];
  const res = { status(code) { this.code = code; return this; }, json(body) { this.body = body; return this; } };
  try {
    await require(handlerPath)({ method: 'PUT', query: { id }, body: { action: 'submit', updatedAt: 'version', reportDate: '2026-11-27', items: [{ id: 'a', checked: true }] } }, res);
    assert.equal(res.code, 400); assert.equal(calls.includes('rpc/submit_night_report'), false);
    await require(handlerPath)({ method: 'PUT', query: { id }, body: { action: 'submit', updatedAt: 'version', reportDate: '2026-11-27', reporterName: 'Maria', items: [{ id: 'a', checked: true }] } }, res);
    assert.equal(res.code, 200); assert.equal(res.body.delivery.status, 'sent'); assert.equal(submitted.p_reporter_name, 'Maria'); assert.ok(calls.indexOf('rpc/submit_night_report') < calls.indexOf('deliver'));
  }
  finally { delete require.cache[handlerPath]; [supa, settingsPath, deliveryPath].forEach((p, i) => { if (originals[i]) require.cache[p] = originals[i]; else delete require.cache[p]; }); }
});

test('saving or reopening rejects stale versions and applies optimistic update conditions', async () => {
  const supa = require.resolve('../api/_supabase'), settingsPath = require.resolve('../api/night-report-settings'), deliveryPath = require.resolve('../api/_night-report-delivery'), handlerPath = require.resolve('../api/night-report');
  const originals = [supa, settingsPath, deliveryPath].map(p => require.cache[p]);
  const id = '00000000-0000-4000-8000-000000000001';
  let row = { id, status: 'submitted', updated_at: 'version', revision: 1, items: [{ id: 'a', type: 'Task', text: 'A', checked: true, observationsRequired: false }] };
  const updates = [];
  function mock(path, exports) { require.cache[path] = { id: path, filename: path, loaded: true, exports }; }
  mock(supa, { cleanText: x => String(x ?? '').trim(), requireAssignedFeature: async () => ({ user: { id } }), parseBody: async req => req.body,
    restQuery: async (path, options) => { if (options.method === 'GET') return [row]; if (options.method === 'PATCH') { updates.push(path); return [{ ...row, ...options.body }]; } throw new Error(path); },
    sendError: (res, e) => res.status(e.statusCode || 500).json({ error: e.message }) });
  mock(settingsPath, { loadNightReportSettings: async () => ({ recipients: ['a@example.com'] }) });
  mock(deliveryPath, { deliverNightReport: async () => ({ status: 'sent' }) });
  delete require.cache[handlerPath];
  const response = () => ({ status(code) { this.code = code; return this; }, json(body) { this.body = body; return this; } });
  try {
    const handler = require(handlerPath);
    let res = response(); await handler({ method: 'PUT', query: { id }, body: { action: 'reopen', updatedAt: 'old' } }, res); assert.equal(res.code, 409); assert.equal(updates.length, 0);
    res = response(); await handler({ method: 'PUT', query: { id }, body: { action: 'reopen', updatedAt: 'version' } }, res); assert.equal(res.code, 200); assert.match(updates[0], /updated_at=eq\.version/); assert.match(updates[0], /status=eq\.submitted/);
    row = { ...row, status: 'open' }; res = response(); await handler({ method: 'PUT', query: { id }, body: { action: 'save', updatedAt: 'version', reportDate: '2026-11-26', items: [{ id: 'a', checked: true, observations: 'Done' }] } }, res); assert.equal(res.code, 200); assert.equal(res.body.report.report_date, '2026-11-26');
  } finally { delete require.cache[handlerPath]; [supa, settingsPath, deliveryPath].forEach((p, i) => { if (originals[i]) require.cache[p] = originals[i]; else delete require.cache[p]; }); }
});

test('night report access fails closed when no assigned profile exists', async () => {
  const oldFetch = global.fetch, oldEnv = { ...process.env };
  Object.assign(process.env, { SUPABASE_URL: 'https://example.invalid', SUPABASE_ANON_KEY: 'anon', SUPABASE_SERVICE_ROLE_KEY: 'service' });
  try {
    global.fetch = async url => url.includes('/auth/v1/user') ? { ok: true, json: async () => ({ id: 'user-1' }) } : { ok: true, text: async () => '[]' };
    const { requireAssignedFeature } = require('../api/_supabase');
    const req = { headers: { authorization: 'Bearer token' } };
    await assert.rejects(requireAssignedFeature(req, 'app', 'night-report'), { statusCode: 403 });
    global.fetch = async url => {
      if (url.includes('/auth/v1/user')) return { ok: true, json: async () => ({ id: 'user-1' }) };
      const rows = url.includes('user_profile_assignments') ? [{ profile_id: 'p1' }] : [{ id: 'p1', name: 'Staff', app_features: ['night-report'], settings_features: [] }];
      return { ok: true, text: async () => JSON.stringify(rows) };
    };
    await requireAssignedFeature(req, 'app', 'night-report');
    await assert.rejects(requireAssignedFeature(req, 'settings', 'night-report'), { statusCode: 403 });
    global.fetch = async url => { if (url.includes('/auth/v1/user')) return { ok: true, json: async () => ({ id: 'user-1' }) }; throw new Error('database unavailable'); };
    await assert.rejects(requireAssignedFeature(req, 'app', 'night-report'));
  } finally { global.fetch = oldFetch; process.env = oldEnv; }
});

test('retry may reclaim an abandoned email lease without claiming a concurrent active attempt', async () => {
  const { deliverNightReport } = require('../api/_night-report-delivery');
  const paths = [];
  await deliverNightReport('report-1', 2, { restQuery: async (path) => { paths.push(path); return []; }, send: async () => ({}) });
  assert.match(decodeURIComponent(paths[0]), /status\.eq\.sending/);
  assert.match(decodeURIComponent(paths[0]), /claimed_at\.lt\./);
});
test('explicitly confirmed old uncertain deliveries can be retried without claiming recent sends', async () => {
  const { deliverNightReport } = require('../api/_night-report-delivery');
  const paths = [];
  await deliverNightReport('report-1', 2, { confirmedOldUncertain: true, restQuery: async path => { paths.push(decodeURIComponent(path)); return []; } });
  assert.match(paths[0], /status\.eq\.sending/);
  assert.match(paths[0], /claimed_at\.lt\./);
  assert.doesNotMatch(paths[0], /claimed_at\.gt\./);
});

test('an accepted email with failed status persistence is not marked as failed', async () => {
  const { deliverNightReport } = require('../api/_night-report-delivery');
  const states = [];
  const query = async (_path, options) => { states.push(options.body.status); if (options.body.status === 'sending') return [{ report_snapshot: { id: 'x', revision: 1, items: [] }, recipients: ['a@example.com'] }]; if (options.body.status === 'sent') throw new Error('database offline'); return []; };
  const result = await deliverNightReport('x', 1, { restQuery: query, send: async () => ({ id: 'sent' }) });
  assert.equal(result.status, 'uncertain'); assert.deepEqual(states, ['sending', 'sent']);
});
