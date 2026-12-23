const test = require('node:test');
const assert = require('node:assert/strict');
const handlerPath = require.resolve('../api/bakery');
const supabasePath = require.resolve('../api/_supabase');

async function updateOrder(days, action = 'save') {
  const original = require.cache[supabasePath];
  const existing = { id: 'order-1', order_number: 1, status: 'open', order_date: '2026-12-18', target_dates: ['2026-12-19', '2026-12-20'], days: [{ date: '2026-12-19', availableBeds: 10, cruzCheckins: 2 }, { date: '2026-12-20', availableBeds: 15, cruzCheckins: 3 }] };
  let patched;
  require.cache[supabasePath] = { id: supabasePath, filename: supabasePath, loaded: true, exports: {
    parseBody: async () => ({ action, days, submittedByName: 'Test' }),
    requireFeature: async () => ({ user: { email: 'test@example.com' } }),
    restQuery: async (path, opts) => {
      if (path.startsWith('app_settings')) return [];
      if (opts.method === 'PATCH') { patched = opts.body; return [{ ...existing, ...patched }]; }
      return [existing];
    },
    sendError: (res, error) => res.status(error.statusCode || 500).json({ error: error.message }),
  }};
  delete require.cache[handlerPath];
  const res = { statusCode: 0, status(code) { this.statusCode = code; return this; }, json(value) { this.body = value; return this; } };
  try { await require(handlerPath)({ method: 'PUT', query: { id: 'order-1' } }, res); return { res, patched }; }
  finally { delete require.cache[handlerPath]; if (original) require.cache[supabasePath] = original; else delete require.cache[supabasePath]; }
}

const changed = [{ date: '2026-12-21', availableBeds: 10, cruzCheckins: 2 }, { date: '2026-12-23', availableBeds: 5, cruzCheckins: 1 }];
for (const action of ['save', 'submit']) {
  test(`${action} persists edited and added days and removes omitted days`, async () => {
    const { res, patched } = await updateOrder(changed, action);
    assert.equal(res.statusCode, 200);
    assert.deepEqual(patched.target_dates, ['2026-12-21', '2026-12-23']);
    assert.deepEqual(res.body.order.days.map(day => [day.date, day.availableBeds, day.cruzCheckins]), [['2026-12-21', 10, 2], ['2026-12-23', 5, 1]]);
    assert.match(res.body.order.generatedText, /2026-12-21, 2026-12-23/);
  });
}

for (const days of [[], [{ date: '', availableBeds: 1, cruzCheckins: 1 }], [{ date: '2026-02-30', availableBeds: 1, cruzCheckins: 1 }], [changed[0], changed[0]]]) {
  test(`invalid or duplicate dates are rejected: ${JSON.stringify(days)}`, async () => {
    const { res, patched } = await updateOrder(days);
    assert.equal(res.statusCode, 400);
    assert.equal(patched, undefined);
  });
}
