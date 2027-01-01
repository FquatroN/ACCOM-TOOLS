const test = require('node:test');
const assert = require('node:assert/strict');
const supabasePath = require.resolve('../api/_supabase');
const handlerPath = require.resolve('../api/guests-bi');

async function exercise(failAggregate = false, failBookings = false) {
  const saved = require.cache[supabasePath];
  const paths = [];
  require.cache[supabasePath] = { id: supabasePath, filename: supabasePath, loaded: true, exports: {
    requireFeature: async () => {},
    restQuery: async (path) => {
      paths.push(path);
      if (path === 'rpc/guests_bi_summary_data') {
        if (failAggregate) throw new Error('Summary unavailable');
        return { rows: [
          { check_in: '2027-01-01', nationality: 'Portugal', nationality_code: 'PRT', guest_count: 2, total_nights: 4, exempt_7_days: 0, exempt_13_year: 2 },
          { check_in: '2026-12-01', nationality: 'Spain', nationality_code: 'ESP', guest_count: 3, total_nights: 9, exempt_7_days: 0, exempt_13_year: 0 },
        ], months: ['2027-01', '2026-12'] };
      }
      if (path.startsWith('import_fdm_bookings?')) {
        if (failBookings) throw new Error('Booking data unavailable');
        return [];
      }
      if (path === 'rpc/guests_bi_ine' || path === 'rpc/guests_bi_details') return [];
      throw new Error(`Unexpected database request: ${path}`);
    },
    sendError: (res, error) => res.status(500).json({ error: error.message }),
  }};
  delete require.cache[handlerPath];
  const res = { status(code) { this.code = code; return this; }, json(data) { this.data = data; return this; }, setHeader() {} };
  try { await require(handlerPath)({ method: 'GET', query: { year: '2027', month: '01' } }, res); return {res, paths}; }
  finally { delete require.cache[handlerPath]; if (saved) require.cache[supabasePath] = saved; else delete require.cache[supabasePath]; }
}

test('Guests BI returns weighted summaries without downloading individual stays', async () => {
  const { res, paths } = await exercise();
  assert.equal(res.code, 200);
  assert.equal(res.data.totals.totalNights, 4);
  assert.equal(res.data.totals.exempt13Year, 2);
  assert.equal(res.data.nationalities.pieCharts[0].rows[0].guestCount, 2);
  assert.equal(res.data.nationalities.pivotRows.find(r => r.countryLabel === 'Spain').total, 3);
  assert.ok(!paths.some(path => path.startsWith('guest_records?')));
});

test('Guests BI reports a failed summary instead of returning empty results', async () => {
  const { res } = await exercise(true);
  assert.equal(res.code, 500);
  assert.match(res.data.error, /Summary unavailable/);
});

test('Guests BI reports booking data failures instead of showing zero bookings', async () => {
  const { res } = await exercise(false, true);
  assert.equal(res.code, 500);
  assert.match(res.data.error, /Booking data unavailable/);
});
