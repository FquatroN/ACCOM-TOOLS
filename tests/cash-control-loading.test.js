const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const source = fs.readFileSync('api/cash-control.js', 'utf8');
function loadFunction(name, context) {
  const match = source.match(new RegExp(`(?:async )?function ${name}\\([^)]*\\) \\{[\\s\\S]*?\\n\\}`));
  assert.ok(match, `${name} exists`);
  vm.runInNewContext(match[0], context);
  return context[name];
}

test('cash history loads newest and older pages without splitting same-day shifts', async () => {
  const calls = [];
  const first = Array.from({length: 1000}, (_, i) => ({ id: String(2000-i).padStart(4,'0'), record_day: '2026-12-01' }));
  const older = [{ id: '0999', record_day: '2026-12-01' }, { id: '0001', record_day: '2026-11-30' }];
  const ctx = { restQuery: async path => { calls.push(path); return calls.length === 1 ? first : older; }, mapCashTableRow: x => x, sanitizeCashControlRecords: x => x };
  const rows = await loadFunction('loadCashTableRows', ctx)({});
  assert.equal(rows.length, 1002);
  assert.equal(rows[0].id, '2000');
  assert.equal(rows[1000].id, '0999');
  assert.equal(calls.length, 2);
  assert.match(calls[0], /order=record_day\.desc,id\.desc/);
  assert.match(decodeURIComponent(calls[1]), /id\.lt\.1001/);
});

test('new shift checks the database for duplicate and open shifts', async () => {
  const calls = [];
  const ctx = { restQuery: async path => { calls.push(decodeURIComponent(path)); return path.includes('record_day=') ? [{id:'existing'}] : []; } };
  const check = loadFunction('assertCashShiftCanBeCreated', ctx);
  await assert.rejects(check({day:'2026-12-01',shiftId:'morning',shiftName:'Morning'}), /already exists/i);
  assert.ok(calls.some(path => path.includes('record_day=eq.2026-12-01') && path.includes('shift_id=eq.morning')));
  ctx.restQuery = async path => path.includes('status=') ? [{id:'open'}] : [];
  await assert.rejects(check({day:'2026-12-02',shiftId:'morning',shiftName:'Morning'}), /open shift/i);
  ctx.restQuery = async () => [];
  await assert.doesNotReject(check({day:'2026-12-02',shiftId:'morning',shiftName:'Morning'}));
  ctx.restQuery = async () => { throw new Error('database unavailable'); };
  await assert.rejects(check({day:'2026-12-02',shiftId:'morning',shiftName:'Morning'}), /database unavailable/i);
});

test('cash history loading reports a failed later page instead of returning partial data', async () => {
  let count = 0;
  const first = Array.from({length: 1000}, (_, i) => ({ id: String(2000-i), record_day: '2026-12-01' }));
  const ctx = { restQuery: async () => { if (count++ === 0) return first; throw new Error('page failed'); }, mapCashTableRow: x => x, sanitizeCashControlRecords: x => x };
  await assert.rejects(loadFunction('loadCashTableRows', ctx)({}), /page failed/);
});
