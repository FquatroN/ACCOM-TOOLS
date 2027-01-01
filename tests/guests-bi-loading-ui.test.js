const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('silent Guests BI loads display progress and report failures', async () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('let guestsBiRequestSequence = 0;');
  const end = source.indexOf('\nasync function ensureGuestsBiData()', start);
  assert.ok(start >= 0 && end > start);
  let rejectRequest;
  const messages = [];
  const context = {
    state: { guestsBiTab: 'nationalities' },
    normalizeGuestsBiTab: (tab) => tab,
    api: () => new Promise((_resolve, reject) => { rejectRequest = reject; }),
    buildGuestsBiUrlClient: () => '/api/guests-bi',
    setGuestsBiStatus: (message, tone) => messages.push({ message, tone }),
    defaultGuestsBiPreviousMonthNumber: () => '12',
    defaultGuestsBiPreviousMonth: () => '2026-12',
    renderGuestsBi: () => {},
  };
  vm.runInNewContext(source.slice(start, end), context);
  const request = context.loadGuestsBiData({ silent: true });
  assert.match(messages.at(-1)?.message || '', /loading/i);
  rejectRequest(new Error('Connection failed'));
  await request;
  assert.match(messages.at(-1)?.message || '', /connection failed/i);
  assert.equal(messages.at(-1)?.tone, 'error');
});
