const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

const source = fs.readFileSync('app-main.js', 'utf8');
const match = source.match(/function findNearbyGuestCopySource\(rows, index\) \{[\s\S]*?\n\}/);
assert.ok(match);
const context = { clean: value => String(value ?? '').trim() };
vm.runInNewContext(match[0], context);
const find = context.findNearbyGuestCopySource;

test('copy source is the nearest row below even when a date exists above', () => {
  const rows = [{ checkOut: '2026-11-01' }, {}, {}, { checkOut: '2026-11-04' }, { checkOut: '2026-11-05' }];
  assert.equal(find(rows, 1), rows[3]);
});
test('copy source is absent when there is no checkout below', () => {
  const rows = [{ checkOut: '2026-11-01' }, {}, {}];
  assert.equal(find(rows, 1), null);
  assert.equal(find(rows, 2), null);
});
