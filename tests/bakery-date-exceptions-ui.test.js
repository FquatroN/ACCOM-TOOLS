const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function app() {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.lastIndexOf('function onBakeryOrderInput(');
  const end = source.indexOf('\nfunction onBakeryHistoryAction(', start);
  const state = { bakeryOpenOrder: { targetDates: ['2026-12-19'], days: [{ date: '2026-12-19', availableBeds: 10, cruzCheckins: 2 }] }, bakerySettings: { hostelCapacity: 83 } };
  const context = { state, clean: value => String(value ?? '').trim(), refreshBakeryOpenOrderDerivedState() {}, renderBakery() {} };
  vm.createContext(context);
  vm.runInContext(source.slice(start, end), context);
  return context;
}

test('editing a date retains quantities and updates the draft date list', () => {
  const c = app();
  c.onBakeryOrderInput({ target: { dataset: { bakeryIndex: '0', bakeryField: 'date' }, value: '2026-12-21' } });
  assert.equal(c.state.bakeryOpenOrder.days[0].date, '2026-12-21');
  assert.equal(c.state.bakeryOpenOrder.days[0].availableBeds, 10);
  assert.equal(c.state.bakeryOpenOrder.targetDates[0], '2026-12-21');
});

test('adding and removing a line updates the current draft', () => {
  const c = app();
  const event = (action, index = '') => ({ target: { closest: () => ({ dataset: { bakeryAction: action, bakeryIndex: index } }) } });
  c.onBakeryOrderAction(event('add-line'));
  assert.equal(c.state.bakeryOpenOrder.days.length, 2);
  assert.equal(c.state.bakeryOpenOrder.days[1].date, '');
  c.onBakeryOrderAction(event('remove-line', '0'));
  assert.equal(c.state.bakeryOpenOrder.days.length, 1);
  assert.equal(c.state.bakeryOpenOrder.days[0].date, '');
});

test('draft validation rejects missing and duplicate dates before save', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('function validateBakeryOrderDays(');
  const end = source.indexOf('\nfunction uniqueSortedShoppingValues(', start);
  const c = { state: { bakerySettings: { hostelCapacity: 83 } }, clean: v => String(v ?? '').trim(), bakeryDateLabel: v => v };
  vm.createContext(c);
  vm.runInContext(source.slice(start, end), c);
  const valid = { date: '2026-12-20', availableBeds: 0, cruzCheckins: 0 };
  assert.match(c.validateBakeryOrderDays([]), /at least one/i);
  assert.match(c.validateBakeryOrderDays([{ ...valid, date: '' }]), /valid date/i);
  assert.match(c.validateBakeryOrderDays([valid, valid]), /unique/i);
  assert.equal(c.validateBakeryOrderDays([valid]), '');
});
