const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('guest search preserves spaces while typing and searches for the complete name', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const handler = source.slice(source.indexOf('function onGuestsFilterInput('), source.indexOf('\nfunction guestAgeClient('));
  const query = source.slice(source.indexOf('function buildGuestsApiQueryClient('), source.indexOf('\nfunction applyGuestsRecordsResultClient('));
  const input = { value: 'Maria ' };
  const state = { guestsFilters: { showActive: true } };
  const els = { guestsFilterSearch: input };
  let reloads = 0;
  const context = {
    state, els, URLSearchParams,
    clean: (value) => String(value ?? '').trim(),
    renderGuests: () => { input.value = state.guestsFilters.search; },
    scheduleGuestsRowsReload: () => { reloads += 1; },
  };
  vm.createContext(context);
  vm.runInContext(handler + query, context);
  context.onGuestsFilterInput({ target: input });
  assert.equal(input.value, 'Maria ');
  input.value += 'Silva';
  context.onGuestsFilterInput({ target: input });
  assert.equal(input.value, 'Maria Silva');
  assert.equal(new URLSearchParams(context.buildGuestsApiQueryClient(state.guestsFilters)).get('search'), 'Maria Silva');
  assert.equal(reloads, 2);
});

test('guest search trims surrounding whitespace only for database requests', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const query = source.slice(source.indexOf('function buildGuestsApiQueryClient('), source.indexOf('\nfunction applyGuestsRecordsResultClient('));
  const context = { URLSearchParams, clean: (value) => String(value ?? '').trim() };
  vm.createContext(context);
  vm.runInContext(query, context);
  assert.equal(new URLSearchParams(context.buildGuestsApiQueryClient({ search: ' Maria Silva ' })).get('search'), 'Maria Silva');
});
