const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function setup(scope) {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('function currentCashDraft(');
  const end = source.indexOf('\nfunction onCashFilterInput(', start);
  const draft = { id: 'one', justification: '', denominations: {} };
  const state = { cashDraft: null, cashOpenDraft: null, cashEditDraft: null, cashSettings: {} };
  state[{ new: 'cashDraft', open: 'cashOpenDraft', edit: 'cashEditDraft' }[scope]] = draft;
  let renders = 0;
  const context = {
    state,
    document: { querySelectorAll: () => [] },
    clean: (value) => String(value ?? '').trim(),
    clone: structuredClone,
    emptyCashDraft: () => ({}),
    normalizeCashRecordClient: (value) => ({ ...value, justification: value.justification.trim() }),
    renderCash: () => { renders += 1; },
  };
  vm.createContext(context);
  vm.runInContext(source.slice(start, end), context);
  return { context, draft: () => context.currentCashDraft(scope), renders: () => renders };
}

test('typing keeps the alternate layout in sync without changing another record', () => {
  const app = setup('open');
  const mirror = { dataset: { scope: 'open', id: 'one' }, value: '' };
  const other = { dataset: { scope: 'open', id: 'two' }, value: 'unchanged' };
  app.context.document.querySelectorAll = () => [mirror, other];
  app.context.onCashTableInput({ target: { dataset: { scope: 'open', cashField: 'justification', id: 'one' }, value: 'cash difference ' } });
  assert.equal(mirror.value, 'cash difference ');
  assert.equal(other.value, 'unchanged');
});

for (const scope of ['new', 'open', 'edit']) {
  test(`typing a space in ${scope} justification keeps it without rebuilding the screen`, () => {
    const app = setup(scope);
    app.context.onCashTableInput({ target: { dataset: { scope, cashField: 'justification', id: 'one' }, value: 'Cash difference ' } });
    assert.equal(app.draft().justification, 'Cash difference ');
    assert.equal(app.renders(), 0);
    app.context.onCashTableInput({ target: { dataset: { scope, cashField: 'justification', id: 'one' }, value: 'Cash difference explained' } });
    assert.equal(app.draft().justification, 'Cash difference explained');
    assert.equal(app.renders(), 0);
  });
}
