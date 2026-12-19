const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function setup() {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('function onRowKeydown(event)');
  const end = source.indexOf('\nfunction sortEntries(', start);
  const saves = [];
  const context = {
    state: { editingId: 'entry-1' },
    clean: (value) => String(value ?? '').trim(),
    saveNew: () => { saves.push('new'); return Promise.resolve(); },
    saveEdit: (id) => { saves.push(id); return Promise.resolve(); },
    showToast: () => {},
  };
  vm.createContext(context);
  vm.runInContext(source.slice(start, end), context);
  return { context, saves };
}

for (const scope of ['new', 'edit']) {
  test(`Enter in the ${scope} message allows a newline without saving`, () => {
    const { context, saves } = setup();
    let prevented = false;
    context.onRowKeydown({ key: 'Enter', shiftKey: false,
      target: { tagName: 'TEXTAREA', dataset: { scope, field: 'message', id: 'entry-1' } },
      preventDefault() { prevented = true; },
    });
    assert.equal(prevented, false);
    assert.deepEqual(saves, []);
  });
}

test('Enter in another new-record field still saves', () => {
  const { context, saves } = setup();
  let prevented = false;
  context.onRowKeydown({ key: 'Enter', shiftKey: false,
    target: { tagName: 'INPUT', dataset: { scope: 'new', field: 'person' } },
    preventDefault() { prevented = true; },
  });
  assert.equal(prevented, true);
  assert.deepEqual(saves, ['new']);
});
