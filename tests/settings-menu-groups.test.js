const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('settings navigation puts each existing option in its intended area', () => {
  const html = fs.readFileSync('index.html', 'utf8');
  const expected = {
    app: ['communications', 'guests', 'cash', 'laundry', 'bakery', 'shopping', 'hours', 'services', 'groups', 'night-report', 'reviews', 'maintenance'],
    backoffice: ['financial-docs', 'import-data', 'financial-reconciliation'],
    bi: ['bi-settings'],
    settings: ['admin-users', 'general'],
  };
  for (const [group, items] of Object.entries(expected)) {
    const match = html.match(new RegExp(`<section[^>]*data-settings-group="${group}"[^>]*>([\\s\\S]*?)</section>`));
    assert.ok(match, `missing ${group} group`);
    const actual = [...match[1].matchAll(/id="settings-menu-([^"]+)"/g)].map(x => x[1]);
    assert.deepEqual(actual, items);
  }
});

test('empty settings groups hide and become visible again when access changes', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const match = source.match(/function updateSettingsGroupVisibility\([^)]*\) \{[\s\S]*?\n\}/);
  assert.ok(match, 'group visibility function exists');
  const buttons = [{ hidden: true }, { hidden: true }];
  const group = { hidden: false, querySelectorAll: () => buttons };
  const context = { document: { querySelectorAll: () => [group] } };
  vm.runInNewContext(match[0], context);
  context.updateSettingsGroupVisibility();
  assert.equal(group.hidden, true);
  buttons[1].hidden = false;
  context.updateSettingsGroupVisibility();
  assert.equal(group.hidden, false);
  buttons[1].hidden = true;
  context.updateSettingsGroupVisibility();
  assert.equal(group.hidden, true);
});
