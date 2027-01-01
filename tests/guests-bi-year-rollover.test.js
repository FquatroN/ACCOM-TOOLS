const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('TMT selects the previous year in January even when it is absent from year options', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('  const years = state.guestsBiYears.length ?');
  const end = source.indexOf('\n  if (els.guestsBiMonthFilterYear)', start);
  assert.ok(start >= 0 && end > start);
  const yearSelect = {
    options: [], selected: '',
    set innerHTML(html) { this.options = [...html.matchAll(/<option value="([^"]*)"/g)].map((match) => match[1]); this.selected = this.options[0] || ''; },
    set value(value) { this.selected = this.options.includes(value) ? value : ''; },
    get value() { return this.selected; },
  };
  const context = {
    state: { guestsBiYears: [], guestsBiYear: '' },
    Date: class extends Date { constructor() { super('2027-01-02T12:00:00Z'); } },
    guestsBiFilterState: () => ({}),
    guestsBiFilterElements: (tab) => tab === 'tmt' ? { year: yearSelect } : {},
    defaultGuestsBiPreviousYear: () => '2026',
    clean: (value) => String(value || '').trim(),
    escape: (value) => String(value),
  };
  vm.runInNewContext(`{${source.slice(start, end)}}`, context);
  assert.equal(yearSelect.value, '2026');
  context.state.guestsBiYears = ['2027', '2025'];
  vm.runInNewContext(`{${source.slice(start, end)}}`, context);
  assert.equal(yearSelect.value, '2026');
  assert.deepEqual(yearSelect.options, ['2027', '2025', '2026']);
});
