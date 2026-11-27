const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function extract(source, name) {
  const match = source.match(new RegExp(`function ${name}\\([^)]*\\) \\{[\\s\\S]*?\\n\\}`));
  assert.ok(match, `${name} is present`); return match[0];
}
test('daily alert follows submitted report date including reopen and day changes', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const ctx = { state: { nightReportHistory: [] }, canApp: () => true, lisbonTodayIsoClient: () => '2026-11-27' };
  vm.runInNewContext(extract(source, 'shouldShowNightReportAlert'), ctx);
  assert.equal(ctx.shouldShowNightReportAlert(), true);
  ctx.state.nightReportHistory = [{ status: 'submitted', report_date: '2026-11-26' }]; assert.equal(ctx.shouldShowNightReportAlert(), true);
  ctx.state.nightReportHistory.push({ status: 'submitted', report_date: '2026-11-27' }); assert.equal(ctx.shouldShowNightReportAlert(), false);
  ctx.state.nightReportHistory[1].status = 'open'; assert.equal(ctx.shouldShowNightReportAlert(), true);
});
test('navigation places Night Report between Groups and Reviews', () => {
  const html = fs.readFileSync('index.html', 'utf8');
  assert.ok(html.indexOf('id="nav-groups"') < html.indexOf('id="nav-night-report"'));
  assert.ok(html.indexOf('id="nav-night-report"') < html.indexOf('id="nav-reviews"'));
});

test('settings order groups tasks while preserving each group order', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const ctx = {};
  vm.runInNewContext(extract(source, 'orderNightReportItems'), ctx);
  const items = [{ id: 'c', type: 'Check' }, { id: 'a', type: 'Task' }, { id: 'o', type: 'Other' }, { id: 'b', type: 'Task' }];
  assert.deepEqual(Array.from(ctx.orderNightReportItems(items), x => x.id), ['a', 'b', 'c', 'o']);
});

test('profile editor saves both Night Report permissions', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const ctx = { els: { profilesBody: { querySelector: selector => selector.includes('data-profile-name') ? { value: 'Staff' } : { checked: selector.includes('data-profile-app-night-report=') || selector.includes('data-profile-settings-night-report=') } } }, clean: x => String(x || '').trim() };
  vm.runInNewContext(extract(source, 'collectProfilePayload'), ctx);
  const payload = ctx.collectProfilePayload('p1');
  assert.ok(payload.appFeatures.includes('night-report')); assert.ok(payload.settingsFeatures.includes('night-report'));
});

test('editor becomes non-interactive during report save and is restored afterwards', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const elements = Object.fromEntries(['night-report-editor', 'night-report-new', 'night-report-save', 'night-report-submit', 'night-report-reopen', 'night-report-retry'].map(id => [id, {}]));
  const ctx = { document: { getElementById: id => elements[id] }, state: {} };
  vm.runInNewContext(extract(source, 'setNightReportBusy'), ctx);
  ctx.setNightReportBusy(true); assert.equal(elements['night-report-editor'].inert, true); assert.equal(elements['night-report-save'].disabled, true);
  ctx.setNightReportBusy(false); assert.equal(elements['night-report-editor'].inert, false); assert.equal(elements['night-report-save'].disabled, false);
});

test('report editor groups tasks into task, done and observations columns', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const elements = Object.fromEntries(['night-report-editor', 'night-report-history', 'night-report-new', 'night-report-save', 'night-report-submit'].map(id => [id, {}]));
  const ctx = { document: { getElementById: id => elements[id] }, state: { nightReportOpen: { report_date: '2026-11-27', items: [{ type: 'Task', text: 'Check doors', checked: false, observations: '', observationsRequired: true }] }, nightReportHistory: [] }, escape: x => String(x ?? ''), formatDateTimeShort: x => x };
  vm.runInNewContext(extract(source, 'renderNightReport'), ctx); ctx.renderNightReport();
  const html = elements['night-report-editor'].innerHTML;
  assert.match(html, /<th[^>]*>Task<\/th>/); assert.match(html, /<th[^>]*>Done<\/th>/); assert.match(html, /<th[^>]*>Observations<\/th>/);
  assert.match(html, /data-night-answer="checked"/); assert.match(html, /data-night-answer="observations"/); assert.match(html, /id="night-report-date"/);
});

test('creating a report makes a POST without prompting for a date', async () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const declaration = source.match(/async function nightReportAction\(action\) \{[\s\S]*?\n\}/);
  assert.ok(declaration);
  const calls = [];
  const ctx = { state: { nightReportBusy: false, nightReportOpen: null }, document: { getElementById: () => ({}) }, window: { prompt: () => { throw new Error('must not prompt'); } }, setNightReportBusy() {}, api: async (path, options) => { calls.push({ path, options }); return {}; }, loadNightReport: async () => true };
  vm.runInNewContext(declaration[0], ctx); await ctx.nightReportAction('create');
  assert.equal(calls.length, 1); assert.equal(calls[0].path, '/api/night-report'); assert.equal(calls[0].options.method, 'POST');
  assert.equal(calls[0].options.body, undefined);
});

test('report history opens on the main screen without changing the current draft', () => {
  const html = fs.readFileSync('index.html', 'utf8');
  assert.ok(html.indexOf('id="night-report-history-button"') > html.indexOf('id="night-report-new"'));
  assert.match(html, /id="night-report-history-panel"[^>]*hidden/);
  assert.doesNotMatch(html, /id="night-report-history-modal"/);
  const source = fs.readFileSync('app-main.js', 'utf8');
  const elements = { 'night-report-history-panel': { hidden: true }, 'night-report-editor-panel': { hidden: false } };
  const draft = { id: 'draft-1', items: [{ observations: 'keep this' }] };
  const ctx = { document: { getElementById: id => elements[id] }, state: { nightReportOpen: draft } };
  vm.runInNewContext(extract(source, 'setNightReportHistoryOpen'), ctx);
  ctx.setNightReportHistoryOpen(true); assert.equal(elements['night-report-history-panel'].hidden, false); assert.equal(elements['night-report-editor-panel'].hidden, true);
  ctx.setNightReportHistoryOpen(false); assert.equal(elements['night-report-history-panel'].hidden, true); assert.equal(ctx.state.nightReportOpen, draft);
});

test('report editor offers a name next to its date', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const elements = Object.fromEntries(['night-report-editor', 'night-report-history', 'night-report-new', 'night-report-save', 'night-report-submit'].map(id => [id, {}]));
  const ctx = { document: { getElementById: id => elements[id] }, state: { nightReportOpen: { report_date: '2026-11-27', reporter_name: 'Maria', items: [] }, nightReportHistory: [] }, escape: x => String(x ?? ''), formatDateTimeShort: x => x };
  vm.runInNewContext(extract(source, 'renderNightReport'), ctx); ctx.renderNightReport();
  assert.match(elements['night-report-editor'].innerHTML, /id="night-report-name"[^>]*value="Maria"/);
});

test('report detail shows grouped task tables with name, completion and observations', () => {
  const source = fs.readFileSync('app-main.js', 'utf8');
  const ctx = { escape: x => String(x ?? '').replaceAll('<', '&lt;') };
  vm.runInNewContext(extract(source, 'nightReportDetailMarkup'), ctx);
  const html = ctx.nightReportDetailMarkup({ report_date: '2026-11-27', reporter_name: 'Maria', items: [{ type: 'Task', text: 'Doors', checked: true, observations: 'Done' }] });
  assert.match(html, /Maria/); assert.match(html, /<table/); assert.match(html, /<th[^>]*>Task<\/th>/); assert.match(html, /<th[^>]*>Done<\/th>/); assert.match(html, /<th[^>]*>Observations<\/th>/); assert.match(html, /Doors/); assert.match(html, /Done/);
});
