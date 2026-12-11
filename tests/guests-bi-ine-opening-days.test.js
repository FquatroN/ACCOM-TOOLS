const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('opening days field displays the days in the selected month, including leap years', async () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('async function loadIneReport() {');
  const end = source.indexOf('\nfunction renderIneReportValues()', start);
  assert.ok(start >= 0 && end > start);
  const fields = {
    'guests-bi-ine-report-status': {textContent:''},
    'guests-bi-ine-report-values': {innerHTML:''},
    'guests-bi-ine-opening-days': {value:''},
  };
  let month = '2024-02';
  const context = {document:{getElementById:(id) => fields[id]}, currentGuestsBiYearMonth:() => month,
    defaultGuestsBiPreviousMonth:() => '2024-02', currentGuestsBiHa:() => '', ineReportRequest:0, ineReportData:null};
  vm.createContext(context);
  vm.runInContext(source.slice(start,end),context);
  await context.loadIneReport();
  assert.equal(String(fields['guests-bi-ine-opening-days'].value),'29');
  month = '2025-02'; await context.loadIneReport();
  assert.equal(String(fields['guests-bi-ine-opening-days'].value),'28');
  month = '2025-04'; await context.loadIneReport();
  assert.equal(String(fields['guests-bi-ine-opening-days'].value),'30');
});
