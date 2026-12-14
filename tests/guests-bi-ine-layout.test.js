const test = require('node:test');
const assert = require('node:assert/strict');
const IneWorkbook = require('../ine-workbook');

test('INE worksheets give labels and section headings room without altering cells', () => {
  const countries = {A5:{t:'s',v:'Paises'}, B2:{t:'n',v:3}};
  const financial = {A9:{t:'s',v:'2.1'}, B17:{t:'n',v:1234.56,f:'SUM(B18:B19)'}};
  IneWorkbook.formatIneWorkbookSheet('Paises', countries);
  IneWorkbook.formatIneWorkbookSheet('reditos e remun', financial);
  assert.ok(countries['!cols'][0].wch >= 30);
  assert.ok(countries['!cols'][1].wch >= 35);
  assert.ok(financial['!cols'][0].wch >= 75);
  assert.ok(countries['!rows'][0].hpt > 15);
  assert.ok(financial['!rows'][8].hpt > 15);
  assert.deepEqual(countries.B2, {t:'n',v:3});
  assert.deepEqual(financial.B17, {t:'n',v:1234.56,f:'SUM(B18:B19)',z:'#,##0'});
});
