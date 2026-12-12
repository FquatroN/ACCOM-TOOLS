const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const IneWorkbook = require('../ine-workbook');

test('report displays euro amounts rounded to whole euros and missing values as missing', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'), 'utf8');
  const start = source.indexOf('function renderIneReportValues() {');
  const end = source.indexOf('\nasync function exportGuestsBiIneToExcel()', start);
  const report = {openingDays:31,propertySettings:{establishmentId:'1',cae:'2',activity:'Open',category:'T',noGuestMovement:'No',seasonalOperation:'No',roomsAvailable:21,individualBeds:83,doubleBeds:4,roomsUsed:21,personnel:12},accommodation:1234.56,drinks:0,payroll:{remuneration:14614.805,charges:3049.935,other:null}};
  const output = {innerHTML:''}, status = {textContent:''};
  const context = {ineReportData:{},IneWorkbook:{reportValues:()=>report},escape:String,document:{getElementById:(id)=>id === 'guests-bi-ine-report-values' ? output : id === 'guests-bi-ine-report-status' ? status : {value:'31'}}};
  vm.createContext(context); vm.runInContext(source.slice(start,end),context); context.renderIneReportValues();
  assert.match(output.innerHTML,/Accommodation \(ex VAT\): 1[.,\s\u00a0]?235/);
  assert.match(output.innerHTML,/Remuneration: 14[.,\s\u00a0]615/);
  assert.match(output.innerHTML,/Other personnel costs: Missing/);
  assert.match(output.innerHTML,/Total \(partial\): 17[.,\s\u00a0]665/);
  assert.match(output.innerHTML,/Individual beds: 83 · Double beds: 4 · Rooms used: 21/);
  assert.doesNotMatch(output.innerHTML,/14614\.805|1234\.56/);
});

test('Excel amount cells show whole euros without changing numeric values or formulas', () => {
  const sheet = {B17:{t:'n',v:1234.56,f:'SUM(B18:B19)'}, B18:{t:'n',v:1234.56}, B19:{t:'n',v:0}, B21:{t:'s',v:'',f:'IF(COUNT(B22:B24)=3,SUM(B22:B24),"")'}, B22:{t:'n',v:14614.805}, B23:{t:'n',v:3049.935}, B10:{t:'n',v:21}};
  IneWorkbook.formatIneFinancialSheet(sheet);
  assert.equal(sheet.B18.v,1234.56); assert.equal(sheet.B22.v,14614.805); assert.equal(sheet.B18.z,'#,##0'); assert.equal(sheet.B22.z,'#,##0');
  assert.equal(sheet.B17.f,'SUM(B18:B19)'); assert.equal(sheet.B17.z,'#,##0'); assert.equal(sheet.B21.v,''); assert.equal(sheet.B10.z,undefined); assert.equal(sheet.B24,undefined);
});
