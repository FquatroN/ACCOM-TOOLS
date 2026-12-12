const test = require('node:test');
const assert = require('node:assert/strict');
const { buildIneWorkbookData } = require('../ine-workbook');
test('builds two numeric sheets and guards missing totals', () => {
  const sheets = buildIneWorkbookData({month:'2026-10',ha:'H',openingDays:31,propertySettings:{roomsAvailable:21},accommodation:100,drinks:10,payroll:{remuneration:14614.805,charges:3049.935,other:null}}, {summaryRows:[],detailRows:[{rowLabel:'Spain',guestsEntered:2,guestsSlept:1,nights:3}]});
  assert.deepEqual(Object.keys(sheets),['Paises','reditos e remun']);
  assert.equal(sheets['reditos e remun'][17][1],100);
  assert.equal(sheets['reditos e remun'][21][1],14614.805);
  assert.equal(sheets['reditos e remun'][23][1],null);
  assert.match(sheets['reditos e remun'][20][1].f,/COUNT/);
  assert.equal(sheets['reditos e remun'][20][1].v,17664.74);
  assert.match(sheets['reditos e remun'][20][1].f,/COUNT\(B22:B24\)>0/);
  assert.equal(sheets['reditos e remun'][20][0].v,'Total (parcial)');
  assert.match(sheets['reditos e remun'][20][0].f,/COUNT\(B22:B24\)/);
  assert.equal(sheets.Paises[3][1],2);
});
test('all missing payroll values leave the total blank while explicit zero yields zero', () => {
  const report = {month:'2026-10',ha:'H',openingDays:31,propertySettings:{},accommodation:100,drinks:0,payroll:{remuneration:null,charges:null,other:null}};
  let sheet = buildIneWorkbookData(report,{summaryRows:[],detailRows:[]})['reditos e remun'];
  assert.equal(sheet[20][1].v,'');
  report.payroll.other = 0;
  sheet = buildIneWorkbookData(report,{summaryRows:[],detailRows:[]})['reditos e remun'];
  assert.equal(sheet[20][1].v,0);
});
test('places report fields and country groups like the supplied workbook', () => {
  const sheets = buildIneWorkbookData({month:'2026-10',ha:'H',openingDays:31,propertySettings:{establishmentId:'5084598930001',cae:'55204',roomsAvailable:'21',individualBeds:'83',roomsUsed:'21',personnel:'12'},accommodation:100,drinks:0,payroll:{remuneration:0,charges:0,other:0}}, {summaryRows:[{rowLabel:'Portuguese',guestsEntered:1},{rowLabel:'Foreign',guestsEntered:2}],detailRows:[{rowLabel:'Spain',guestsEntered:3}]});
  const sheet = sheets['reditos e remun'];
  assert.equal(sheet[0][0],'5084598930001'); assert.equal(sheet[1][1],55204); assert.equal(sheet[5][1],31);
  assert.equal(sheet[9][1],21); assert.equal(sheet[10][1],83); assert.equal(sheet[14][1],12);
  assert.equal(sheet[16][1].v,100); assert.equal(sheet[20][1].v,0);
  assert.equal(sheets.Paises[4][0],'Paises'); assert.equal(sheets.Paises[5][0],'Spain');
});

test('double beds follow individual beds without shifting revenue formulas', () => {
  const report = {month:'2026-10',ha:'H',openingDays:31,propertySettings:{individualBeds:83,doubleBeds:4,roomsUsed:21},accommodation:100,drinks:0,payroll:{remuneration:0,charges:0,other:0}};
  const sheet = buildIneWorkbookData(report,{summaryRows:[],detailRows:[]})['reditos e remun'];
  assert.equal(sheet[10][1],83);
  assert.equal(sheet[11][1],4);
  assert.equal(sheet[12][1],21);
  assert.match(sheet[16][1].f,/B18:B19/);
});
