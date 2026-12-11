const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('dropping a payroll workbook selects it and clears any previous preview', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('let inePayrollPreview = null;');
  const end = source.indexOf('\nasync function confirmInePayroll()',start);
  const fields = {'ine-payroll-confirm':{hidden:false},'ine-payroll-preview-rows':{innerHTML:'old'},'ine-payroll-file-name':{textContent:''},'ine-payroll-file':{value:'old'}};
  const context = {document:{getElementById:(id)=>fields[id]},setBiSettingsStatus:()=>{}};
  vm.createContext(context); vm.runInContext(source.slice(start,end),context);
  assert.equal(typeof context.onInePayrollDrop,'function');
  const file = {name:'payroll.xlsx'}; let prevented = false;
  context.onInePayrollDrop({preventDefault:()=>{prevented=true},currentTarget:{classList:{remove:()=>{}}},dataTransfer:{files:[file]}});
  assert.equal(prevented,true); assert.equal(fields['ine-payroll-confirm'].hidden,true); assert.equal(fields['ine-payroll-preview-rows'].innerHTML,''); assert.equal(fields['ine-payroll-file-name'].textContent,'payroll.xlsx');
});

test('a dropped workbook can be previewed and replacing it clears the old preview', async () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('let inePayrollPreview = null;');
  const end = source.indexOf('\nasync function confirmInePayroll()',start);
  const fields = {'ine-payroll-confirm':{hidden:true},'ine-payroll-preview-rows':{innerHTML:''},'ine-payroll-file-name':{textContent:''},'ine-payroll-file':{value:''}};
  const grid = [[],[],[],[null,new Date(2026,9,1)],['631 + 632',29229.61],['635 + 636',6099.87],['633 + 634 + 637 + 638',null]];
  const xlsx = {read:()=>({Sheets:{Folha1:{}}}),utils:{sheet_to_json:()=>grid}};
  const context = {document:{getElementById:(id)=>fields[id]},setBiSettingsStatus:()=>{},window:{XLSX:xlsx,InePayroll:true},XLSX:xlsx,InePayroll:require('../ine-payroll'),api:async()=>({months:[]}),escape:String};
  vm.createContext(context); vm.runInContext(source.slice(start,end),context);
  context.onInePayrollDrop({preventDefault:()=>{},currentTarget:{classList:{remove:()=>{}}},dataTransfer:{files:[{name:'payroll.xlsx',arrayBuffer:async()=>new ArrayBuffer(0)}]}});
  await context.previewInePayroll();
  assert.equal(fields['ine-payroll-confirm'].hidden,false);
  assert.match(fields['ine-payroll-preview-rows'].innerHTML,/2026-10/);
  context.onInePayrollDrop({preventDefault:()=>{},currentTarget:{classList:{remove:()=>{}}},dataTransfer:{files:[{name:'wrong.txt'}]}});
  assert.equal(fields['ine-payroll-confirm'].hidden,true); assert.equal(fields['ine-payroll-preview-rows'].innerHTML,'');
});
