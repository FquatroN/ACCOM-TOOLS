const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const {buildBankReconciliationWorkbook} = require('../bank-reconciliation-workbook');

class Workbook {
  constructor(){this.sheets=[];}
  addWorksheet(name, options){const sheet = new Sheet(name,options); this.sheets.push(sheet); return sheet;}
}
class Sheet {
  constructor(name,options){this.name=name;this.options=options;this.rows=[];}
  addRow(values){const row={values,cells:values.map(value => ({value})),getCell(n){return this.cells[n-1];},eachCell(fn){this.cells.forEach(fn);}};this.rows.push(row);return row;}
}

test('workbook keeps bank amounts numeric and aligns multiple matched items', () => {
  const wb = buildBankReconciliationWorkbook({Workbook},'CGD Extrato',[
    {key:'data',label:'Data',type:'date'}, {key:'montante',label:'Montante',type:'money'},
  ],[{data:'2026-01-03',montante:-12.5,reconciliationId:'r1',reconciliationStatus:'complete',matches:[
    {source:'Financial Documents',date:'2026-01-01',description:'Invoice',amount:0},
    {source:'FDM Accounts',date:'',description:'Booking',amount:12.5},
  ]},{data:'2026-01-04',montante:0,matches:[]}]);
  const sheet=wb.sheets[0], row=sheet.rows[1];
  assert.deepEqual(sheet.rows[0].values,['Data','Montante','Reconciliation','Rec. Source','Rec. Date','Rec. Description','Rec. Amount']);
  assert.equal(row.values[1],-12.5); assert.equal(row.values[2],'Complete');
  assert.equal(row.values[3],'Financial Documents\nFDM Accounts');
  assert.equal(row.values[4],'2026-01-01\n'); assert.equal(row.values[5],'Invoice\nBooking'); assert.equal(row.values[6],'0.00\n12.50');
  assert.equal(row.getCell(4).alignment.wrapText,true); assert.ok(row.height >= 30);
  assert.equal(sheet.rows[2].values[1],0); assert.equal(sheet.rows[2].values[3],'');
});

test('export does not download if the selected filters change during loading', async () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start=source.indexOf('async function exportBankAccountsReconciliation(');
  assert.notEqual(start,-1);
  const end=source.indexOf('\nfunction ',start);
  let url='/api/bank-accounts?source=cgd-extrato'; let resolve;
  const pending=new Promise(r => {resolve=r;}); const downloads=[];
  const state={currentView:'bank-accounts',bankAccountsSource:'cgd-extrato'};
  const action=new Function('state','els','canAppBankAccounts','canAppFinancialReconciliation','buildBankAccountsRowsUrl','loadBankReconciliationExcelJs','api','bankAccountsSourceConfig','BankReconciliationWorkbook','downloadBankReconciliationWorkbook','setBankAccountsStatus','showToast','URLSearchParams',
    `${source.slice(start,end)}\nreturn exportBankAccountsReconciliation;`)(state,{},()=>true,()=>true,()=>url,async()=>({}),()=>pending,()=>({label:'CGD',columns:[]}),{buildBankReconciliationWorkbook:()=>({xlsx:{writeBuffer:async()=>new Uint8Array()}})},(...args)=>downloads.push(args),()=>{},()=>{},URLSearchParams);
  const running=action(); await Promise.resolve(); url='/api/bank-accounts?source=cgd-extrato&direction=debit';
  resolve({source:'cgd-extrato',rows:[],truncated:false}); await running;
  assert.deepEqual(downloads,[]);
});

test('users without reconciliation access receive a clear export error', async () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start=source.indexOf('async function exportBankAccountsReconciliation('), end=source.indexOf('\nfunction ',start);
  const messages=[];
  const action=new Function('state','canAppBankAccounts','canAppFinancialReconciliation','showToast',`${source.slice(start,end)}\nreturn exportBankAccountsReconciliation;`)({},()=>true,()=>false,(...args)=>messages.push(args));
  await action();
  assert.match(messages[0][0],/reconciliation access/i);
});

test('successful export downloads the matching source and warns when capped', async () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start=source.indexOf('async function exportBankAccountsReconciliation('), end=source.indexOf('\nfunction ',start);
  const state={currentView:'bank-accounts',bankAccountsSource:'cgd-extrato'};
  const downloads=[], statuses=[];
  const action=new Function('state','els','canAppBankAccounts','canAppFinancialReconciliation','buildBankAccountsRowsUrl','loadBankReconciliationExcelJs','api','bankAccountsSourceConfig','BankReconciliationWorkbook','downloadBankReconciliationWorkbook','setBankAccountsStatus','showToast',`${source.slice(start,end)}\nreturn exportBankAccountsReconciliation;`)(
    state,{},()=>true,()=>true,()=>'/api/bank-accounts?source=cgd-extrato',async()=>({}),async (url)=>{assert.match(url,/export=reconciliation/);return {source:'cgd-extrato',rows:[{id:'one'}],truncated:true};},
    ()=>({label:'CGD',columns:[]}),{buildBankReconciliationWorkbook:()=>({xlsx:{writeBuffer:async()=>new Uint8Array([1])}})},(...args)=>downloads.push(args),(...args)=>statuses.push(args),()=>{},
  );
  await action();
  assert.equal(downloads.length,1); assert.match(downloads[0][1],/\.xlsx$/); assert.match(statuses.at(-1)[0],/2,000.*more records/i);
});

test('long match descriptions remain aligned with their source and amount', () => {
  const wb=buildBankReconciliationWorkbook({Workbook},'CGD',[],[{reconciliationId:'r',matches:[
    {source:'Financial Documents',date:'2026-01-01',description:'This description is sufficiently long that it needs multiple lines to fit in the reconciliation description column',amount:10},
    {source:'FDM Accounts',date:'2026-01-02',description:'Second',amount:20},
  ]}]);
  const row=wb.sheets[0].rows[1], sources=row.values[1].split('\n'), dates=row.values[2].split('\n'), descriptions=row.values[3].split('\n'), amounts=row.values[4].split('\n');
  const second=descriptions.indexOf('Second');
  assert.ok(second>1); assert.equal(sources[second],'FDM Accounts'); assert.equal(dates[second],'2026-01-02'); assert.equal(amounts[second],'20.00');
  assert.equal(sources.length,descriptions.length); assert.ok(row.height >= descriptions.length*15);
});

test('many reconciliation lines also appear in a readable detail sheet', () => {
  const matches=Array.from({length:30},(_,i)=>({source:'FDM Accounts',date:'2026-01-01',description:`Item ${i}`,amount:i}));
  const wb=buildBankReconciliationWorkbook({Workbook},'CGD',[{key:'montante',label:'Amount',type:'money'}],[{montante:1,reconciliationId:'r',matches}]);
  const detail=wb.sheets.find(sheet=>sheet.name==='Reconciliation details');
  assert.ok(detail); assert.equal(detail.rows.length,31); assert.equal(detail.rows[30].values.at(-1),29);
});
