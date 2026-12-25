const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const {sanitizeCgdCartaoCreditoImportRow} = require('../api/_import-data');

test('server uses the transaction date when the value date is blank', () => {
  const row=sanitizeCgdCartaoCreditoImportRow({data:'2026-12-07',dataValor:'',descricao:'Purchase',debito:'1.234,56',credito:'0,00'});
  assert.equal(row.data,'2026-12-07');assert.equal(row.data_valor,'2026-12-07');
  assert.equal(row.debito,1234.56);assert.equal(row.credito,0);
});

test('server preserves a different explicit value date and existing duplicate key', () => {
  const base={data:'2026-12-07',descricao:'Refund',debito:0,credito:25};
  const explicit=sanitizeCgdCartaoCreditoImportRow({...base,dataValor:'2026-12-10'});
  const fallback=sanitizeCgdCartaoCreditoImportRow(base);
  assert.equal(explicit.data_valor,'2026-12-10');assert.equal(fallback.data_valor,'2026-12-07');
  assert.equal(explicit.row_key,fallback.row_key);
});

test('PDF preview keeps a movement with a missing value date', () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start=source.indexOf('function buildImportDataPreviewRowCgdCartaoCreditoFromObject(');
  const end=source.indexOf('\nfunction findImportDataCgdHeaderIndex(',start);
  const c={clean:v=>String(v??'').trim(),normalizeImportDataNumericText:v=>String(v).replace(',','.'),normalizeImportDataMoneyClient:v=>Number(String(v).replace(',','.')),importDataValidationMessage:(_type,row)=>row.dataValorRaw?'Ready':'Missing'};
  vm.createContext(c);vm.runInContext(source.slice(start,end),c);
  const row=c.buildImportDataPreviewRowCgdCartaoCreditoFromObject({data:'2026-12-07',dataValor:null,descricao:'Purchase',debito:'23,17',credito:'0,00'},1);
  assert.equal(row.dataValorRaw,'2026-12-07');assert.equal(row.valor,-23.17);assert.equal(row.validation,'Ready');
});

test('PDF preview reports incomplete extracted transactions instead of silently dropping them', async () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start=source.indexOf('async function parseImportDataPdfFile(');
  const end=source.indexOf('\nasync function parseImportDataFile(',start);
  const c={state:{importDataType:'cgd-cartao-credito'},normalizeImportDataTypeClient:v=>v,clean:v=>String(v??'').trim(),
    fileToUploadPayload:async()=>({}),api:async()=>({rows:[{data:'2026-12-07',descricao:'Valid',debito:5},{data:'2026-12-07',descricao:'Missing amount'}]}),
    buildImportDataPreviewRowCgdCartaoCreditoFromObject:r=>({dataRaw:r.data,dataValorRaw:r.data,descricao:r.descricao,debito:r.debito??'',credito:'',validation:r.debito==null?'Débito or Crédito is required.':'Ready'}),
  };
  vm.createContext(c);vm.runInContext(source.slice(start,end),c);
  await assert.rejects(c.parseImportDataPdfFile({}),/incomplete|invalid/i);
});

test('malformed debit amounts do not become zero in the PDF preview', () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const fn = (start,end) => source.slice(source.indexOf(start),source.indexOf(end,source.indexOf(start)));
  const code=fn('function importDataCgdCartaoCreditoValidationMessage(', '\nfunction importDataValidationMessage(')
    + fn('function compactImportDataNumericText(', '\nfunction normalizeImportDataIntegerClient(')
    + fn('function buildImportDataPreviewRowCgdCartaoCreditoFromObject(', '\nfunction findImportDataCgdHeaderIndex(');
  const c={clean:v=>String(v??'').trim(),importDataValidationMessage:(_type,row)=>c.importDataCgdCartaoCreditoValidationMessage(row)};
  vm.createContext(c);vm.runInContext(code,c);
  const result=c.buildImportDataPreviewRowCgdCartaoCreditoFromObject({data:'2026-12-07',descricao:'Purchase',debito:'not an amount',credito:0},1);
  assert.match(result.validation,/invalid/i);
});

test('account and card preview keep value dates and Portuguese-format debits and credits', () => {
  const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const fn=(start,end)=>source.slice(source.indexOf(start),source.indexOf(end,source.indexOf(start)));
  const code=fn('function importDataCgdCartaoCreditoValidationMessage(', '\nfunction importDataValidationMessage(')
    + fn('function compactImportDataNumericText(', '\nfunction normalizeImportDataIntegerClient(')
    + fn('function buildImportDataPreviewRowCgdCartaoCreditoFromObject(', '\nfunction findImportDataCgdHeaderIndex(');
  const c={clean:v=>String(v??'').trim(),importDataValidationMessage:(_type,row)=>c.importDataCgdCartaoCreditoValidationMessage(row)};
  vm.createContext(c);vm.runInContext(code,c);
  const account=c.buildImportDataPreviewRowCgdCartaoCreditoFromObject({data:'2026-12-10',dataValor:'2026-12-11',descricao:'Transfer',debito:'0,00',credito:'2.070,94'},1);
  const card=c.buildImportDataPreviewRowCgdCartaoCreditoFromObject({data:'2026-12-07',descricao:'Purchase',debito:'1.234,56',credito:'0,00'},2);
  assert.equal(account.dataValorRaw,'2026-12-11');assert.equal(account.valor,2070.94);assert.equal(account.validation,'Ready');
  assert.equal(card.dataValorRaw,'2026-12-07');assert.equal(card.valor,-1234.56);assert.equal(card.validation,'Ready');
});

test('a supplied but invalid value date is not silently replaced', () => {
  assert.throws(()=>sanitizeCgdCartaoCreditoImportRow({data:'2026-12-07',dataValor:'invalid',descricao:'Purchase',debito:5}),/Data Valor is invalid/i);
});
