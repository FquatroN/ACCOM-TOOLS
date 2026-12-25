const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function setup(result, scope = 'new') {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('async function saveCashDraft(');
  const end = source.indexOf('\nfunction renderCashMoneyModal(', start);
  const state = {cashRecords:[{id:'one',status:'C',name:'Older'},{id:'two',status:'O',name:'Open'}],cashSettings:{},cashEditingId:'',cashDraft:{id:'three',name:'New'},cashOpenDraft:{id:'two',name:'Updated'}};
  let status = '', renders = 0;
  const context = {state, clean:v=>String(v??'').trim(), normalizeCashRecordClient:v=>({...v}), normalizeCashSettingsClient:v=>v,
    currentCashDraft:()=>scope==='new'?state.cashDraft:state.cashOpenDraft, validateCashDraftClient:()=>'', emptyCashDraft:()=>({}),
    getOpenCashRecordClient:rows=>rows.find(x=>x.status==='O')||null, clone:structuredClone,
    api:async()=>result, renderCash:()=>renders++, renderLayout:()=>{}, setCashStatus:s=>status=s, showToast:()=>{},
  };
  vm.createContext(context);vm.runInContext(source.slice(start,end),context);
  return {context,state,status:()=>status,renders:()=>renders};
}

test('adding a returned record preserves previously loaded history', async()=>{
  const x=setup({record:{id:'three',status:'O',name:'New'}});
  await x.context.saveCashDraft('new');
  assert.deepEqual(Array.from(x.state.cashRecords,x=>x.id),['one','two','three']);
  assert.match(x.status(),/added/i);
});

test('closing a returned record replaces its row and reports email errors', async()=>{
  const x=setup({record:{id:'two',status:'C',name:'Updated'},alertEmailResult:{error:'mail offline'}},'open');
  await x.context.saveCashDraft('open','two',{closeRecord:true});
  assert.deepEqual(Array.from(x.state.cashRecords,x=>x.id),['one','two']);
  assert.equal(x.state.cashRecords[1].status,'C');
  assert.match(x.status(),/saved.*mail offline/i);
});

test('legacy full-list responses are still accepted',async()=>{
  const x=setup({rows:[{id:'legacy',status:'O'}]});
  await x.context.saveCashDraft('new');
  assert.deepEqual(Array.from(x.state.cashRecords,x=>x.id),['legacy']);
});

test('an incomplete save response preserves existing history and reports failure',async()=>{
  const x=setup({});
  await x.context.saveCashDraft('new');
  assert.deepEqual(Array.from(x.state.cashRecords,x=>x.id),['one','two']);
  assert.match(x.status(),/failed/i);
});
