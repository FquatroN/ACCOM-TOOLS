const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('changing search reloads database results and rejects stale responses', async () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('let communicationsRequestSequence'), end = source.indexOf('\nfunction setLostFoundStatus',start);
  const requests = [], fields = {search:{value:'old'},showActive:{checked:false},statusFilter:{value:''},categoryFilter:{value:''},fromDate:{value:''},toDate:{value:''},communicationsLoadMore:{hidden:true,disabled:false},count:{textContent:''}};
  const context = {state:{entries:[],sort:{key:'date',dir:'desc'}},els:fields,api:(url)=>new Promise((resolve)=>requests.push({url,resolve})),clean:(x)=>String(x??'').trim(),normalizeDate:(x)=>x,normalizeTime:(x)=>x,normalizeStatusUi:(x)=>x,normalizeCategory:(x)=>x,setDbStatus:()=>{},showToast:()=>{},render:()=>{},URLSearchParams,console};
  vm.createContext(context); vm.runInContext(source.slice(start,end),context);
  const old = context.loadEntries({silent:true}); fields.search.value='new'; const latest=context.loadEntries({silent:true});
  requests[1].resolve({rows:[{id:'new'}],hasMore:false}); await latest;
  requests[0].resolve({rows:[{id:'old'}],hasMore:false}); await old;
  assert.equal(context.state.entries[0].id,'new'); assert.match(requests[1].url,/q=new/);
});

test('a failed Load more keeps the existing page and remains retryable', async () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('let communicationsRequestSequence'), end = source.indexOf('\nfunction setLostFoundStatus',start);
  const fields = {search:{value:''},showActive:{checked:false},statusFilter:{value:''},categoryFilter:{value:''},fromDate:{value:''},toDate:{value:''},communicationsLoadMore:{hidden:false,disabled:false}};
  const context = {state:{entries:[{id:'one'}],communicationsHasMore:true,sort:{key:'date',dir:'desc'}},els:fields,api:async()=>{throw new Error('offline')},clean:(x)=>String(x??'').trim(),setDbStatus:()=>{},showToast:()=>{},render:()=>{},URLSearchParams};
  vm.createContext(context);vm.runInContext(source.slice(start,end),context);
  await context.loadEntries({silent:true,append:true});
  assert.equal(context.state.entries.length,1); assert.equal(context.state.communicationsHasMore,true); assert.equal(fields.communicationsLoadMore.hidden,false);
});

test('changing filters immediately marks the current results as pending', () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('let communicationsRequestSequence'), end = source.indexOf('\nfunction setLostFoundStatus',start);
  const context = {state:{editingId:null},setDbStatus:()=>{},clearTimeout:()=>{},setTimeout:()=>1};
  vm.createContext(context);vm.runInContext(source.slice(start,end),context);
  context.onCommunicationsFilterChange(true);
  assert.equal(context.state.communicationsSearchPending,true);
});

test('Load more appends a second page and keeps the selected criteria', async () => {
  const source = fs.readFileSync(require.resolve('../app-main.js'),'utf8');
  const start = source.indexOf('let communicationsRequestSequence'), end = source.indexOf('\nfunction setLostFoundStatus',start);
  const fields = {search:{value:'older'},showActive:{checked:true},statusFilter:{value:'Open'},categoryFilter:{value:''},fromDate:{value:''},toDate:{value:''},communicationsLoadMore:{hidden:false,disabled:false}};
  let url;
  const context = {state:{entries:[{id:'one'}],communicationsHasMore:true,sort:{key:'date',dir:'desc'}},els:fields,api:async(value)=>{url=value;return {rows:[{id:'two'}],hasMore:false}},clean:(x)=>String(x??'').trim(),normalizeDate:(x)=>x,normalizeTime:(x)=>x,normalizeStatusUi:(x)=>x,normalizeCategory:(x)=>x,setDbStatus:()=>{},showToast:()=>{},render:()=>{},URLSearchParams};
  vm.createContext(context);vm.runInContext(source.slice(start,end),context);
  await context.loadEntries({silent:true,append:true});
  assert.equal(context.state.entries.length,2);assert.equal(context.state.entries[1].id,'two');assert.match(url,/q=older/);assert.match(url,/offset=1/);assert.equal(fields.communicationsLoadMore.hidden,true);
});
