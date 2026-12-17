const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const handlerPath = require.resolve('../api/guests-previous-stays');
const supabasePath = require.resolve('../api/_supabase');
async function callHistory(body, options = {}) {
  const old = require.cache[supabasePath]; delete require.cache[handlerPath];
  const calls = [];
  require.cache[supabasePath] = {id:supabasePath,filename:supabasePath,loaded:true,exports:{
    parseBody:async()=>body, requireFeature:async(_req,_area,feature)=>{if(options.deny || feature !== 'guests') throw Object.assign(new Error('Forbidden'),{statusCode:403});},
    restQuery:async(...args)=>{calls.push(args);return options.result || [];},
    sendError:(res,error)=>res.status(error.statusCode || 500).json({error:error.message}),
  }};
  const res={statusCode:0,body:null,status(c){this.statusCode=c;return this;},json(v){this.body=v;return this;},setHeader(){}};
  try {await require(handlerPath)({method:'POST'},res);return {res,calls};}
  finally {delete require.cache[handlerPath];if(old)require.cache[supabasePath]=old;else delete require.cache[supabasePath];}
}
const id='11111111-1111-4111-8111-111111111111';
test('history lookup requires guest access and rejects invalid or excessive IDs',async()=>{
  const denied=await callHistory({ids:[id]},{deny:true});assert.equal(denied.res.statusCode,403);assert.equal(denied.calls.length,0);
  const invalid=await callHistory({ids:['bad']});assert.equal(invalid.res.statusCode,400);assert.equal(invalid.calls.length,0);
  const excessive=await callHistory({ids:Array.from({length:201},(_,i)=>`11111111-1111-4111-8111-${String(i).padStart(12,'0')}`)});assert.equal(excessive.res.statusCode,400);
});
test('history lookup returns only the summary for requested IDs',async()=>{
  const {res,calls}=await callHistory({ids:[id,id]},{result:[{guest_id:id,previous_stays:2,last_checkout:'2026-01-03'}]});
  assert.equal(res.statusCode,200);assert.deepEqual(res.body.history,[{guestId:id,count:2,lastCheckout:'2026-01-03'}]);
  assert.equal(calls[0][0],'rpc/guest_previous_hostel_stays');assert.deepEqual(calls[0][1].body,{p_guest_ids:[id]});
});
test('previous-stay text is shown below the guest name only when history exists',()=>{
  const source=fs.readFileSync(path.join(__dirname,'../app-main.js'),'utf8');
  const start=source.indexOf('function guestPreviousStayMarkup(');assert.ok(start>=0);
  const end=source.indexOf('\nfunction ',start+1);
  const context={state:{guestsPreviousStays:{[id]:{count:2,lastCheckout:'2026-01-03'}}},clean:v=>String(v ?? '').trim(),escape:v=>String(v),formatDateOnly:v=>v};
  vm.createContext(context);vm.runInContext(source.slice(start,end),context);
  assert.match(context.guestPreviousStayMarkup({id}),/Prev\.Stays: 2 · Last CO: 2026-01-03/);
  assert.equal(context.guestPreviousStayMarkup({id:'missing'}),'');
});
test('a late history response cannot overwrite a newer guest list',async()=>{
  const source=fs.readFileSync(path.join(__dirname,'../app-main.js'),'utf8');
  const start=source.indexOf('async function loadGuestPreviousStays(');assert.ok(start>=0);
  const end=source.indexOf('\nfunction ',start+1);
  let resolve; const pending=new Promise(r=>{resolve=r;}); let updates=0;
  const state={guestsPreviousStaysRequestToken:1,guestsPreviousStays:{}};
  const context={state,api:()=>pending,updateGuestPreviousStaysDisplay:()=>updates++,setGuestsStatus:()=>{}};
  vm.createContext(context);vm.runInContext(source.slice(start,end),context);
  const running=context.loadGuestPreviousStays([id],1);state.guestsPreviousStaysRequestToken=2;
  resolve({history:[{guestId:id,count:9,lastCheckout:'2026-01-03'}]});await running;
  assert.equal(updates,0);assert.deepEqual(state.guestsPreviousStays,{});
});
