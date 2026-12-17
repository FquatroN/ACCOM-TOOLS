const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const source=fs.readFileSync(require.resolve('../app-main.js'),'utf8');
function functionText(name) {
  const start=source.indexOf(`function ${name}(`);assert.notEqual(start,-1,`${name} exists`);
  const next=source.indexOf('\nfunction ',start+1); return source.slice(start,next<0?undefined:next);
}
function contextForMeta() {
  const state={guestsBlacklist:[]};let checks=0;
  const ctx={state,clean:v=>String(v??'').trim(),normalizeGuestDocNumberClient:v=>String(v??'').trim().toUpperCase().replace(/\s+/g,''),normalizeGuestHAClient:v=>v,
    lisbonTodayIsoClient:()=>ctx.today,guestBirthdayAlertClient:()=>'',guestAgeClient:()=>'',today:'2026-06-01',
    guestBlacklistReasonClient:(guest,item)=>{checks++;return ctx.originalReason(guest,item);}};
  vm.createContext(ctx);
  vm.runInContext(`${functionText('normalizeGuestNameMatchClient')}\n${functionText('tokenizeGuestNameClient')}\n${functionText('guestBlacklistReasonClient').replace('function guestBlacklistReasonClient(', 'function originalReason(')}\nthis.originalReason=originalReason;`,ctx);
  vm.runInContext(`let guestBlacklistLookupCache; const guestMetaCache=new WeakMap();\n${functionText('guestBlacklistMatchIndexedClient')}\n${functionText('guestRowMetaClient')}`,ctx);
  return {ctx,state,getChecks:()=>checks};
}
test('indexed blacklist lookup preserves the earliest matching entry and caches unchanged guest alerts',()=>{
  const {ctx,state,getChecks}=contextForMeta();
  state.guestsBlacklist=[{name:'Alex Smith',docNumber:'OTHER',birthDate:'1990-01-01'},{name:'Other Person',docNumber:'P123',birthDate:'1980-01-01'},...Array.from({length:300},(_,i)=>({name:`Nobody ${i}`,docNumber:`X${i}`}))];
  const guest={name:'Alex Smith',docNumber:'P123',birthDate:'1990-01-01',checkIn:'2026-06-01',checkOut:'2026-06-02',ha:'H'};
  const first=ctx.guestRowMetaClient(guest); assert.equal(first.blacklistMatch.item,state.guestsBlacklist[0]);assert.equal(first.blacklistMatch.reason,'Exact Name');
  const after=getChecks();ctx.guestRowMetaClient(guest);assert.equal(getChecks(),after);assert.ok(after < 10);
  guest.name='Different';ctx.guestRowMetaClient(guest);assert.ok(getChecks()>after);
  state.guestsBlacklist=[{name:'Different',docNumber:'P123'}];assert.equal(ctx.guestRowMetaClient(guest).blacklistMatch.item,state.guestsBlacklist[0]);
});

test('cached guest metadata refreshes when the day or editable guest fields change',()=>{
  const {ctx}=contextForMeta();let calculations=0;
  ctx.guestBirthdayAlertClient=(_guest,today)=>{calculations++;return today;};
  const guest={name:'Guest',docNumber:'A1',birthDate:'1990-01-01',checkIn:'2026-06-01',checkOut:'2026-06-02',ha:'H'};
  assert.equal(ctx.guestRowMetaClient(guest).birthdayAlert,'2026-06-01');ctx.guestRowMetaClient(guest);assert.equal(calculations,1);
  ctx.today='2026-06-02';assert.equal(ctx.guestRowMetaClient(guest).birthdayAlert,'2026-06-02');assert.equal(calculations,2);
  guest.checkOut='2026-06-03';ctx.guestRowMetaClient(guest);assert.equal(calculations,3);
});

test('guest list renders only the current screen layout and rebuilds on layout change',()=>{
  let mobile=false,tableRows=0,mobileRenders=0;
  const container=()=>({innerHTML:'',appendChild(){tableRows++;}});
  const els={guestsRows:container(),guestsMobileCards:container()};
  const ctx={els,state:{guestsEditingId:''},isGuestsMobileLayout:()=>mobile,renderGuestsMobileCards:()=>mobileRenders++,document:{createElement:()=>({})},
    buildGuestsInlineRow:()=>({}),buildGuestsEditableRow:()=>({}),buildGuestsReadOnlyRow:()=>({}),findNearbyGuestCopySource:()=>null};
  vm.createContext(ctx);vm.runInContext(functionText('renderGuestsListLayout'),ctx);
  ctx.renderGuestsListLayout([{id:'one'}]);assert.equal(tableRows,2);assert.equal(mobileRenders,0);
  mobile=true;ctx.renderGuestsListLayout([{id:'one'}]);assert.equal(mobileRenders,1);assert.equal(tableRows,2);
  mobile=false;ctx.renderGuestsListLayout([{id:'one'}]);assert.equal(tableRows,4);
});

test('birthday detection handles leap days and long stays without iterating through each day',()=>{
  const ctx={clean:v=>String(v??'').trim(),lisbonTodayIsoClient:()=> '2026-03-01',Intl:{DateTimeFormat(){throw new Error('per-day formatting should not be needed');}},Date};
  vm.createContext(ctx);vm.runInContext(`${functionText('guestBirthdayAlertClient')}\n${functionText('shiftGuestIsoClient')}`,ctx);
  assert.equal(ctx.guestBirthdayAlertClient({birthDate:'2000-02-29',checkIn:'2025-12-01',checkOut:'2026-12-01'},'2026-03-01'),'');
  assert.equal(ctx.guestBirthdayAlertClient({birthDate:'2000-02-29',checkIn:'2028-02-28',checkOut:'2028-03-01'},'2028-02-28'),'Birthday Tomorrow');
  assert.equal(ctx.guestBirthdayAlertClient({birthDate:'1990-06-15',checkIn:'2026-01-01',checkOut:'2026-12-01'},'2026-03-01'),'Birthday During Stay');
});

test('indexed matching preserves blacklist order and each original match reason',()=>{
  const {ctx,state}=contextForMeta();
  state.guestsBlacklist=[{name:'Ana Maria Silva',docNumber:'ZZ 12',birthDate:'1990-02-01'},{name:'John Pérez',docNumber:'X2',birthDate:'2000-12-30'},{name:'Ana Silva',docNumber:'AA1',birthDate:'1990-02-01'}];
  const guests=[{name:'Ana Silva',docNumber:'AA1',birthDate:'1990-02-01'},{name:'John Perez',docNumber:'none',birthDate:'1980-01-01'},{name:'Other Person',docNumber:'zz12',birthDate:'1970-01-01'},{name:'Maria Torres',docNumber:'?',birthDate:'1990-02-01'},{name:'Unrelated',docNumber:'?',birthDate:'1991-01-01'}];
  for(const guest of guests){
    const expected=state.guestsBlacklist.map(item=>({item,reason:ctx.originalReason(guest,item)})).find(match=>match.reason);
    const actual=ctx.guestBlacklistMatchIndexedClient(guest);
    assert.equal(actual?.item,expected?.item);assert.equal(actual?.reason,expected?.reason);
  }
});

test('resizing across the mobile breakpoint redraws once and leaves other screens alone',()=>{
  let mobile=false,draws=0;
  const ctx={state:{currentView:'guests',guestsScreen:'list'},guestsRenderedMobileLayout:false,isGuestsMobileLayout:()=>mobile,document:{activeElement:null},clean:v=>String(v??'').trim(),renderGuests:()=>{draws++;ctx.guestsRenderedMobileLayout=mobile;}};
  vm.createContext(ctx);vm.runInContext(functionText('onGuestsViewportChange'),ctx);
  ctx.onGuestsViewportChange();assert.equal(draws,0);
  mobile=true;ctx.onGuestsViewportChange();ctx.onGuestsViewportChange();assert.equal(draws,1);
  ctx.state.guestsScreen='blacklist';mobile=false;ctx.onGuestsViewportChange();assert.equal(draws,1);
});

test('resizing preserves an unsaved quick-edit value on the new layout',()=>{
  const active={dataset:{guestsQuickInput:'checkOut',id:'guest-1'},value:'2027-01-03'};
  const next={value:'2027-01-01'};
  const ctx={state:{currentView:'guests',guestsScreen:'list'},guestsRenderedMobileLayout:false,isGuestsMobileLayout:()=>true,
    document:{activeElement:active,querySelector:()=>next},CSS:{escape:value=>value},clean:v=>String(v??'').trim(),renderGuests:()=>{}};
  vm.createContext(ctx);vm.runInContext(functionText('onGuestsViewportChange'),ctx);
  ctx.onGuestsViewportChange();assert.equal(next.value,'2027-01-03');
});

test('birthday calculation matches prior behavior across Lisbon daylight saving and leap days',()=>{
  const previousTz=process.env.TZ;process.env.TZ='Europe/Lisbon';
  try {
    const ctx={clean:v=>String(v??'').trim(),lisbonTodayIsoClient:()=> '2026-03-01',Date};vm.createContext(ctx);
    vm.runInContext(`${functionText('guestBirthdayAlertClient')}\n${functionText('shiftGuestIsoClient')}`,ctx);
    function prior(record,today){
      const {birthDate,checkIn,checkOut}=record, md=birthDate.slice(5), tomorrow=ctx.shiftGuestIsoClient(today,1);
      if(today>=checkIn&&today<=checkOut&&today.slice(5)===md)return 'Birthday Today';
      if(tomorrow>=checkIn&&tomorrow<=checkOut&&tomorrow.slice(5)===md)return 'Birthday Tomorrow';
      const cursor=new Date(`${checkIn}T00:00:00`),limit=new Date(`${checkOut}T00:00:00`);let n=0;
      while(cursor<=limit&&n<400){const day=new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Lisbon',year:'numeric',month:'2-digit',day:'2-digit'}).format(cursor);if(day!==today&&day!==tomorrow&&day.slice(5)===md)return 'Birthday During Stay';cursor.setDate(cursor.getDate()+1);n++;}return '';
    }
    for(const item of [
      {birthDate:'1990-03-29',checkIn:'2026-03-27',checkOut:'2026-04-04'},
      {birthDate:'2000-02-29',checkIn:'2028-02-27',checkOut:'2028-03-02'},
      {birthDate:'1990-10-25',checkIn:'2026-10-23',checkOut:'2026-10-30'},
      {birthDate:'1990-02-05',checkIn:'2025-01-01',checkOut:'2026-02-10'},
    ]) assert.equal(ctx.guestBirthdayAlertClient(item,'2026-03-01'),prior(item,'2026-03-01'));
  } finally {if(previousTz===undefined)delete process.env.TZ;else process.env.TZ=previousTz;}
});
