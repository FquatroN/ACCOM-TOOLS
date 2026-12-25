const test = require('node:test');
const assert = require('node:assert/strict');
const helper = require('../api/_cash-control');
const supabasePath = require.resolve('../api/_supabase');
const handlerPath = require.resolve('../api/cash-control');
const shifts = [{id:'night',name:'Night',startTime:'00:00'},{id:'morning',name:'Morning',startTime:'08:00'},{id:'afternoon',name:'Afternoon',startTime:'16:00'}];
const settings = { shifts, items: [{id:'key', name:'Key', defaultQuantity:0}], managerAlertEmails: [] };
const row = (id, day, shift, status = 'C', denominations = {}) => ({ id, record_day: day, shift_id: shift, shift_name: shift, status, name:'Ana', denominations, card_pos:0, card_fdm:0, cash_fdm:0, item_counts:{key:0}, item_justifications:{} });

async function exercise({method, data, body, id, emptyWrite = false, failLookup = false, injectOpenAfterLatest = false, compact = true, legacy = false, overrideSettings = settings}) {
  const original = require.cache[supabasePath];
  const calls = [];
  const records = data.map(x => structuredClone(x));
  require.cache[supabasePath] = {id:supabasePath,filename:supabasePath,loaded:true,exports:{
    parseBody: async () => body,
    requireFeature: async () => ({}),
    sendError: (res, error) => res.status(error.statusCode || 500).json({error:error.message}),
    restQuery: async (path, opts = {}) => {
      calls.push({path, method: opts.method || 'GET'});
      if (path.startsWith('app_settings?')) return [{id:'settings',payload:{settings:overrideSettings,records:legacy ? data.map(r=>({id:r.id,day:r.record_day,shiftId:r.shift_id,status:r.status,name:r.name,denominations:r.denominations,itemCounts:r.item_counts})) : []}}];
      if (!path.startsWith('cash_control_records')) throw new Error('Unexpected request');
      if (legacy) throw new Error('cash_control_records relation does not exist');
      if (failLookup && (opts.method || 'GET') === 'GET') throw new Error('database lookup failed');
      const params = new URLSearchParams(path.split('?')[1] || '');
      if ((opts.method || 'GET') === 'GET') {
        if (injectOpenAfterLatest && params.get('record_day') === 'eq.2026-12-24' && !params.has('shift_id')) {
          records.push(row('concurrent','2026-12-25','night','O'));
          injectOpenAfterLatest = false;
        }
        let out = records.filter(r => ['id','record_day','shift_id','status'].every(key => {
          const v = params.get(key); if (!v) return true;
          return v.startsWith('eq.') ? String(r[key]) === v.slice(3) : v.startsWith('neq.') ? String(r[key]) !== v.slice(4) : true;
        }));
        if (params.get('order')?.includes('record_day.desc')) out.sort((a,b) => b.record_day.localeCompare(a.record_day) || b.id.localeCompare(a.id));
        const n = Number(params.get('limit') || 1000);
        return structuredClone(out.slice(0,n));
      }
      if (emptyWrite) return [];
      if (opts.method === 'POST') { const saved = {...opts.body[0]}; records.push(saved); return [saved]; }
      if (opts.method === 'PATCH') { const i=records.findIndex(x=>x.id===id); if(i<0) return []; records[i]={...records[i],...opts.body}; return [structuredClone(records[i])]; }
      throw new Error('Unexpected method');
    },
  }};
  delete require.cache[handlerPath];
  const res={statusCode:0,status(n){this.statusCode=n;return this;},json(v){this.body=v;return this;}};
  try {await require(handlerPath)({method,query:{id,compact:compact?'1':undefined},body},res);return {res,calls,records};}
  finally {delete require.cache[handlerPath]; if(original) require.cache[supabasePath]=original;else delete require.cache[supabasePath];}
}

const latest = [row('z','2026-12-24','night'), row('a','2026-12-24','morning')];
test('create returns saved record using the latest configured shift, not the greatest id', async () => {
  const {res,calls}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'afternoon',name:'Ana'}});
  assert.equal(res.statusCode,200,JSON.stringify(res.body));
  assert.equal(res.body.record.shiftId,'afternoon');
  assert.ok(!calls.some(c=>c.path.includes('limit=1000') && c.path.includes('order=record_day.desc,id.desc')));
});

test('close uses the prior shift to require a cash difference justification', async () => {
  const data=[row('prior','2026-12-24','afternoon','C',{'50':1}), row('current','2026-12-25','night','O',{})];
  const {res,calls}=await exercise({method:'PUT',id:'current',data,body:{status:'C',name:'Ana'}});
  assert.equal(res.statusCode,400,JSON.stringify(res.body));
  assert.match(res.body.error,/justification/i);
  assert.ok(!calls.some(c=>c.method==='PATCH'));
});

test('close returns the saved record without fetching full history', async () => {
  const data=[row('prior','2026-12-24','afternoon'),row('current','2026-12-25','night','O')];
  const {res,calls}=await exercise({method:'PUT',id:'current',data,body:{status:'C',name:'Ana'}});
  assert.equal(res.statusCode,200,JSON.stringify(res.body));
  assert.equal(res.body.record.status,'C');
  assert.ok(!calls.some(c=>c.path.includes('limit=1000') && c.path.includes('order=record_day.desc,id.desc')));
});

test('a successful database write without a returned record is not reported as saved', async () => {
  const {res}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'afternoon',name:'Ana'},emptyWrite:true});
  assert.notEqual(res.statusCode,200);
});

test('create rejects a stale next shift and an already-open shift', async () => {
  const stale=await exercise({method:'POST',data:latest,body:{day:'2026-12-25',shiftId:'night',name:'Ana'}});
  assert.equal(stale.res.statusCode,400);
  assert.match(stale.res.body.error,/next record/i);
  const open=await exercise({method:'POST',data:[...latest,row('open','2026-12-24','afternoon','O')],body:{day:'2026-12-25',shiftId:'night',name:'Ana'}});
  assert.equal(open.res.statusCode,400);
  assert.match(open.res.body.error,/open shift/i);
});

test('a closed shift cannot be reopened and a missing record cannot be updated', async () => {
  const closed=await exercise({method:'PUT',data:latest,id:'a',body:{status:'O',name:'Ana'}});
  assert.equal(closed.res.statusCode,400);
  assert.match(closed.res.body.error,/cannot be reopened/i);
  const missing=await exercise({method:'PUT',data:latest,id:'missing',body:{status:'C',name:'Ana'}});
  assert.equal(missing.res.statusCode,404);
});

test('a validation lookup failure is not treated as an empty result', async () => {
  const {res,calls}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'afternoon',name:'Ana'},failLookup:true});
  assert.equal(res.statusCode,500);
  assert.match(res.body.error,/lookup failed/i);
  assert.ok(!calls.some(c=>c.method==='POST'));
});

test('create rechecks for an open shift immediately before insertion', async () => {
  const {res,calls}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'afternoon',name:'Ana'},injectOpenAfterLatest:true});
  assert.notEqual(res.statusCode,200);
  assert.match(res.body.error,/open shift/i);
  assert.ok(!calls.some(c=>c.method==='POST'));
});

test('older open app sessions receive the full history response', async () => {
  const {res}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'afternoon',name:'Ana'},compact:false});
  assert.equal(res.statusCode,200,JSON.stringify(res.body));
  assert.equal(res.body.rows.length,3);
});

test('legacy storage continues returning the full saved history', async () => {
  const {res}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'afternoon',name:'Ana',status:'O'},legacy:true});
  assert.equal(res.statusCode,200,JSON.stringify(res.body));
  assert.equal(res.body.rows.length,3);
});

test('a failed cash alert remains visible after a successful close', async () => {
  const oldFetch=global.fetch, oldKey=process.env.RESEND_API_KEY, oldFrom=process.env.EMAIL_FROM;
  process.env.RESEND_API_KEY='test'; process.env.EMAIL_FROM='test@example.com';
  global.fetch=async()=>({ok:false,status:503,json:async()=>({message:'mail offline'})});
  try {
    const data=[row('prior','2026-12-24','afternoon'),row('current','2026-12-25','night','O')];
    const overrideSettings={...settings,managerAlertEmails:['manager@example.com'],minimumCashEmailEnabled:true,minCash:{'50':1}};
    const {res}=await exercise({method:'PUT',id:'current',data,body:{status:'C',name:'Ana'},overrideSettings});
    assert.equal(res.statusCode,200,JSON.stringify(res.body));
    assert.equal(res.body.record.status,'C');
    assert.match(res.body.alertEmailResult.error,/mail offline/);
  } finally {
    global.fetch=oldFetch;
    if(oldKey===undefined) delete process.env.RESEND_API_KEY; else process.env.RESEND_API_KEY=oldKey;
    if(oldFrom===undefined) delete process.env.EMAIL_FROM; else process.env.EMAIL_FROM=oldFrom;
  }
});

test('create rejects an existing day and shift', async () => {
  const {res,calls}=await exercise({method:'POST',data:latest,body:{day:'2026-12-24',shiftId:'morning',name:'Ana'}});
  assert.notEqual(res.statusCode,200);
  assert.match(res.body.error,/already exists/i);
  assert.ok(!calls.some(c=>c.method==='POST'));
});

test('closing without a preceding shift preserves the existing no-comparison rule', async () => {
  const {res}=await exercise({method:'PUT',id:'current',data:[row('current','2026-12-25','night','O')],body:{status:'C',name:'Ana'}});
  assert.equal(res.statusCode,200,JSON.stringify(res.body));
  assert.equal(res.body.record.status,'C');
});

test('an update with no returned row is not reported as saved', async () => {
  const {res}=await exercise({method:'PUT',id:'current',data:[row('current','2026-12-25','night','O')],body:{status:'C',name:'Ana'},emptyWrite:true});
  assert.notEqual(res.statusCode,200);
  assert.match(res.body.error,/could not be confirmed/i);
});
