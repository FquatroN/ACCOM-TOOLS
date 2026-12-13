const test = require('node:test');
const assert = require('node:assert/strict');
const helper = require('../api/_communications-search');

test('builds a bounded, authorized database search without interpreting literal text', () => {
  const search = helper.parseCommunicationsSearch({q:'  50%, "Olá"  ',active:'1',status:'Closed',category:'Task',from:'2026-01-01',to:'2026-12-31',sort:'person',dir:'asc',offset:'200'});
  assert.equal(search.p_search,'50%, "Olá"');
  assert.equal(search.p_active,true); assert.equal(search.p_status,'Closed'); assert.equal(search.p_category,'Task');
  assert.equal(search.p_from,'2026-01-01'); assert.equal(search.p_to,'2026-12-31');
  assert.equal(search.p_sort,'person'); assert.equal(search.p_dir,'asc'); assert.equal(search.p_offset,200); assert.equal(search.p_limit,101);
});

test('rejects invalid filters and unreasonable page offsets', () => {
  assert.throws(()=>helper.parseCommunicationsSearch({from:'2026-13-01'}),/date/i);
  assert.throws(()=>helper.parseCommunicationsSearch({sort:'evil'}),/sort/i);
  assert.throws(()=>helper.parseCommunicationsSearch({offset:'-1'}),/offset/i);
});

test('paged search requires the communications feature and returns at most 100 records', async () => {
  const supabasePath = require.resolve('../api/_supabase'), handlerPath = require.resolve('../api/communications');
  const saved = require.cache[supabasePath];
  let called = false;
  require.cache[supabasePath] = {id:supabasePath,filename:supabasePath,loaded:true,exports:{
    cleanText:(v)=>String(v??'').trim(),requireFeature:async(_req,area,feature)=>{assert.equal(area,'app');assert.equal(feature,'communications');return {user:{id:'u'}};},
    restQuery:async(path,options)=>{called=true;assert.equal(path,'rpc/search_communications');assert.equal(options.body.p_search,'test');return Array.from({length:101},(_,i)=>({id:i}));},
    sendError:(res,error)=>res.status(error.statusCode || 500).json({error:error.message})
  }};
  delete require.cache[handlerPath];
  try {
    const handler = require(handlerPath), res = {status(code){this.code=code;return this;},json(body){this.body=body;return this;}};
    await handler({method:'GET',query:{paged:'1',q:'test'}},res);
    assert.equal(called,true); assert.equal(res.code,200); assert.equal(res.body.rows.length,100); assert.equal(res.body.hasMore,true);
  } finally {delete require.cache[handlerPath];if(saved)require.cache[supabasePath]=saved;else delete require.cache[supabasePath];}
});
