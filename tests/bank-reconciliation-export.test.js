const test = require('node:test');
const assert = require('node:assert/strict');
const handlerPath = require.resolve('../api/bank-accounts');
const supabasePath = require.resolve('../api/_supabase');

async function runHandler(query, queryFn, denied = false) {
  const previous = require.cache[supabasePath];
  delete require.cache[handlerPath];
  require.cache[supabasePath] = {id:supabasePath,filename:supabasePath,loaded:true,exports:{
    cleanText:(value) => String(value ?? '').trim(),
    requireFeature:async (_req,_area,feature) => { if (denied && feature === 'financial-reconciliation') throw Object.assign(new Error('Forbidden'),{statusCode:403}); },
    restQuery:queryFn, sendError:(res,error) => res.status(error.statusCode || 500).json({error:error.message}),
  }};
  const res = {statusCode:0,body:null,status(code){this.statusCode=code;return this;},json(body){this.body=body;return this;},setHeader(){}};
  try { await require(handlerPath)({method:'GET',query},res); return res; }
  finally { delete require.cache[handlerPath]; if (previous) require.cache[supabasePath]=previous; else delete require.cache[supabasePath]; }
}

test('export checks reconciliation permission before fetching data', async () => {
  let fetched = false;
  const res = await runHandler({export:'reconciliation'},async () => {fetched=true; return [];},true);
  assert.equal(res.statusCode,403); assert.equal(fetched,false);
});

test('export pages filtered records beyond 1000 and warns only beyond 2000', async () => {
  for (const count of [2000,2001]) {
    const records = Array.from({length:count},(_,i) => ({id:`b${i}`,montante:-1}));
    const queries=[];
    const res = await runHandler({export:'reconciliation',source:'cgd-extrato',direction:'debit',date_from:'2026-01-01'},async (query) => {
      queries.push(query);
      if (query.startsWith('import_cgd_extrato_ordem?')) {
        const params = new URLSearchParams(query.split('?')[1]);
        return records.slice(Number(params.get('offset') || 0),Number(params.get('offset') || 0) + Number(params.get('limit')));
      }
      if (query.startsWith('financial_reconciliation_items?')) return [];
      throw new Error(`Unexpected query: ${query}`);
    });
    assert.equal(res.statusCode,200); assert.equal(res.body.rows.length,2000); assert.equal(res.body.truncated,count > 2000);
    assert.ok(queries.filter(q => q.startsWith('import_cgd_extrato_ordem?')).every(q => q.includes('montante=lt.0') && q.includes('data=gte.2026-01-01')));
    assert.ok(queries.some(q => q.includes('offset=1000')));
  }
});

test('export includes each other matched item in stable order and omits deleted reconciliations', async () => {
  const res = await runHandler({export:'reconciliation',source:'cartao-credito'},async (q) => {
    if(q.startsWith('import_cgd_cartao_credito?')) return [{id:'bank-1',data:'2026-01-01',valor:-10},{id:'bank-2',data:'2026-01-02',valor:-5}];
    if(q.startsWith('financial_reconciliations?')) return [{id:'r1',status:'complete',difference_amount:0}];
    if(q.startsWith('financial_reconciliation_items?') && q.includes('source_type=eq.')) return [{source_id:'bank-1',reconciliation_id:'r1'},{source_id:'bank-2',reconciliation_id:'deleted'}];
    if(q.startsWith('financial_reconciliation_items?')) return [
      {id:'i1',reconciliation_id:'r1',source_type:'import_cgd_cartao_credito',source_id:'bank-1',amount_snapshot:-10},
      {id:'i2',reconciliation_id:'r1',source_type:'financial_documents',source_id:'d1',amount_snapshot:0},
      {id:'i3',reconciliation_id:'r1',source_type:'import_fdm_accounts',source_id:'f1',amount_snapshot:10},
    ];
    if(q.startsWith('financial_documents?')) return [{id:'d1',document_date:'2026-01-03',description:'Invoice'}];
    if(q.startsWith('import_fdm_accounts?')) return [{id:'f1',event_date:'2026-01-04',description:null}];
    throw new Error(`Unexpected: ${q}`);
  });
  assert.equal(res.statusCode,200);
  assert.deepEqual(res.body.rows[0].matches.map(x => [x.source,x.date,x.description,x.amount]),[
    ['Financial Documents','2026-01-03','Invoice',0],['FDM Accounts','2026-01-04','',10],
  ]);
  assert.deepEqual(res.body.rows[1].matches,[]);
});

test('export fails rather than silently dropping reconciliation metadata', async () => {
  const res = await runHandler({export:'reconciliation',source:'cgd-extrato'},async (query) => {
    if (query.startsWith('import_cgd_extrato_ordem?')) return [{id:'bank-1',montante:-1}];
    if (query.startsWith('financial_reconciliation_items?')) return null;
    throw new Error('unexpected query');
  });
  assert.equal(res.statusCode,500);
});

test('export retrieves more than 1000 linked items across pages', async () => {
  const items = Array.from({length:1001},(_,i) => ({id:`i${i}`,reconciliation_id:'r1',source_type:'financial_documents',source_id:`d${i}`,amount_snapshot:i,created_at:'2026-01-01'}));
  const res = await runHandler({export:'reconciliation'},async (q) => {
    const params = new URLSearchParams(q.split('?')[1]);
    if(q.startsWith('import_cgd_extrato_ordem?')) return [{id:'b1',montante:-1}];
    if(q.startsWith('financial_reconciliation_items?') && q.includes('source_type=eq.')) return [{source_id:'b1',reconciliation_id:'r1'}];
    if(q.startsWith('financial_reconciliations?')) return [{id:'r1',status:'complete',difference_amount:0}];
    if(q.startsWith('financial_reconciliation_items?')) {const o=Number(params.get('offset')); return items.slice(o,o+500);}
    if(q.startsWith('financial_documents?')) return (params.get('id').slice(4,-1)).split(',').map(id => ({id,description:id}));
    throw new Error(q);
  });
  assert.equal(res.statusCode,200); assert.equal(res.body.rows[0].matches.length,1001);
  assert.equal(res.body.rows[0].matches[1000].amount,1000);
});
