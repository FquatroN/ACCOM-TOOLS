const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const supabasePath = require.resolve('../api/_supabase');
const handlerPath = require.resolve('../api/guests');
require('../api/_guests');

function response() { return { statusCode: 0, body: null, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } }; }
async function exercise(method, options = {}) {
  const calls = [];
  const original = require.cache[supabasePath];
  delete require.cache[handlerPath];
  const existing = { id:'guest-1', name:'Joana', doc_number:'P123', check_in:'2026-12-01', birth_date:'1990-01-01', sent_status:'pending', created_at:'2026-12-01T10:00:00Z' };
  require.cache[supabasePath] = { id:supabasePath, filename:supabasePath, loaded:true, exports: {
    parseBody: async req => req.body || {}, requireFeature: async () => ({}), sendError: (res, err) => res.status(err.statusCode || 500).json({error:err.message}),
    restQuery: async (path, request = {}) => {
      calls.push({path, method: request.method || 'GET'});
      if (path.startsWith('app_settings?')) return [{ id:'settings', payload:{ settings:{}, rows:[] } }];
      if (options.legacy && path.startsWith('guest_records?')) throw new Error('guest_records relation does not exist');
      if (path.includes('doc_number=eq.')) return options.duplicate ? [{...existing, id:'other'}] : [];
      if (path.includes('id=eq.') && request.method === 'GET') return [existing];
      if (path.startsWith('guest_records?') && request.method === 'GET') return [];
      if (request.method === 'POST' || request.method === 'PATCH') return [{...existing, ...request.body[0], ...(request.method === 'PATCH' ? request.body : {})}];
      if (request.method === 'DELETE') return options.missingDelete ? [] : [existing];
      throw new Error(`unexpected query ${path}`);
    }
  } };
  try {
    const handler = require(handlerPath); const res = response();
    await handler({method, query:method === 'POST' ? {} : {id:'guest-1'}, body:{name:'Joana',docNumber:'P123',checkIn:'2026-12-01',birthDate:'1990-01-01'}}, res);
    return {res,calls};
  } finally { delete require.cache[handlerPath]; if (original) require.cache[supabasePath]=original; }
}

for (const method of ['POST','PUT','DELETE']) test(`${method} returns targeted mutation without loading the complete guest list`, async () => {
  const {res,calls} = await exercise(method);
  assert.equal(res.statusCode, 200, JSON.stringify(res.body));
  assert.equal(calls.filter(c => c.path.includes('order=')).length, 0);
  if (method === 'DELETE') assert.equal(res.body.deletedId, 'guest-1');
  else { assert.ok(res.body.record.id); assert.equal(res.body.record.name, 'Joana'); }
});

test('legacy storage fallback still returns a filtered list', async () => {
  const {res} = await exercise('POST', {legacy:true});
  assert.equal(res.statusCode, 200, JSON.stringify(res.body));
  assert.ok(Array.isArray(res.body.rows));
  assert.equal(res.body.rows.length, 1);
});

test('delete reports a missing record rather than claiming success', async () => {
  const {res} = await exercise('DELETE', {missingDelete:true});
  assert.equal(res.statusCode, 404);
  assert.match(res.body.error, /not found/i);
});

test('duplicate detection rejects create before mutation', async () => {
  const {res,calls} = await exercise('POST', {duplicate:true});
  assert.equal(res.statusCode, 400);
  assert.match(res.body.error, /same document number/i);
  assert.equal(calls.some(c => c.method === 'POST'), false);
});

test('browser applies targeted updates and honors current filters', () => {
  const source = fs.readFileSync('app-main.js','utf8');
  const match = source.match(/function applyGuestMutationResultClient\([^)]*\) \{[\s\S]*?\n\}/);
  assert.ok(match, 'targeted response handler exists');
  const ctx = {state:{guestsRows:[{id:'one',name:'Ana'},{id:'two',name:'Ben'}]}, normalizeGuestRecordClient:x=>x, sortGuestsRowsClient:x=>x, scheduleGuestPreviousStaysLookup(){}, getFilteredGuestsRows(){return ctx.state.guestsRows.filter(x=>x.name.startsWith('A'));}};
  vm.runInNewContext(match[0],ctx);
  ctx.applyGuestMutationResultClient({record:{id:'two',name:'Alice'}});
  assert.deepEqual(Array.from(ctx.state.guestsRows,x=>x.name), ['Ana','Alice']);
  ctx.applyGuestMutationResultClient({record:{id:'one',name:'Bea'}});
  assert.deepEqual(Array.from(ctx.state.guestsRows,x=>x.name), ['Alice']);
  ctx.applyGuestMutationResultClient({deletedId:'two'});
  assert.equal(ctx.state.guestsRows.length,0);
  ctx.applyGuestMutationResultClient({rows:[{id:'three',name:'Ana'}]});
  assert.equal(ctx.state.guestsRows[0].id,'three');
});
