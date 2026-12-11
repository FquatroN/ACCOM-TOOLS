const test = require('node:test');
const assert = require('node:assert/strict');
const supabasePath = require.resolve('../api/_supabase');
const handlerPath = require.resolve('../api/guests-bi-ine-payroll');
async function exercise(method, body, allowed) {
  const saved = require.cache[supabasePath];
  const calls = [];
  require.cache[supabasePath] = {id:supabasePath,filename:supabasePath,loaded:true,exports:{
    requireFeature:async (_req, area, feature) => { calls.push([area,feature]); if (!allowed) {const error = new Error('Forbidden'); error.statusCode=403; throw error;} },
    parseBody:async () => body,
    restQuery:async (path,options) => {calls.push([path,options]); return [];},
    sendError:(res,error) => res.status(error.statusCode || 500).json({error:error.message}),
  }};
  delete require.cache[handlerPath];
  try {
    const handler = require(handlerPath), response = {status(code){this.code=code;return this;},json(data){this.data=data;return this;}};
    await handler({method},response);
    return {calls,response};
  } finally { delete require.cache[handlerPath]; if (saved) require.cache[supabasePath] = saved; else delete require.cache[supabasePath]; }
}
test('payroll import is restricted to BI settings users', async () => {
  const result = await exercise('PUT',{months:[{month:'2026-10',remuneration:1,charges:null,other:null}]},false);
  assert.equal(result.response.code,403); assert.deepEqual(result.calls,[['settings','bi-settings']]);
});
test('invalid import never calls database and valid months use a single atomic RPC', async () => {
  const bad = await exercise('PUT',{months:[{month:'2026-10',remuneration:-1}]},true);
  assert.equal(bad.response.code,400); assert.equal(bad.calls.length,1);
  const good = await exercise('PUT',{months:[{month:'2026-10',remuneration:10,charges:null,other:0},{month:'2026-11',remuneration:20,charges:5,other:null}]},true);
  assert.equal(good.response.code,200); assert.equal(good.calls.length,2); assert.equal(good.calls[1][0],'rpc/replace_guests_bi_ine_payroll'); assert.equal(good.calls[1][1].body.p_months.length,2);
});
