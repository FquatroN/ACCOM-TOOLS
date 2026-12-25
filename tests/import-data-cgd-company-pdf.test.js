const test = require('node:test');
const assert = require('node:assert/strict');
const supabasePath = require.resolve('../api/_supabase');
const handlerPath = require.resolve('../api/import-data-parse');

test('PDF extraction requests both company-statement sections without requiring a value date', async () => {
  const oldModule = require.cache[supabasePath], oldFetch = global.fetch, oldKey = process.env.OPENAI_API_KEY;
  let prompt = '';
  require.cache[supabasePath] = {id:supabasePath,filename:supabasePath,loaded:true,exports:{
    cleanText:v=>String(v??'').trim(), parseBody:async req=>req.body, requireFeature:async()=>{},
    sendError:(res,error)=>res.status(error.statusCode||500).json({error:error.message}),
  }};
  process.env.OPENAI_API_KEY='test';
  global.fetch = async (url, opts) => {
    if (url.endsWith('/files')) return {ok:true,json:async()=>({id:'file-test'})};
    const request = JSON.parse(opts.body);
    prompt = request.input[0].content[0].text;
    return {ok:true,json:async()=>({output_text:JSON.stringify({rows:[
      {data:'2026-12-10',dataValor:'2026-12-11',descricao:'Account transfer',debito:0,credito:10},
      {data:'2026-12-07',dataValor:null,descricao:'Visa purchase',debito:23.17,credito:0},
      {data:'2026-12-07',dataValor:null,descricao:'Tax',debito:0.03,credito:0},
    ]})})};
  };
  delete require.cache[handlerPath];
  const res={status(n){this.statusCode=n;return this;},json(v){this.body=v;return this;}};
  try {
    await require(handlerPath)({method:'POST',body:{type:'cgd-cartao-credito',file:{mimeType:'application/pdf',base64Content:'dGVzdA=='}}},res);
    assert.equal(res.statusCode,200);
    assert.equal(res.body.rows.length,3);
    assert.match(prompt,/Movimentos Conta Cart[aã]o/i);
    assert.match(prompt,/CARTAO VISA GOLD EMPRESA/i);
    assert.match(prompt,/continuation|across pages/i);
    assert.match(prompt,/do not silently omit/i);
    assert.doesNotMatch(prompt,/only include rows where data, dataValor/i);
  } finally {
    delete require.cache[handlerPath];if(oldModule) require.cache[supabasePath]=oldModule;else delete require.cache[supabasePath];
    global.fetch=oldFetch;if(oldKey===undefined) delete process.env.OPENAI_API_KEY;else process.env.OPENAI_API_KEY=oldKey;
  }
});
