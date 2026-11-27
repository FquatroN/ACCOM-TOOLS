const test = require('node:test');
const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');
const vm = require('node:vm');
const supabasePath = require.resolve('../api/_supabase');
const handlerPath = require.resolve('../api/reviews');
const id = '00000000-0000-4000-8000-000000000123';

async function invoke({ profile = 'Administrator', idValue = id, exists = true, fail = false } = {}) {
  const original = require.cache[supabasePath];
  let deleted = false;
  require.cache[supabasePath] = { id: supabasePath, filename: supabasePath, loaded: true, exports: {
    cleanText: x => String(x ?? '').trim(),
    requireFeature: async () => ({ user: { id: 'user-1' } }),
    restQuery: async (path, options) => {
      if (path.startsWith('user_profile_assignments?')) {
        if (fail) throw new Error('database unavailable');
        return profile ? [{ profile_id: 'p1' }] : [];
      }
      if (path.startsWith('app_profiles?')) return [{ id: 'p1', name: profile }];
      if (path.startsWith('reviews?') && options.method === 'DELETE') { deleted = exists; return exists ? [{ id }] : []; }
      throw new Error(`Unexpected query ${path}`);
    },
    sendError: (res, e) => res.status(e.statusCode || 500).json({ error: e.message }),
  }};
  delete require.cache[handlerPath];
  const res = { statusCode: 0, status(n) { this.statusCode = n; return this; }, json(v) { this.body = v; return this; } };
  try { await require(handlerPath)({ method: 'DELETE', query: { id: idValue } }, res); }
  finally { delete require.cache[handlerPath]; if (original) require.cache[supabasePath] = original; else delete require.cache[supabasePath]; }
  return { res, deleted };
}

test('an assigned Administrator can delete the selected review', async () => {
  const { res, deleted } = await invoke();
  assert.equal(res.statusCode, 200); assert.equal(deleted, true); assert.equal(res.body.id, id);
});
test('other or unassigned profiles cannot delete reviews', async () => {
  for (const profile of ['Manager', 'Full access (fallback)', '']) {
    const { res, deleted } = await invoke({ profile }); assert.equal(res.statusCode, 403); assert.equal(deleted, false);
  }
});
test('lookup failure fails closed', async () => { const { res, deleted } = await invoke({ fail: true }); assert.notEqual(res.statusCode, 200); assert.equal(deleted, false); });
test('invalid or nonexistent review identifiers do not report success', async () => {
  for (const idValue of ['', 'bad']) { const { res, deleted } = await invoke({ idValue }); assert.equal(res.statusCode, 400); assert.equal(deleted, false); }
  const { res } = await invoke({ exists: false }); assert.equal(res.statusCode, 404);
});
test('migration revokes browser review deletion', () => {
  const sql = readFileSync('supabase-migrations/2026-11-27-reviews-admin-delete.sql', 'utf8');
  assert.match(sql, /revoke\s+delete\s+on\s+(?:table\s+)?public\.reviews\s+from\s+public,\s*anon,\s*authenticated/i);
  assert.match(sql, /revoke\s+insert,\s*update,\s*delete\s+on\s+table\s+public\.app_profiles,\s*public\.user_profile_assignments\s+from\s+public,\s*anon,\s*authenticated/i);
});
test('bootstrap does not leave browser write access to protected tables', () => {
  for (const file of ['supabase.sql']) {
    const sql = readFileSync(file, 'utf8');
    assert.match(sql, /revoke delete on table public\.reviews from public, anon, authenticated/i);
    assert.match(sql, /revoke insert, update, delete on table public\.app_profiles, public\.user_profile_assignments from public, anon, authenticated/i);
    assert.ok(sql.toLowerCase().lastIndexOf('revoke delete on table public.reviews') > sql.toLowerCase().lastIndexOf('grant select, insert, update, delete'));
  }
});

function uiHarness({ admin = true, confirm = true, fails = false } = {}) {
  const source = readFileSync('app-main.js', 'utf8');
  function extract(name) {
    const start = source.indexOf(`async function ${name}(`);
    assert.notEqual(start, -1, `${name} should exist`);
    const begin = source.indexOf('{', start); let depth = 0;
    for (let i = begin; i < source.length; i++) { if (source[i] === '{') depth++; if (source[i] === '}' && --depth === 0) return source.slice(start, i + 1); }
    throw new Error('Unclosed function');
  }
  const calls = [];
  const ctx = { state: { reviewSelectedId: id, reviews: [{ id }] }, els: { reviewDetailDelete: { disabled: false } },
    clean: x => String(x ?? '').trim(), isAdministratorProfile: () => admin,
    window: { confirm: () => confirm },
    api: async (url, opts) => { calls.push([url, opts.method]); if (fails) throw new Error('failed'); return { id }; },
    closeReviewDetailModal: () => calls.push('close'), renderReviews: () => calls.push('render'),
    loadSidebarReviewSummary: async () => calls.push('sidebar'), setReviewsStatus: value => calls.push(value),
    showToast: value => calls.push(value),
  };
  vm.runInNewContext(extract('deleteSelectedReview'), ctx);
  return { ctx, calls };
}
test('cancelled and non-administrator delete actions do not send requests', async () => {
  for (const opts of [{ admin: false }, { confirm: false }]) { const { ctx, calls } = uiHarness(opts); await ctx.deleteSelectedReview(); assert.equal(calls.length, 0); }
});
test('successful deletion refreshes review state and the sidebar', async () => {
  const { ctx, calls } = uiHarness(); await ctx.deleteSelectedReview();
  assert.equal(ctx.state.reviews.length, 0); assert.equal(ctx.state.reviewSelectedId, '');
  assert.ok(calls.some(x => Array.isArray(x) && x[1] === 'DELETE')); assert.ok(calls.includes('render')); assert.ok(calls.includes('sidebar')); assert.ok(calls.includes('close'));
});
test('failed deletion retains the review and does not close its popup', async () => {
  const { ctx, calls } = uiHarness({ fails: true }); await ctx.deleteSelectedReview();
  assert.equal(ctx.state.reviews.length, 1); assert.equal(calls.includes('close'), false);
});
test('review popup exposes delete only for an Administrator', () => {
  const source = readFileSync('app-main.js', 'utf8');
  const match = source.match(/function openReviewDetailModal\(\)\s*\{[\s\S]*?\n\}/);
  assert.ok(match);
  for (const admin of [true, false]) {
    const context = { els: { reviewDetailModal: { hidden: true }, reviewDetailDelete: { hidden: true } }, isAdministratorProfile: () => admin, document: { body: { classList: { add() {} } } } };
    vm.runInNewContext(match[0], context); context.openReviewDetailModal();
    assert.equal(context.els.reviewDetailDelete.hidden, !admin);
  }
});
test('profile-management authentication requires an explicitly assigned Administrator', async () => {
  const oldFetch = global.fetch;
  const saved = { ...process.env };
  Object.assign(process.env, { SUPABASE_URL: 'https://example.invalid', SUPABASE_ANON_KEY: 'anon', SUPABASE_SERVICE_ROLE_KEY: 'service' });
  try {
    for (const profile of ['Administrator', 'Manager', '']) {
      global.fetch = async url => {
        if (url.includes('/auth/v1/user')) return { ok: true, json: async () => ({ id: 'user-1' }) };
        const rows = url.includes('user_profile_assignments') ? (profile ? [{ profile_id: 'p1' }] : []) : [{ id: 'p1', name: profile }];
        return { ok: true, text: async () => JSON.stringify(rows) };
      };
      const { requireSettingsAdmin } = require('../api/_supabase');
      if (profile === 'Administrator') await requireSettingsAdmin({ headers: { authorization: 'Bearer token' } });
      else await assert.rejects(requireSettingsAdmin({ headers: { authorization: 'Bearer token' } }), { statusCode: 403 });
    }
    global.fetch = async url => { if (url.includes('/auth/v1/user')) return { ok: true, json: async () => ({ id: 'user-1' }) }; throw new Error('offline'); };
    await assert.rejects(require('../api/_supabase').requireSettingsAdmin({ headers: { authorization: 'Bearer token' } }));
  } finally { global.fetch = oldFetch; process.env = saved; }
});
test('deleting a review does not close a different review opened while awaiting the server', async () => {
  const { ctx, calls } = uiHarness();
  let finish;
  ctx.api = () => new Promise(resolve => { finish = resolve; });
  const pending = ctx.deleteSelectedReview();
  ctx.state.reviewSelectedId = 'another-review';
  finish({ id }); await pending;
  assert.equal(ctx.state.reviewSelectedId, 'another-review');
  assert.equal(calls.includes('close'), false);
});
