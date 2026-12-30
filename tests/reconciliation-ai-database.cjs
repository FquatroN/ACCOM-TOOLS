const fs = require('node:fs');
const path = require('node:path');
const pkg = process.env.RECONCILIATION_PGLITE_PACKAGE;
if (!pkg) throw new Error('Set RECONCILIATION_PGLITE_PACKAGE to the absolute path of @electric-sql/pglite.');
const { PGlite } = require(pkg);
const { pg_trgm } = require(pkg + '/dist/contrib/pg_trgm.cjs');
const { unaccent } = require(pkg + '/dist/contrib/unaccent.cjs');
const { pgcrypto } = require(pkg + '/dist/contrib/pgcrypto.cjs');
const root = path.resolve(__dirname, '..');
const files = [
  '2026-05-25-financial-documents.sql', '2026-06-18-import-data-fdm-accounts.sql',
  '2026-06-22-import-data-cgd-extrato-ordem.sql', '2026-06-24-import-data-cgd-cartao-credito.sql',
  '2026-08-09-financial-reconciliation.sql', '2026-08-11-financial-reconciliation-source-rules.sql',
  '2026-08-12-financial-reconciliation-history-source-summary.sql',
  '2026-08-14-financial-reconciliation-automation-schema.sql',
  '2026-08-14-financial-reconciliation-automation-analysis.sql',
  '2026-08-14-financial-reconciliation-automation-execution.sql',
  '2026-08-15-financial-reconciliation-automation-analysis-performance.sql',
  '2026-08-15-financial-reconciliation-automation-candidate-index-lookup.sql',
  '2026-08-16-financial-reconciliation-automation-banco-v2.sql',
  '2026-08-16-financial-reconciliation-automation-90-day-performance.sql',
  '2026-08-16-financial-reconciliation-automation-credit-card-rule.sql',
  '2026-08-17-financial-reconciliation-automation-amount-only-rules.sql',
  '2026-08-22-financial-reconciliation-automation-pos-income.sql',
  '2026-08-23-financial-reconciliation-automation-fdm-bank-adyen-rules.sql',
  '2026-08-24-financial-reconciliation-automation-adyen-category-exclusion.sql',
  '2026-08-24-financial-reconciliation-automation-adyen-v2-execution-validator-fix.sql',
  '2026-08-24-financial-reconciliation-automation-bank-reservation-minus.sql',
  '2026-08-24-financial-reconciliation-automation-completed-overlap-fix.sql',
  '2026-08-24-financial-reconciliation-automation-adyen-v2-analysis-gate-fix.sql',
];
(async () => {
  const db = new PGlite({ extensions: { pg_trgm, unaccent, pgcrypto } });
  await db.exec('create role anon; create role authenticated; create role service_role; create schema auth;');
  for (const file of files) {
    let sql = fs.readFileSync(path.join(root, 'supabase-migrations', file), 'utf8');
    if (file === '2026-08-11-financial-reconciliation-source-rules.sql') {
      // This historical script revokes a signature it dropped immediately above.
      sql = sql.replace('revoke all on function public.financial_reconciliation_action(text,text,uuid,text,text[],text,uuid,text) from public, anon, authenticated, service_role;', '');
      sql = sql.replace('revoke all on function public.get_financial_reconciliation_workspace(uuid,text,text[],jsonb,integer,integer) from public, anon, authenticated, service_role;', '');
    }
    try { await db.exec(sql); }
    catch (error) { console.error(file + ': ' + error.message); process.exitCode = 1; await db.close(); return; }
  }
  await db.exec(fs.readFileSync(path.join(root, 'supabase/migrations/20261230192426_ai_financial_documents_bank_rule.sql'), 'utf8'));
  await db.exec(`
    insert into public.financial_documents(id,document_date,doc_number,description,supplier_name,amount,payment,fat)
    values ('00000000-0000-0000-0000-000000000001','2026-02-01','A1','Test','Test supplier',100,'Banco','S'),
           ('00000000-0000-0000-0000-000000000002','2026-02-01','A2','Test','Test supplier',100,'Visa','S');
    insert into public.import_cgd_extrato_ordem(id,import_batch,row_key,data,descritivo,montante)
    values ('00000000-0000-0000-0000-000000000011','synthetic','test-1','2026-03-03','Test supplier',-100),
           ('00000000-0000-0000-0000-000000000012','synthetic','test-2','2026-03-04','Test supplier',-100);
  `);
  const rows = await db.query('select * from public.financial_reconciliation_ai_candidates(30, 0)');
  if (rows.rows.length !== 1 || rows.rows[0].document_id !== '00000000-0000-0000-0000-000000000001' ||
      rows.rows[0].bank_id !== '00000000-0000-0000-0000-000000000011') throw new Error('Inclusive candidate or eligibility check failed.');
  await db.exec("update public.import_cgd_extrato_ordem set montante = -99.99 where id = '00000000-0000-0000-0000-000000000011'");
  const exact = await db.query('select * from public.financial_reconciliation_ai_candidates(30, 0)');
  const tolerant = await db.query('select * from public.financial_reconciliation_ai_candidates(30, 0.01)');
  if (exact.rows.length !== 0 || tolerant.rows.length !== 1) throw new Error('Signed cents tolerance check failed.');
  await db.exec("update public.financial_documents set fat = 'N' where id = '00000000-0000-0000-0000-000000000001'");
  if ((await db.query('select * from public.financial_reconciliation_ai_candidates(30, 0.01)')).rows.length !== 0) throw new Error('Non-invoice was eligible.');
  await db.exec("update public.financial_documents set fat = 'S' where id = '00000000-0000-0000-0000-000000000001'");
  await db.exec("insert into public.financial_reconciliations(id,status,base_source_type,created_by) values('00000000-0000-0000-0000-000000000021','started','financial_documents','synthetic'); insert into public.financial_reconciliation_items(reconciliation_id,source_type,source_id,amount_snapshot,created_by) values('00000000-0000-0000-0000-000000000021','financial_documents','00000000-0000-0000-0000-000000000001',100,'synthetic')");
  if ((await db.query('select * from public.financial_reconciliation_ai_candidates(30, 0.01)')).rows.length !== 0) throw new Error('Locked document was eligible.');
  const privileges = await db.query("select has_function_privilege('authenticated', 'public.financial_reconciliation_ai_candidates(integer,numeric)', 'EXECUTE') as allowed");
  if (privileges.rows[0].allowed) throw new Error('Authenticated users must not execute internal candidate function.');
  const tablePrivileges = await db.query("select has_table_privilege('authenticated','public.financial_reconciliation_ai_run_candidates','SELECT') as browser_can_read, has_table_privilege('service_role','public.financial_reconciliation_ai_run_candidates','UPDATE') as server_can_mutate");
  if (tablePrivileges.rows[0].browser_can_read || tablePrivileges.rows[0].server_can_mutate) throw new Error('AI snapshot table privileges are unsafe.');
  const config = await db.query('select * from public.financial_reconciliation_ai_rule_settings');
  if (config.rows.length !== 1 || config.rows[0].max_difference_days !== 30 || Number(config.rows[0].difference_allowed) !== 0 || config.rows[0].include_in_scheduled_batch !== false) throw new Error('Unsafe AI rule defaults.');
  try {
    await db.exec('update public.financial_reconciliation_ai_rule_settings set include_in_scheduled_batch = true');
    throw new Error('Scheduled AI rule was allowed.');
  } catch (error) {
    if (error.message === 'Scheduled AI rule was allowed.') throw error;
  }
  await db.query('select public.update_financial_reconciliation_ai_rule($1,$2,$3,$4,$5)', ['synthetic@example.test', true, true, 30, 0.01]);
  await db.exec("delete from public.financial_reconciliation_items where reconciliation_id = '00000000-0000-0000-0000-000000000021'");
  const analysis = await db.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test', '00000000-0000-0000-0000-000000000031') as value");
  if (!analysis.rows[0].value.runId || analysis.rows[0].value.candidates.length !== 1) throw new Error('AI analysis did not create its immutable candidate snapshot.');
  const retry = await db.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test', '00000000-0000-0000-0000-000000000031') as value");
  if (retry.rows[0].value.runId !== analysis.rows[0].value.runId) throw new Error('AI analysis retry created a duplicate run.');
  const { runId, candidates } = analysis.rows[0].value;
  await db.query('select public.update_financial_reconciliation_ai_rule($1,$2,$3,$4,$5)', ['synthetic@example.test', false, true, 30, 0.01]);
  try {
    await db.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test', '00000000-0000-0000-0000-000000000031')");
    throw new Error('Disabled analysis returned snapshots for transmission.');
  } catch (error) {
    if (error.message === 'Disabled analysis returned snapshots for transmission.') throw error;
  }
  await db.query('select public.update_financial_reconciliation_ai_rule($1,$2,$3,$4,$5)', ['synthetic@example.test', true, true, 31, 0.01]);
  try {
    await db.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test', '00000000-0000-0000-0000-000000000031')");
    throw new Error('Analysis with changed settings returned snapshots for transmission.');
  } catch (error) {
    if (error.message === 'Analysis with changed settings returned snapshots for transmission.') throw error;
  }
  await db.query('select public.update_financial_reconciliation_ai_rule($1,$2,$3,$4,$5)', ['synthetic@example.test', true, true, 30, 0.01]);
  try {
    await db.query('select public.finish_financial_reconciliation_ai_analysis($1,$2,$3::jsonb)', [runId, 'synthetic@example.test', '[]']);
    throw new Error('Incomplete decisions were accepted.');
  } catch (error) {
    if (error.message === 'Incomplete decisions were accepted.') throw error;
  }
  try {
    await db.query('select public.finish_financial_reconciliation_ai_analysis($1,$2,$3::jsonb)', [runId, 'synthetic@example.test', JSON.stringify([{ id: candidates[0].id, decision: null, reason: 'missing decision' }])]);
    throw new Error('Null decision was accepted.');
  } catch (error) {
    if (error.message === 'Null decision was accepted.') throw error;
  }
  const decisions = JSON.stringify([{ id: candidates[0].id, decision: 'match', reason: 'Matching supplier' }]);
  const finished = await db.query('select public.finish_financial_reconciliation_ai_analysis($1,$2,$3::jsonb) as value', [runId, 'synthetic@example.test', decisions]);
  if (finished.rows[0].value.proposals[0].status !== 'proposed') throw new Error('Unique plausible match was not proposed.');
  const readyRetry = await db.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test', '00000000-0000-0000-0000-000000000031') as value");
  if (readyRetry.rows[0].value.status !== 'ready' || readyRetry.rows[0].value.proposals?.[0]?.status !== 'proposed') throw new Error('Completed analysis did not restore its proposals on retry.');
  try {
    await db.query('select public.execute_financial_reconciliation_ai_proposal($1,$2,$3)', [candidates[0].id, 'synthetic@example.test', null]);
    throw new Error('A nonzero difference was completed without a comment.');
  } catch (error) {
    if (error.message === 'A nonzero difference was completed without a comment.') throw error;
  }
  await db.exec("update public.financial_documents set description='Changed after analysis' where id='00000000-0000-0000-0000-000000000001'");
  try {
    await db.query('select public.execute_financial_reconciliation_ai_proposal($1,$2,$3)', [candidates[0].id, 'synthetic@example.test', 'Approved difference']);
    throw new Error('Stale proposal was completed.');
  } catch (error) {
    if (error.message === 'Stale proposal was completed.') throw error;
  }
  await db.exec("update public.financial_documents set description='Test' where id='00000000-0000-0000-0000-000000000001'");
  await db.exec(`create function public.test_bad_operator_snapshot() returns trigger language plpgsql as $test$
    begin new.matching_source_rules := '[{"sourceType":"import_cgd_extrato_ordem","operator":"-"}]'::jsonb; return new; end $test$;
    create trigger test_bad_operator_snapshot before insert on public.financial_reconciliations for each row execute function public.test_bad_operator_snapshot();`);
  try {
    await db.query('select public.execute_financial_reconciliation_ai_proposal($1,$2,$3)', [candidates[0].id, 'synthetic@example.test', 'Approved difference']);
    throw new Error('Changed operator was accepted.');
  } catch (error) {
    if (error.message === 'Changed operator was accepted.') throw error;
  }
  await db.exec('drop trigger test_bad_operator_snapshot on public.financial_reconciliations; drop function public.test_bad_operator_snapshot()');
  const completed = await db.query('select public.execute_financial_reconciliation_ai_proposal($1,$2,$3) as value', [candidates[0].id, 'synthetic@example.test', 'Approved difference']);
  if (completed.rows[0].value.status !== 'completed') throw new Error('Valid approved proposal did not complete.');
  const actual = await db.query('select status, completion_type, forced_completion_comment from public.financial_reconciliations where id=$1', [completed.rows[0].value.reconciliationId]);
  if (actual.rows[0].status !== 'complete' || actual.rows[0].completion_type !== 'forced' || actual.rows[0].forced_completion_comment !== 'Approved difference') throw new Error('Force completion was not audited.');
  await db.exec("insert into public.financial_documents(document_date,amount,payment,fat) select '2026-06-01',10,'Banco','S' from generate_series(1,101); insert into public.import_cgd_extrato_ordem(import_batch,row_key,data,descritivo,montante) values ('synthetic','many-candidates','2026-06-01','Test',-10)");
  const many = await db.query('select * from public.financial_reconciliation_ai_candidates(0,0)');
  if (many.rows.length !== 101) throw new Error('AI analysis silently omitted candidates.');
  await db.query('select public.update_financial_reconciliation_ai_rule($1,$2,$3,$4,$5)', ['synthetic@example.test', true, true, 0, 0]);
  const manyRun = (await db.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test', '00000000-0000-0000-0000-000000000032') as value")).rows[0].value;
  const manyDecisions = manyRun.candidates.map(c => ({ id: c.id, decision: 'match', reason: 'Potential match' }));
  const manyResult = await db.query('select public.finish_financial_reconciliation_ai_analysis($1,$2,$3::jsonb) as value', [manyRun.runId, 'synthetic@example.test', JSON.stringify(manyDecisions)]);
  if (manyResult.rows[0].value.proposals.length !== 101 || manyResult.rows[0].value.proposals.some(p => p.status !== 'ambiguous')) throw new Error('Cross-batch conflicts were not all marked ambiguous.');
  await db.exec(fs.readFileSync(path.join(root, 'supabase/migrations/20261230192426_ai_financial_documents_bank_rule.sql'), 'utf8'));
  const preserved = await db.query('select enabled, max_difference_days from public.financial_reconciliation_ai_rule_settings');
  if (!preserved.rows[0].enabled || preserved.rows[0].max_difference_days !== 0) throw new Error('Migration reapply overwrote settings.');
  console.log('Synthetic AI candidate and privilege checks passed in PostgreSQL 17.');
  await db.close();
})().catch(error => { console.error(error.message); process.exitCode = 1; });
