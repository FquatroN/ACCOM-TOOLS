// Run only with explicit paths to isolated, pinned test dependencies.
const fs = require('node:fs');
const path = require('node:path');
const net = require('node:net');
const { spawn, spawnSync } = require('node:child_process');
const base = process.env.RECONCILIATION_NATIVE_PG;
if (!base) throw new Error('Set RECONCILIATION_NATIVE_PG to the temporary dependency folder.');
const { Client } = require(path.join(base, 'node_modules/pg'));
const binaries = path.join(base, 'node_modules/@embedded-postgres/windows-x64/native/bin');
const initdb = path.join(binaries, 'initdb.exe');
const postgres = path.join(binaries, 'postgres.exe');
const pgctl = path.join(binaries, 'pg_ctl.exe');
const root = path.resolve(__dirname, '..');
const migrationDir = path.join(root, 'supabase-migrations');
const workDir = fs.mkdtempSync(path.join(base, 'synthetic-db-'));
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
async function unusedPort() {
  const server = net.createServer();
  await new Promise((resolve, reject) => server.once('error', reject).listen(0, '127.0.0.1', resolve));
  const port = server.address().port;
  await new Promise(resolve => server.close(resolve));
  return port;
}
async function connectEventually(options) {
  for (let attempt = 0; attempt < 50; attempt++) {
    const client = new Client(options);
    try { await client.connect(); return client; } catch (_) { await new Promise(resolve => setTimeout(resolve, 100)); }
  }
  throw new Error('Temporary PostgreSQL did not start.');
}
async function expectBlocked(client, sql) {
  await client.query('begin');
  await client.query("set local lock_timeout = '300ms'");
  try {
    await client.query(sql);
    throw new Error('Concurrent source mutation was not blocked.');
  } catch (error) {
    if (error.code !== '55P03') throw error;
  } finally { await client.query('rollback'); }
}
(async () => {
  const initialized = spawnSync(initdb, ['-D', workDir, '-U', 'postgres', '--auth=trust', '--encoding=UTF8', '--locale=C'], { windowsHide: true, encoding: 'utf8' });
  if (initialized.status !== 0) throw new Error(`initdb failed: ${initialized.stderr || initialized.stdout}`);
  const port = await unusedPort();
  const server = spawn(postgres, ['-D', workDir, '-h', '127.0.0.1', '-p', String(port)], { windowsHide: true, stdio: 'ignore' });
  let first, second;
  try {
    const options = { host: '127.0.0.1', port, user: 'postgres', database: 'postgres' };
    first = await connectEventually(options);
    second = await connectEventually(options);
    await first.query('create role anon; create role authenticated; create role service_role; create schema auth');
    for (const file of files) {
      let sql = fs.readFileSync(path.join(migrationDir, file), 'utf8');
      if (file === '2026-08-11-financial-reconciliation-source-rules.sql') {
        sql = sql.replace('revoke all on function public.financial_reconciliation_action(text,text,uuid,text,text[],text,uuid,text) from public, anon, authenticated, service_role;', '');
        sql = sql.replace('revoke all on function public.get_financial_reconciliation_workspace(uuid,text,text[],jsonb,integer,integer) from public, anon, authenticated, service_role;', '');
      }
      try { await first.query(sql); } catch (error) { throw new Error(`${file}: ${error.message}`); }
    }
    await first.query(fs.readFileSync(path.join(root, 'supabase/migrations/20261230192426_ai_financial_documents_bank_rule.sql'), 'utf8'));
    await first.query(`insert into public.financial_documents(id,document_date,amount,payment,fat) values('00000000-0000-0000-0000-000000000001','2026-06-01',10,'Banco','S');
      insert into public.import_cgd_extrato_ordem(id,import_batch,row_key,data,descritivo,montante) values('00000000-0000-0000-0000-000000000002','synthetic','test','2026-06-01','Test',-10);
      select public.update_financial_reconciliation_ai_rule('synthetic@example.test',true,true,0,0);`);
    const run = (await first.query("select public.create_financial_reconciliation_ai_analysis('synthetic@example.test','00000000-0000-0000-0000-000000000003') as value")).rows[0].value;
    const decisions = JSON.stringify([{ id: run.candidates[0].id, decision: 'match', reason: 'Synthetic match' }]);
    await first.query('select public.finish_financial_reconciliation_ai_analysis($1,$2,$3::jsonb)', [run.runId, 'synthetic@example.test', decisions]);
    await first.query('begin');
    await first.query('select public.execute_financial_reconciliation_ai_proposal($1,$2,$3)', [run.candidates[0].id, 'synthetic@example.test', null]);
    await expectBlocked(second, "insert into public.import_cgd_extrato_ordem(import_batch,row_key,data,montante) values('synthetic','competing','2026-06-01',-10)");
    await expectBlocked(second, "update public.financial_reconciliation_source_rules set operator='-' where base_source_type='financial_documents' and matching_source_type='import_cgd_extrato_ordem'");
    await first.query('commit');
    await second.query("insert into public.import_cgd_extrato_ordem(import_batch,row_key,data,montante) values('synthetic','competing','2026-06-01',-10)");
    console.log('Concurrent source insert and source-rule change were blocked until reconciliation committed.');
  } finally {
    if (first) await first.end().catch(() => {});
    if (second) await second.end().catch(() => {});
    spawnSync(pgctl, ['-D', workDir, 'stop', '-m', 'fast'], { windowsHide: true, encoding: 'utf8' });
    if (!server.killed) server.kill();
  }
})().catch(error => { console.error(error.message); process.exitCode = 1; });
