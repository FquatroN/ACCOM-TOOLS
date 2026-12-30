-- AI-assisted financial document to bank reconciliation, manual review only.
-- Existing managed-rule and scheduled-batch definitions are unchanged.
create table if not exists public.financial_reconciliation_ai_rule_settings (
  id boolean primary key default true check (id),
  enabled boolean not null default false,
  allow_manual_execution boolean not null default true,
  include_in_scheduled_batch boolean not null default false check (not include_in_scheduled_batch),
  difference_allowed numeric(14,2) not null default 0 check (difference_allowed >= 0),
  max_difference_days integer not null default 30 check (max_difference_days between 0 and 90),
  updated_at timestamptz not null default pg_catalog.now(),
  updated_by text not null default ''
);
alter table public.financial_reconciliation_ai_rule_settings enable row level security;
revoke all on public.financial_reconciliation_ai_rule_settings from public, anon, authenticated, service_role;
grant select on public.financial_reconciliation_ai_rule_settings to service_role;
insert into public.financial_reconciliation_ai_rule_settings(id) values (true)
on conflict (id) do nothing;

create or replace function public.update_financial_reconciliation_ai_rule(
  p_actor text, p_enabled boolean, p_allow_manual boolean, p_days integer, p_difference numeric
) returns jsonb language plpgsql security definer set search_path = '' as $$
declare v_settings public.financial_reconciliation_ai_rule_settings%rowtype;
begin
  if nullif(pg_catalog.btrim(p_actor),'') is null or p_enabled is null or p_allow_manual is null
     or p_days is null or p_days not between 0 and 90 or p_difference is null
     or p_difference < 0 or p_difference > 999999999999.99 or p_difference <> pg_catalog.round(p_difference,2) then
    raise exception 'AI reconciliation settings are invalid.';
  end if;
  update public.financial_reconciliation_ai_rule_settings
    set enabled=p_enabled, allow_manual_execution=p_allow_manual, max_difference_days=p_days,
        difference_allowed=p_difference, updated_at=pg_catalog.now(), updated_by=pg_catalog.btrim(p_actor)
    where id returning * into strict v_settings;
  return pg_catalog.to_jsonb(v_settings);
end;
$$;
revoke all on function public.update_financial_reconciliation_ai_rule(text,boolean,boolean,integer,numeric)
  from public, anon, authenticated, service_role;
grant execute on function public.update_financial_reconciliation_ai_rule(text,boolean,boolean,integer,numeric) to service_role;

create or replace function public.financial_reconciliation_ai_candidates(
  p_max_difference_days integer,
  p_difference_allowed numeric
)
returns table (
  document_id uuid,
  bank_id uuid,
  document_date date,
  bank_date date,
  document_amount numeric,
  bank_amount numeric,
  supplier text,
  document_number text,
  document_description text,
  bank_description text
)
language plpgsql
stable
security definer
set search_path = ''
as $$
declare
  v_count integer;
begin
  if p_max_difference_days is null or p_max_difference_days not between 0 and 90
     or p_difference_allowed is null or p_difference_allowed < 0
     or p_difference_allowed > 999999999999.99
     or p_difference_allowed <> pg_catalog.round(p_difference_allowed, 2) then
    raise exception 'AI reconciliation limits are invalid.';
  end if;

  return query
  select d.id, b.id, d.document_date, b.data, d.amount, b.montante,
         d.supplier_name, d.doc_number, d.description, b.descritivo
  from public.financial_documents d
  join public.import_cgd_extrato_ordem b
    on b.data between d.document_date - p_max_difference_days and d.document_date + p_max_difference_days
   and b.data >= date '2026-01-01'
   and b.montante is not null
   and pg_catalog.abs(pg_catalog.round(d.amount * 100) + pg_catalog.round(b.montante * 100))
       <= pg_catalog.round(p_difference_allowed * 100)
  where d.fat = 'S' and d.payment = 'Banco'
    and d.document_date >= date '2026-01-01' and d.amount is not null
    and not exists (
      select 1 from public.financial_reconciliation_items i
      where i.source_type = 'financial_documents' and i.source_id = d.id
    )
    and not exists (
      select 1 from public.financial_reconciliation_items i
      where i.source_type = 'import_cgd_extrato_ordem' and i.source_id = b.id
    )
  order by d.document_date, d.id, b.data, b.id
  limit 1001;
  get diagnostics v_count = row_count;
  if v_count > 1000 then
    raise exception 'AI candidate limit exceeded; analysis was not performed.';
  end if;
end;
$$;

revoke all on function public.financial_reconciliation_ai_candidates(integer,numeric)
  from public, anon, authenticated, service_role;
grant execute on function public.financial_reconciliation_ai_candidates(integer,numeric)
  to service_role;

create table if not exists public.financial_reconciliation_ai_runs (
  id uuid primary key default pg_catalog.gen_random_uuid(),
  actor text not null,
  client_request_id uuid not null,
  max_difference_days integer not null check (max_difference_days between 0 and 90),
  difference_allowed numeric(14,2) not null check (difference_allowed >= 0),
  status text not null default 'analyzing' check (status in ('analyzing','ready','failed','finished')),
  created_at timestamptz not null default pg_catalog.now(),
  unique (actor, client_request_id)
);
create table if not exists public.financial_reconciliation_ai_run_candidates (
  id uuid primary key default pg_catalog.gen_random_uuid(),
  run_id uuid not null references public.financial_reconciliation_ai_runs(id),
  document_id uuid not null,
  bank_id uuid not null,
  snapshot jsonb not null,
  decision text check (decision in ('match','uncertain','no_match')),
  reason text,
  status text check (status in ('proposed','ambiguous','skipped','completed','stale')),
  reconciliation_id uuid references public.financial_reconciliations(id),
  unique (run_id, document_id, bank_id)
);
alter table public.financial_reconciliation_ai_runs enable row level security;
alter table public.financial_reconciliation_ai_run_candidates enable row level security;
revoke all on public.financial_reconciliation_ai_runs, public.financial_reconciliation_ai_run_candidates
  from public, anon, authenticated, service_role;
grant select on public.financial_reconciliation_ai_runs, public.financial_reconciliation_ai_run_candidates to service_role;

create or replace function public.create_financial_reconciliation_ai_analysis(p_actor text, p_request_id uuid)
returns jsonb language plpgsql security definer set search_path = '' as $$
declare
  v_run public.financial_reconciliation_ai_runs%rowtype;
  v_settings public.financial_reconciliation_ai_rule_settings%rowtype;
  v_candidates jsonb;
begin
  if nullif(pg_catalog.btrim(p_actor), '') is null or p_request_id is null then
    raise exception 'AI analysis actor and request ID are required.';
  end if;
  select * into v_run from public.financial_reconciliation_ai_runs
    where actor = p_actor and client_request_id = p_request_id;
  if not found then
    select * into strict v_settings from public.financial_reconciliation_ai_rule_settings where id for share;
    if not v_settings.enabled or not v_settings.allow_manual_execution or v_settings.include_in_scheduled_batch then
      raise exception 'AI reconciliation is not enabled for manual analysis.';
    end if;
    insert into public.financial_reconciliation_ai_runs(actor,client_request_id,max_difference_days,difference_allowed)
      values(p_actor,p_request_id,v_settings.max_difference_days,v_settings.difference_allowed)
      on conflict (actor,client_request_id) do nothing returning * into v_run;
    if v_run.id is null then
      select * into strict v_run from public.financial_reconciliation_ai_runs
        where actor = p_actor and client_request_id = p_request_id;
    else
      insert into public.financial_reconciliation_ai_run_candidates(run_id,document_id,bank_id,snapshot)
        select v_run.id,c.document_id,c.bank_id,pg_catalog.to_jsonb(c)
        from public.financial_reconciliation_ai_candidates(v_run.max_difference_days,v_run.difference_allowed) c;
    end if;
  end if;
  if v_run.status = 'ready' then
    return public.finish_financial_reconciliation_ai_analysis(v_run.id,p_actor,'[]'::jsonb);
  end if;
  if v_run.status <> 'analyzing' then raise exception 'AI analysis is not available.'; end if;
  select * into strict v_settings from public.financial_reconciliation_ai_rule_settings where id for share;
  if not v_settings.enabled or not v_settings.allow_manual_execution or v_settings.include_in_scheduled_batch
     or v_settings.max_difference_days <> v_run.max_difference_days
     or v_settings.difference_allowed <> v_run.difference_allowed then
    raise exception 'AI analysis settings changed.';
  end if;
  select coalesce(pg_catalog.jsonb_agg(snapshot || pg_catalog.jsonb_build_object('id',id) order by id),'[]'::jsonb)
    into v_candidates from public.financial_reconciliation_ai_run_candidates where run_id = v_run.id;
  return pg_catalog.jsonb_build_object('runId',v_run.id,'status',v_run.status,'candidates',v_candidates);
end;
$$;
revoke all on function public.create_financial_reconciliation_ai_analysis(text,uuid) from public, anon, authenticated, service_role;
grant execute on function public.create_financial_reconciliation_ai_analysis(text,uuid) to service_role;

create or replace function public.finish_financial_reconciliation_ai_analysis(p_run_id uuid, p_actor text, p_decisions jsonb)
returns jsonb language plpgsql security definer set search_path = '' as $$
declare
  v_run public.financial_reconciliation_ai_runs%rowtype;
  v_settings public.financial_reconciliation_ai_rule_settings%rowtype;
  v_proposals jsonb;
  v_count integer;
begin
  select * into strict v_run from public.financial_reconciliation_ai_runs where id = p_run_id for update;
  if v_run.actor is distinct from p_actor then raise exception 'AI analysis belongs to another actor.'; end if;
  if v_run.status = 'analyzing' then
    select * into strict v_settings from public.financial_reconciliation_ai_rule_settings where id for share;
    if not v_settings.enabled or not v_settings.allow_manual_execution or v_settings.include_in_scheduled_batch
       or v_settings.max_difference_days <> v_run.max_difference_days
       or v_settings.difference_allowed <> v_run.difference_allowed then
      raise exception 'AI analysis settings changed.';
    end if;
    select count(*) into v_count from public.financial_reconciliation_ai_run_candidates where run_id = v_run.id;
    if pg_catalog.jsonb_typeof(p_decisions) is distinct from 'array'
       or pg_catalog.jsonb_array_length(p_decisions) <> v_count then
      raise exception 'AI analysis is incomplete.';
    end if;
    if exists (
      select 1 from pg_catalog.jsonb_array_elements(p_decisions) x(value)
      where pg_catalog.jsonb_typeof(x.value) is distinct from 'object'
         or (select count(*) from pg_catalog.jsonb_object_keys(x.value)) <> 3
         or not (x.value ?& array['id','decision','reason'])
         or pg_catalog.jsonb_typeof(x.value->'id') is distinct from 'string'
         or pg_catalog.jsonb_typeof(x.value->'reason') is distinct from 'string'
         or pg_catalog.jsonb_typeof(x.value->'decision') is distinct from 'string'
         or x.value->>'decision' not in ('match','uncertain','no_match')
         or pg_catalog.length(pg_catalog.btrim(x.value->>'reason')) not between 1 and 500
         or not exists (select 1 from public.financial_reconciliation_ai_run_candidates c where c.run_id = v_run.id and c.id::text = x.value->>'id')
    ) or exists (
      select 1 from pg_catalog.jsonb_array_elements(p_decisions) x(value)
      group by x.value->>'id' having count(*) > 1
    ) then raise exception 'AI analysis decisions are invalid.'; end if;

    -- Check the entire candidate population and every disclosed field, not just
    -- selected pairs, before accepting results from an external provider.
    if exists (
      (select c.snapshot from public.financial_reconciliation_ai_run_candidates c where c.run_id = v_run.id
       except select pg_catalog.to_jsonb(current_candidate) from public.financial_reconciliation_ai_candidates(v_run.max_difference_days,v_run.difference_allowed) current_candidate)
      union all
      (select pg_catalog.to_jsonb(current_candidate) from public.financial_reconciliation_ai_candidates(v_run.max_difference_days,v_run.difference_allowed) current_candidate
       except select c.snapshot from public.financial_reconciliation_ai_run_candidates c where c.run_id = v_run.id)
    ) then raise exception 'AI analysis candidates changed; restart analysis.'; end if;

    update public.financial_reconciliation_ai_run_candidates c
    set decision = d.value->>'decision', reason = pg_catalog.btrim(d.value->>'reason')
    from pg_catalog.jsonb_array_elements(p_decisions) d(value)
    where c.run_id = v_run.id and c.id::text = d.value->>'id';
    update public.financial_reconciliation_ai_run_candidates c
    set status = case when c.decision = 'no_match' then 'skipped'
      when c.decision = 'uncertain' or exists (
        select 1 from public.financial_reconciliation_ai_run_candidates other
        where other.run_id = c.run_id and other.id <> c.id and other.decision in ('match','uncertain')
          and (other.document_id = c.document_id or other.bank_id = c.bank_id)
      ) then 'ambiguous' else 'proposed' end
    where c.run_id = v_run.id;
    update public.financial_reconciliation_ai_runs set status = 'ready' where id = v_run.id;
  elsif v_run.status <> 'ready' then
    raise exception 'AI analysis is not available.';
  end if;
  select coalesce(pg_catalog.jsonb_agg(c.snapshot || pg_catalog.jsonb_build_object('id',c.id,'status',c.status,'reason',c.reason) order by c.id),'[]'::jsonb)
    into v_proposals from public.financial_reconciliation_ai_run_candidates c where c.run_id = v_run.id;
  return pg_catalog.jsonb_build_object('runId',v_run.id,'status','ready','proposals',v_proposals);
end;
$$;
revoke all on function public.finish_financial_reconciliation_ai_analysis(uuid,text,jsonb) from public, anon, authenticated, service_role;
grant execute on function public.finish_financial_reconciliation_ai_analysis(uuid,text,jsonb) to service_role;

create or replace function public.execute_financial_reconciliation_ai_proposal(p_candidate_id uuid, p_actor text, p_comment text)
returns jsonb language plpgsql security definer set search_path = '' as $$
declare
  v_run public.financial_reconciliation_ai_runs%rowtype;
  v_candidate public.financial_reconciliation_ai_run_candidates%rowtype;
  v_settings public.financial_reconciliation_ai_rule_settings%rowtype;
  v_result jsonb;
  v_reconciliation_id uuid;
  v_difference numeric;
  v_actual_difference numeric;
  v_actual_rules jsonb;
begin
  select * into strict v_candidate from public.financial_reconciliation_ai_run_candidates where id = p_candidate_id;
  select * into strict v_run from public.financial_reconciliation_ai_runs where id = v_candidate.run_id for update;
  select * into strict v_candidate from public.financial_reconciliation_ai_run_candidates where id = p_candidate_id for update;
  if v_run.actor is distinct from p_actor or v_run.status <> 'ready' then raise exception 'AI proposal is not available to this actor.'; end if;
  if v_candidate.status = 'completed' then
    return pg_catalog.jsonb_build_object('status','completed','reconciliationId',v_candidate.reconciliation_id);
  end if;
  if v_candidate.status <> 'proposed' then raise exception 'AI proposal is not executable.'; end if;
  select * into strict v_settings from public.financial_reconciliation_ai_rule_settings where id for share;
  if not v_settings.enabled or not v_settings.allow_manual_execution or v_settings.include_in_scheduled_batch
     or v_settings.max_difference_days <> v_run.max_difference_days or v_settings.difference_allowed <> v_run.difference_allowed then
    raise exception 'AI proposal settings changed.';
  end if;
  -- Prevent source-rule changes and new or edited competitors until the
  -- reconciliation commits. All locks are acquired in a consistent order.
  lock table public.financial_reconciliation_source_rules in share mode;
  lock table public.financial_documents in share mode;
  lock table public.import_cgd_extrato_ordem in share mode;
  perform 1 from public.financial_documents where id = v_candidate.document_id for update;
  if not found then raise exception 'AI proposal document no longer exists.'; end if;
  perform 1 from public.import_cgd_extrato_ordem where id = v_candidate.bank_id for update;
  if not found then raise exception 'AI proposal bank movement no longer exists.'; end if;
  if not exists (select 1 from public.financial_reconciliation_source_rules
    where base_source_type = 'financial_documents' and matching_source_type = 'import_cgd_extrato_ordem' and operator = '+') then
    raise exception 'AI proposal source rules changed.';
  end if;
  if not exists (select 1 from public.financial_reconciliation_ai_candidates(v_run.max_difference_days,v_run.difference_allowed) c
    where c.document_id = v_candidate.document_id and c.bank_id = v_candidate.bank_id
      and pg_catalog.to_jsonb(c) = v_candidate.snapshot) then
    raise exception 'AI proposal source records changed or are locked.';
  end if;
  if exists (
    select 1 from public.financial_reconciliation_ai_candidates(v_run.max_difference_days,v_run.difference_allowed) c
    where (c.document_id = v_candidate.document_id or c.bank_id = v_candidate.bank_id)
      and not exists (select 1 from public.financial_reconciliation_ai_run_candidates prior
        where prior.run_id = v_run.id and prior.snapshot = pg_catalog.to_jsonb(c))
  ) then raise exception 'AI proposal candidate population changed.'; end if;
  v_difference := (v_candidate.snapshot->>'document_amount')::numeric + (v_candidate.snapshot->>'bank_amount')::numeric;
  if v_difference <> 0 and nullif(pg_catalog.btrim(p_comment),'') is null then
    raise exception 'A comment is required for a nonzero difference.';
  end if;
  v_result := public.financial_reconciliation_action('start',p_actor,null,'financial_documents',v_candidate.document_id,null);
  v_reconciliation_id := (v_result#>>'{reconciliation,id}')::uuid;
  if v_reconciliation_id is null then raise exception 'Reconciliation could not be started.'; end if;
  perform public.financial_reconciliation_action('add_item',p_actor,v_reconciliation_id,'import_cgd_extrato_ordem',v_candidate.bank_id,null);
  select r.difference_amount, r.matching_source_rules into strict v_actual_difference, v_actual_rules
    from public.financial_reconciliations r where r.id = v_reconciliation_id for update;
  if v_actual_difference is distinct from v_difference or pg_catalog.abs(v_actual_difference) > v_run.difference_allowed
     or (select count(*) from pg_catalog.jsonb_array_elements(v_actual_rules) rule
         where rule->>'sourceType' = 'import_cgd_extrato_ordem' and rule->>'operator' = '+') <> 1 then
    raise exception 'AI proposal difference or source rule changed.';
  end if;
  if v_difference = 0 then
    perform public.financial_reconciliation_action('complete',p_actor,v_reconciliation_id,null,null,null);
  else
    perform public.financial_reconciliation_action('force_complete',p_actor,v_reconciliation_id,null,null,pg_catalog.btrim(p_comment));
  end if;
  insert into public.financial_reconciliation_audit(reconciliation_id,action,actor,comment,difference_amount,metadata)
  values(v_reconciliation_id,'automatic_complete',p_actor,nullif(pg_catalog.btrim(p_comment),''),v_difference,
    pg_catalog.jsonb_build_object('ruleKey','ai_financial_documents_cgd_bank_statement','ruleVersion',1,'trigger','manual',
      'runId',v_run.id,'candidateId',v_candidate.id,'explanation',v_candidate.reason,
      'maxDifferenceDays',v_run.max_difference_days,'differenceAllowed',v_run.difference_allowed));
  update public.financial_reconciliation_ai_run_candidates set status = 'completed', reconciliation_id = v_reconciliation_id where id = v_candidate.id;
  return pg_catalog.jsonb_build_object('status','completed','reconciliationId',v_reconciliation_id);
end;
$$;
revoke all on function public.execute_financial_reconciliation_ai_proposal(uuid,text,text) from public, anon, authenticated, service_role;
grant execute on function public.execute_financial_reconciliation_ai_proposal(uuid,text,text) to service_role;
