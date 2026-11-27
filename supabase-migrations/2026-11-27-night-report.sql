create table if not exists public.night_reports (
  id uuid primary key default gen_random_uuid(),
  report_date date not null unique,
  status text not null default 'open' check (status in ('open','submitted')),
  items jsonb not null default '[]'::jsonb,
  revision integer not null default 0,
  submitted_by_user_id uuid,
  submitted_by_email text not null default '',
  submitted_at timestamptz,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);
create unique index if not exists night_reports_one_open on public.night_reports ((status)) where status = 'open';
alter table public.night_reports enable row level security;
revoke all on table public.night_reports from public, anon, authenticated;
grant select, insert, update, delete on table public.night_reports to service_role;

create table if not exists public.night_report_settings (
  id boolean primary key default true check (id),
  payload jsonb not null,
  updated_at timestamptz not null default now()
);
alter table public.night_report_settings enable row level security;
revoke all on table public.night_report_settings from public, anon, authenticated;
grant select, insert, update, delete on table public.night_report_settings to service_role;

create table if not exists public.night_report_deliveries (
  id uuid primary key default gen_random_uuid(),
  report_id uuid not null references public.night_reports(id),
  revision integer not null,
  report_snapshot jsonb not null,
  recipients jsonb not null,
  status text not null default 'pending' check (status in ('pending', 'sending', 'sent', 'failed')),
  last_error text not null default '',
  provider_id text not null default '',
  claimed_at timestamptz,
  updated_at timestamptz not null default now(),
  unique(report_id, revision)
);
alter table public.night_report_deliveries enable row level security;
revoke all on table public.night_report_deliveries from public, anon, authenticated;
grant select, insert, update, delete on table public.night_report_deliveries to service_role;

create or replace function public.submit_night_report(p_id uuid, p_updated_at timestamptz, p_report_date date, p_items jsonb, p_user_id uuid, p_email text, p_recipients jsonb)
returns jsonb language plpgsql security definer set search_path = public as $$
declare r public.night_reports%rowtype;
begin
  update public.night_reports set report_date = p_report_date, items = p_items, status = 'submitted',
    revision = revision + 1, submitted_at = now(), submitted_by_user_id = p_user_id,
    submitted_by_email = p_email, updated_at = now()
  where id = p_id and status = 'open' and updated_at = p_updated_at returning * into r;
  if not found then return null; end if;
  insert into public.night_report_deliveries(report_id, revision, report_snapshot, recipients)
    values (r.id, r.revision, to_jsonb(r), p_recipients);
  return to_jsonb(r);
end $$;
revoke all on function public.submit_night_report(uuid,timestamptz,date,jsonb,uuid,text,jsonb) from public, anon, authenticated;
grant execute on function public.submit_night_report(uuid,timestamptz,date,jsonb,uuid,text,jsonb) to service_role;
