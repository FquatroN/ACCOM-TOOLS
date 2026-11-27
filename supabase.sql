-- Run in Supabase SQL editor

create extension if not exists pgcrypto;

create table if not exists public.communications (
  id uuid primary key default gen_random_uuid(),
  date date not null,
  time time not null,
  person text not null,
  status text not null default 'Open',
  category text not null default 'Information',
  message text not null,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.lost_found (
  id uuid primary key default gen_random_uuid(),
  item_number bigint generated always as identity unique,
  who_found text not null default '',
  who_recorded text not null default '',
  location_found text not null default '',
  object_description text not null default '',
  notes text not null default '',
  stored_location text not null default 'Receção',
  status text not null default 'Open',
  closed_at timestamptz,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

alter table public.communications
  add column if not exists updated_at timestamptz not null default now();

update public.communications
set updated_at = coalesce(updated_at, created_at, now())
where updated_at is null;

create or replace function public.set_updated_at()
returns trigger
language plpgsql
as $$
begin
  new.updated_at = now();
  return new;
end;
$$;

drop trigger if exists communications_set_updated_at on public.communications;
create trigger communications_set_updated_at
before update on public.communications
for each row execute function public.set_updated_at();

drop trigger if exists lost_found_set_updated_at on public.lost_found;
create trigger lost_found_set_updated_at
before update on public.lost_found
for each row execute function public.set_updated_at();

create table if not exists public.app_settings (
  id uuid primary key default gen_random_uuid(),
  setting_key text not null unique,
  payload jsonb not null default '{}'::jsonb,
  updated_at timestamptz not null default now()
);

create table if not exists public.app_profiles (
  id uuid primary key default gen_random_uuid(),
  name text not null unique,
  app_features jsonb not null default '[]'::jsonb,
  settings_features jsonb not null default '[]'::jsonb,
  created_at timestamptz not null default now()
);

create table if not exists public.user_profile_assignments (
  user_id uuid primary key,
  profile_id uuid not null references public.app_profiles(id) on delete restrict,
  created_at timestamptz not null default now()
);

create table if not exists public.group_proposals (
  id uuid primary key default gen_random_uuid(),
  reservation_number text not null default '',
  creation_date date not null default current_date,
  name text not null,
  email text not null,
  check_in date not null,
  check_out date not null,
  guests integer not null check (guests between 1 and 60),
  guest_groups jsonb not null default '[]'::jsonb,
  room_items jsonb not null default '[]'::jsonb,
  total_value numeric(12, 2) not null default 0,
  option_date date,
  status text not null default 'Proposal',
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.services (
  id uuid primary key default gen_random_uuid(),
  request_number bigint generated always as identity unique,
  service_type text not null,
  customer_name text not null,
  customer_email text not null default '',
  customer_phone text not null default '',
  pax integer not null check (pax between 1 and 60),
  notes text not null default '',
  service_date date not null,
  service_time time not null,
  pickup_location text not null default '',
  dropoff_location text not null default '',
  flight_number text not null default '',
  has_return boolean not null default false,
  return_pickup_location text not null default '',
  return_dropoff_location text not null default '',
  return_date date,
  return_time time,
  return_flight_number text not null default '',
  price numeric(12, 2) not null default 0,
  status text not null default 'Submitted',
  provider_user_id uuid,
  provider_email text not null default '',
  audit_log jsonb not null default '[]'::jsonb,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.shopping_orders (
  id uuid primary key default gen_random_uuid(),
  order_number bigint generated always as identity unique,
  status text not null default 'open',
  submitted_by_name text not null default '',
  submitted_by_user_email text not null default '',
  submitted_at timestamptz,
  notes text not null default '',
  reopened_from_id uuid references public.shopping_orders(id) on delete set null,
  items jsonb not null default '[]'::jsonb,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.bakery_orders (
  id uuid primary key default gen_random_uuid(),
  order_number bigint generated always as identity unique,
  status text not null default 'open',
  order_date date not null default current_date,
  target_dates jsonb not null default '[]'::jsonb,
  days jsonb not null default '[]'::jsonb,
  generated_text text not null default '',
  submitted_by_name text not null default '',
  submitted_by_user_email text not null default '',
  submitted_at timestamptz,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.laundry_records (
  id uuid primary key default gen_random_uuid(),
  property text not null,
  record_date date not null,
  received_date date not null,
  sent_items jsonb not null default '{}'::jsonb,
  received_items jsonb not null default '{}'::jsonb,
  received_weight_kg numeric(12, 2) not null default 0,
  notes text not null default '',
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  constraint laundry_records_property_date_unique unique (property, record_date)
);

create table if not exists public.hours_register_records (
  id uuid primary key default gen_random_uuid(),
  person text not null,
  record_date date not null,
  start_time time not null,
  finish_time time not null,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  constraint hours_register_records_unique unique (person, record_date, start_time, finish_time)
);

alter table public.laundry_records
  add column if not exists received_date date;

update public.laundry_records
set received_date = coalesce(received_date, record_date + integer '2')
where received_date is null;

alter table public.shopping_orders
add column if not exists notes text not null default '';

create unique index if not exists shopping_orders_single_open_unique
on public.shopping_orders (status)
where status = 'open';

create unique index if not exists bakery_orders_single_open_unique
on public.bakery_orders (status)
where status = 'open';

drop trigger if exists group_proposals_set_updated_at on public.group_proposals;
create trigger group_proposals_set_updated_at
before update on public.group_proposals
for each row execute function public.set_updated_at();

drop trigger if exists services_set_updated_at on public.services;
create trigger services_set_updated_at
before update on public.services
for each row execute function public.set_updated_at();

drop trigger if exists shopping_orders_set_updated_at on public.shopping_orders;
create trigger shopping_orders_set_updated_at
before update on public.shopping_orders
for each row execute function public.set_updated_at();

drop trigger if exists bakery_orders_set_updated_at on public.bakery_orders;
create trigger bakery_orders_set_updated_at
before update on public.bakery_orders
for each row execute function public.set_updated_at();

drop trigger if exists laundry_records_set_updated_at on public.laundry_records;
create trigger laundry_records_set_updated_at
before update on public.laundry_records
for each row execute function public.set_updated_at();

drop trigger if exists hours_register_records_set_updated_at on public.hours_register_records;
create trigger hours_register_records_set_updated_at
before update on public.hours_register_records
for each row execute function public.set_updated_at();

create table if not exists public.properties (
  id uuid primary key default gen_random_uuid(),
  name text not null unique,
  active boolean not null default true,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.review_import_runs (
  id uuid primary key default gen_random_uuid(),
  property_id uuid not null references public.properties(id) on delete restrict,
  source text not null,
  file_name text not null default '',
  file_type text not null default '',
  upload_kind text not null default 'csv',
  status text not null default 'uploaded',
  row_count_detected integer not null default 0,
  row_count_imported integer not null default 0,
  error_summary text not null default '',
  created_by uuid,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.review_import_staging (
  id uuid primary key default gen_random_uuid(),
  import_run_id uuid not null references public.review_import_runs(id) on delete cascade,
  property_id uuid not null references public.properties(id) on delete restrict,
  source text not null,
  source_review_id text not null default '',
  source_reservation_id text not null default '',
  review_date date,
  reviewer_name text not null default '',
  reviewer_country text not null default '',
  language text not null default '',
  rating_raw numeric(8, 2),
  rating_scale numeric(8, 2),
  rating_normalized_100 numeric(8, 2),
  title text not null default '',
  positive_review_text text not null default '',
  negative_review_text text not null default '',
  body text not null default '',
  subscores jsonb not null default '{}'::jsonb,
  host_reply_text text not null default '',
  host_reply_date date,
  raw_text text not null default '',
  parse_confidence numeric(5, 2),
  dedupe_fingerprint text not null default '',
  warning_flags jsonb not null default '[]'::jsonb,
  raw_payload jsonb not null default '{}'::jsonb,
  selected_for_import boolean not null default true,
  is_valid boolean not null default true,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.reviews (
  id uuid primary key default gen_random_uuid(),
  property_id uuid not null references public.properties(id) on delete restrict,
  import_run_id uuid references public.review_import_runs(id) on delete set null,
  source text not null,
  source_review_id text not null default '',
  source_reservation_id text not null default '',
  review_date date,
  reviewer_name text not null default '',
  reviewer_country text not null default '',
  language text not null default '',
  rating_raw numeric(8, 2),
  rating_scale numeric(8, 2),
  rating_normalized_100 numeric(8, 2),
  title text not null default '',
  positive_review_text text not null default '',
  negative_review_text text not null default '',
  body text not null default '',
  subscores jsonb not null default '{}'::jsonb,
  host_reply_text text not null default '',
  host_reply_date date,
  raw_text text not null default '',
  parse_confidence numeric(5, 2),
  dedupe_fingerprint text not null default '',
  raw_payload jsonb not null default '{}'::jsonb,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create unique index if not exists reviews_source_source_review_id_unique
on public.reviews (source, source_review_id)
where source_review_id <> '';

create unique index if not exists reviews_dedupe_fingerprint_unique
on public.reviews (dedupe_fingerprint)
where dedupe_fingerprint <> '';

alter table public.review_import_staging
  add column if not exists source_reservation_id text not null default '',
  add column if not exists positive_review_text text not null default '',
  add column if not exists negative_review_text text not null default '',
  add column if not exists subscores jsonb not null default '{}'::jsonb;

alter table public.reviews
  add column if not exists source_reservation_id text not null default '',
  add column if not exists positive_review_text text not null default '',
  add column if not exists negative_review_text text not null default '',
  add column if not exists subscores jsonb not null default '{}'::jsonb;

drop trigger if exists properties_set_updated_at on public.properties;
create trigger properties_set_updated_at
before update on public.properties
for each row execute function public.set_updated_at();

drop trigger if exists review_import_runs_set_updated_at on public.review_import_runs;
create trigger review_import_runs_set_updated_at
before update on public.review_import_runs
for each row execute function public.set_updated_at();

drop trigger if exists review_import_staging_set_updated_at on public.review_import_staging;
create trigger review_import_staging_set_updated_at
before update on public.review_import_staging
for each row execute function public.set_updated_at();

drop trigger if exists reviews_set_updated_at on public.reviews;
create trigger reviews_set_updated_at
before update on public.reviews
for each row execute function public.set_updated_at();

alter table public.communications enable row level security;
alter table public.lost_found enable row level security;
alter table public.app_settings enable row level security;
alter table public.app_profiles enable row level security;
alter table public.user_profile_assignments enable row level security;
alter table public.group_proposals enable row level security;
alter table public.services enable row level security;
alter table public.shopping_orders enable row level security;
alter table public.bakery_orders enable row level security;
alter table public.laundry_records enable row level security;
alter table public.hours_register_records enable row level security;
alter table public.properties enable row level security;
alter table public.review_import_runs enable row level security;
alter table public.review_import_staging enable row level security;
alter table public.reviews enable row level security;

-- Clean reset: remove any existing policies on this table (including old custom names)
do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'group_proposals'
  loop
    execute format('drop policy if exists %I on public.group_proposals', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'shopping_orders'
  loop
    execute format('drop policy if exists %I on public.shopping_orders', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'services'
  loop
    execute format('drop policy if exists %I on public.services', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'communications'
  loop
    execute format('drop policy if exists %I on public.communications', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'properties'
  loop
    execute format('drop policy if exists %I on public.properties', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'review_import_runs'
  loop
    execute format('drop policy if exists %I on public.review_import_runs', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'review_import_staging'
  loop
    execute format('drop policy if exists %I on public.review_import_staging', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'reviews'
  loop
    execute format('drop policy if exists %I on public.reviews', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'app_settings'
  loop
    execute format('drop policy if exists %I on public.app_settings', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'app_profiles'
  loop
    execute format('drop policy if exists %I on public.app_profiles', p.policyname);
  end loop;
end
$$;

do $$
declare
  p record;
begin
  for p in
    select policyname
    from pg_policies
    where schemaname = 'public'
      and tablename = 'user_profile_assignments'
  loop
    execute format('drop policy if exists %I on public.user_profile_assignments', p.policyname);
  end loop;
end
$$;

-- Ensure authenticated users can access the table at the SQL permission layer
grant usage on schema public to authenticated;
grant select, insert, update, delete on table public.communications to authenticated;
grant select, insert, update, delete on table public.lost_found to authenticated;
grant select, insert, update, delete on table public.app_settings to authenticated;
grant select, insert, update, delete on table public.app_profiles to authenticated;
grant select, insert, update, delete on table public.user_profile_assignments to authenticated;
grant select, insert, update, delete on table public.group_proposals to authenticated;
grant select, insert, update, delete on table public.services to authenticated;
grant select, insert, update, delete on table public.shopping_orders to authenticated;
grant select, insert, update, delete on table public.bakery_orders to authenticated;
grant select, insert, update, delete on table public.laundry_records to authenticated;
grant select, insert, update, delete on table public.hours_register_records to authenticated;
grant select, insert, update, delete on table public.properties to authenticated;
grant select, insert, update, delete on table public.review_import_runs to authenticated;
grant select, insert, update, delete on table public.review_import_staging to authenticated;
grant select, insert, update, delete on table public.reviews to authenticated;
grant usage on schema public to anon;
grant select, insert, update, delete on table public.communications to anon;
grant select, insert, update, delete on table public.lost_found to anon;
grant select, insert, update, delete on table public.app_settings to anon;
grant select, insert, update, delete on table public.app_profiles to anon;
grant select, insert, update, delete on table public.user_profile_assignments to anon;
grant select, insert, update, delete on table public.group_proposals to anon;
grant select, insert, update, delete on table public.services to anon;
grant select, insert, update, delete on table public.shopping_orders to anon;
grant select, insert, update, delete on table public.bakery_orders to anon;
grant select, insert, update, delete on table public.laundry_records to anon;
grant select, insert, update, delete on table public.hours_register_records to anon;
grant select, insert, update, delete on table public.properties to anon;
grant select, insert, update, delete on table public.review_import_runs to anon;
grant select, insert, update, delete on table public.review_import_staging to anon;
grant select, insert, update, delete on table public.reviews to anon;

-- Profile changes and review deletions are restricted to server-side APIs.
revoke delete on table public.reviews from public, anon, authenticated;
revoke insert, update, delete on table public.app_profiles, public.user_profile_assignments from public, anon, authenticated;

-- Authenticated-only access
create policy "communications_select_authenticated"
on public.communications
for select
to public
using (auth.uid() is not null);

create policy "communications_insert_authenticated"
on public.communications
for insert
to public
with check (auth.uid() is not null);

create policy "communications_update_authenticated"
on public.communications
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "communications_delete_authenticated"
on public.communications
for delete
to public
using (auth.uid() is not null);

drop policy if exists "lost_found_select_authenticated" on public.lost_found;
drop policy if exists "lost_found_insert_authenticated" on public.lost_found;
drop policy if exists "lost_found_update_authenticated" on public.lost_found;
drop policy if exists "lost_found_delete_authenticated" on public.lost_found;

create policy "lost_found_select_authenticated"
on public.lost_found
for select
to public
using (auth.uid() is not null);

create policy "lost_found_insert_authenticated"
on public.lost_found
for insert
to public
with check (auth.uid() is not null);

create policy "lost_found_update_authenticated"
on public.lost_found
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "lost_found_delete_authenticated"
on public.lost_found
for delete
to public
using (auth.uid() is not null);

create policy "services_select_authenticated"
on public.services
for select
to public
using (auth.uid() is not null);

create policy "services_insert_authenticated"
on public.services
for insert
to public
with check (auth.uid() is not null);

create policy "services_update_authenticated"
on public.services
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "services_delete_authenticated"
on public.services
for delete
to public
using (auth.uid() is not null);

create policy "shopping_orders_select_authenticated"
on public.shopping_orders
for select
to public
using (auth.uid() is not null);

create policy "shopping_orders_insert_authenticated"
on public.shopping_orders
for insert
to public
with check (auth.uid() is not null);

create policy "shopping_orders_update_authenticated"
on public.shopping_orders
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "shopping_orders_delete_authenticated"
on public.shopping_orders
for delete
to public
using (auth.uid() is not null);

drop policy if exists "bakery_orders_select_authenticated" on public.bakery_orders;
drop policy if exists "bakery_orders_insert_authenticated" on public.bakery_orders;
drop policy if exists "bakery_orders_update_authenticated" on public.bakery_orders;
drop policy if exists "bakery_orders_delete_authenticated" on public.bakery_orders;

create policy "bakery_orders_select_authenticated"
on public.bakery_orders
for select
to public
using (auth.uid() is not null);

create policy "bakery_orders_insert_authenticated"
on public.bakery_orders
for insert
to public
with check (auth.uid() is not null);

create policy "bakery_orders_update_authenticated"
on public.bakery_orders
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "bakery_orders_delete_authenticated"
on public.bakery_orders
for delete
to public
using (auth.uid() is not null);

drop policy if exists "laundry_records_select_authenticated" on public.laundry_records;
drop policy if exists "laundry_records_insert_authenticated" on public.laundry_records;
drop policy if exists "laundry_records_update_authenticated" on public.laundry_records;
drop policy if exists "laundry_records_delete_authenticated" on public.laundry_records;

create policy "laundry_records_select_authenticated"
on public.laundry_records
for select
to public
using (auth.uid() is not null);

create policy "laundry_records_insert_authenticated"
on public.laundry_records
for insert
to public
with check (auth.uid() is not null);

create policy "laundry_records_update_authenticated"
on public.laundry_records
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "laundry_records_delete_authenticated"
on public.laundry_records
for delete
to public
using (auth.uid() is not null);

drop policy if exists "hours_register_records_select_authenticated" on public.hours_register_records;
drop policy if exists "hours_register_records_insert_authenticated" on public.hours_register_records;
drop policy if exists "hours_register_records_update_authenticated" on public.hours_register_records;
drop policy if exists "hours_register_records_delete_authenticated" on public.hours_register_records;

create policy "hours_register_records_select_authenticated"
on public.hours_register_records
for select
to public
using (auth.uid() is not null);

create policy "hours_register_records_insert_authenticated"
on public.hours_register_records
for insert
to public
with check (auth.uid() is not null);

create policy "hours_register_records_update_authenticated"
on public.hours_register_records
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "hours_register_records_delete_authenticated"
on public.hours_register_records
for delete
to public
using (auth.uid() is not null);

create policy "app_settings_select_authenticated"
on public.app_settings
for select
to public
using (auth.uid() is not null);

create policy "app_settings_insert_authenticated"
on public.app_settings
for insert
to public
with check (auth.uid() is not null);

create policy "app_settings_update_authenticated"
on public.app_settings
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "app_settings_delete_authenticated"
on public.app_settings
for delete
to public
using (auth.uid() is not null);

create policy "app_profiles_select_authenticated"
on public.app_profiles
for select
to public
using (auth.uid() is not null);

create policy "app_profiles_insert_authenticated"
on public.app_profiles
for insert
to public
with check (auth.uid() is not null);

create policy "app_profiles_update_authenticated"
on public.app_profiles
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "app_profiles_delete_authenticated"
on public.app_profiles
for delete
to public
using (auth.uid() is not null);

create policy "user_profile_assignments_select_authenticated"
on public.user_profile_assignments
for select
to public
using (auth.uid() is not null);

create policy "user_profile_assignments_insert_authenticated"
on public.user_profile_assignments
for insert
to public
with check (auth.uid() is not null);

create policy "user_profile_assignments_update_authenticated"
on public.user_profile_assignments
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "user_profile_assignments_delete_authenticated"
on public.user_profile_assignments
for delete
to public
using (auth.uid() is not null);

create policy "group_proposals_select_authenticated"
on public.group_proposals
for select
to public
using (auth.uid() is not null);

create policy "group_proposals_insert_authenticated"
on public.group_proposals
for insert
to public
with check (auth.uid() is not null);

create policy "group_proposals_update_authenticated"
on public.group_proposals
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "group_proposals_delete_authenticated"
on public.group_proposals
for delete
to public
using (auth.uid() is not null);

create policy "properties_select_authenticated"
on public.properties
for select
to public
using (auth.uid() is not null);

create policy "properties_insert_authenticated"
on public.properties
for insert
to public
with check (auth.uid() is not null);

create policy "properties_update_authenticated"
on public.properties
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "properties_delete_authenticated"
on public.properties
for delete
to public
using (auth.uid() is not null);

create policy "review_import_runs_select_authenticated"
on public.review_import_runs
for select
to public
using (auth.uid() is not null);

create policy "review_import_runs_insert_authenticated"
on public.review_import_runs
for insert
to public
with check (auth.uid() is not null);

create policy "review_import_runs_update_authenticated"
on public.review_import_runs
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "review_import_runs_delete_authenticated"
on public.review_import_runs
for delete
to public
using (auth.uid() is not null);

create policy "review_import_staging_select_authenticated"
on public.review_import_staging
for select
to public
using (auth.uid() is not null);

create policy "review_import_staging_insert_authenticated"
on public.review_import_staging
for insert
to public
with check (auth.uid() is not null);

create policy "review_import_staging_update_authenticated"
on public.review_import_staging
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "review_import_staging_delete_authenticated"
on public.review_import_staging
for delete
to public
using (auth.uid() is not null);

create policy "reviews_select_authenticated"
on public.reviews
for select
to public
using (auth.uid() is not null);

create policy "reviews_insert_authenticated"
on public.reviews
for insert
to public
with check (auth.uid() is not null);

create policy "reviews_update_authenticated"
on public.reviews
for update
to public
using (auth.uid() is not null)
with check (auth.uid() is not null);

create policy "reviews_delete_authenticated"
on public.reviews
for delete
to public
using (auth.uid() is not null);

insert into public.app_profiles (name, app_features, settings_features)
values ('Administrator', '["communications","lost-found","reviews","groups","services","shopping","hours","bakery","laundry"]'::jsonb, '["communications","reviews","groups","services","shopping","hours","bakery","laundry","admin-users"]'::jsonb)
on conflict (name) do nothing;

update public.app_profiles
set
  app_features = (
    case when app_features ? 'groups' then app_features else app_features || '["groups"]'::jsonb end
  ) || case when app_features ? 'services' then '[]'::jsonb else '["services"]'::jsonb end
    || case when app_features ? 'lost-found' then '[]'::jsonb else '["lost-found"]'::jsonb end
    || case when app_features ? 'shopping' then '[]'::jsonb else '["shopping"]'::jsonb end
    || case when app_features ? 'hours' then '[]'::jsonb else '["hours"]'::jsonb end
    || case when app_features ? 'bakery' then '[]'::jsonb else '["bakery"]'::jsonb end
    || case when app_features ? 'laundry' then '[]'::jsonb else '["laundry"]'::jsonb end,
  settings_features = (case when settings_features ? 'groups' then settings_features else settings_features || '["groups"]'::jsonb end) || case when settings_features ? 'services' then '[]'::jsonb else '["services"]'::jsonb end
    || case when settings_features ? 'shopping' then '[]'::jsonb else '["shopping"]'::jsonb end
    || case when settings_features ? 'hours' then '[]'::jsonb else '["hours"]'::jsonb end
    || case when settings_features ? 'bakery' then '[]'::jsonb else '["bakery"]'::jsonb end
    || case when settings_features ? 'laundry' then '[]'::jsonb else '["laundry"]'::jsonb end
where name = 'Administrator';

insert into public.laundry_records (
  id,
  property,
  record_date,
  received_date,
  sent_items,
  received_items,
  received_weight_kg,
  notes,
  created_at,
  updated_at
)
select
  case
    when coalesce(item ->> 'id', '') ~* '^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$'
      then (item ->> 'id')::uuid
    else gen_random_uuid()
  end,
  coalesce(nullif(item ->> 'property', ''), 'Hostel'),
  (item ->> 'date')::date,
  coalesce(nullif(item ->> 'receivedDate', '')::date, ((item ->> 'date')::date + integer '2')),
  coalesce(item -> 'sentItems', '{}'::jsonb),
  coalesce(item -> 'receivedItems', '{}'::jsonb),
  coalesce(nullif(item ->> 'receivedWeightKg', '')::numeric, 0),
  coalesce(item ->> 'notes', ''),
  coalesce(nullif(item ->> 'createdAt', '')::timestamptz, now()),
  coalesce(nullif(item ->> 'updatedAt', '')::timestamptz, now())
from public.app_settings settings
cross join lateral jsonb_array_elements(coalesce(settings.payload -> 'records', '[]'::jsonb)) item
where settings.setting_key = 'laundry_control'
  and nullif(item ->> 'date', '') is not null
  and (item ->> 'date')::date <= current_date
on conflict (property, record_date) do update
set
  received_date = excluded.received_date,
  sent_items = excluded.sent_items,
  received_items = excluded.received_items,
  received_weight_kg = excluded.received_weight_kg,
  notes = excluded.notes,
  updated_at = excluded.updated_at;

update public.app_settings
set payload = jsonb_set(
  payload,
  '{records}',
  coalesce(
    (
      select jsonb_agg(item)
      from jsonb_array_elements(coalesce(payload -> 'records', '[]'::jsonb)) item
      where nullif(item ->> 'date', '') is not null
        and (item ->> 'date')::date <= current_date
    ),
    '[]'::jsonb
  ),
  true
)
where setting_key = 'laundry_control';

insert into public.hours_register_records (
  person,
  record_date,
  start_time,
  finish_time
)
values
  ('Fernanda Pereira', '2026-01-02', '10:50', '16:00'),
  ('Fernanda Pereira', '2026-01-05', '11:00', '17:40'),
  ('Fernanda Pereira', '2026-01-07', '10:30', '16:00'),
  ('Fernanda Pereira', '2026-01-10', '10:55', '16:10'),
  ('Fernanda Pereira', '2026-01-11', '11:00', '16:00'),
  ('Fernanda Pereira', '2026-01-12', '11:20', '16:20'),
  ('Fernanda Pereira', '2026-01-15', '10:07', '14:50'),
  ('Fernanda Pereira', '2026-01-16', '09:00', '13:30'),
  ('Fernanda Pereira', '2026-01-18', '09:30', '14:15'),
  ('Fernanda Pereira', '2026-01-19', '10:00', '14:00'),
  ('Fernanda Pereira', '2026-01-20', '10:05', '15:30'),
  ('Fernanda Pereira', '2026-01-21', '10:40', '14:30'),
  ('Fernanda Pereira', '2026-01-26', '10:41', '14:45'),
  ('Fernanda Pereira', '2026-01-30', '11:00', '15:30'),
  ('Fernanda Pereira', '2026-01-31', '10:40', '16:00'),
  ('Fernanda Pereira', '2026-02-01', '11:00', '17:40'),
  ('Fernanda Pereira', '2026-02-02', '09:45', '14:35'),
  ('Fernanda Pereira', '2026-02-05', '10:46', '14:45'),
  ('Fernanda Pereira', '2026-02-09', '11:25', '12:45'),
  ('Fernanda Pereira', '2026-02-10', '11:00', '14:20'),
  ('Fernanda Pereira', '2026-02-14', '11:00', '13:18'),
  ('Fernanda Pereira', '2026-02-15', '11:00', '14:10'),
  ('Fernanda Pereira', '2026-02-16', '08:10', '12:05'),
  ('Fernanda Pereira', '2026-02-17', '09:45', '15:04'),
  ('Fernanda Pereira', '2026-02-18', '10:20', '13:20'),
  ('Fernanda Pereira', '2026-02-20', '11:00', '16:25'),
  ('Fernanda Pereira', '2026-02-22', '10:45', '15:05'),
  ('Fernanda Pereira', '2026-02-24', '11:00', '16:10'),
  ('Fernanda Pereira', '2026-02-27', '10:50', '15:00'),
  ('Fernanda Pereira', '2026-02-28', '10:50', '15:25'),
  ('Fernanda Pereira', '2026-03-02', '10:00', '14:50'),
  ('Fernanda Pereira', '2026-03-05', '09:45', '14:15'),
  ('Fernanda Pereira', '2026-03-06', '09:45', '14:40'),
  ('Fernanda Pereira', '2026-03-07', '09:45', '13:05'),
  ('Fernanda Pereira', '2026-03-08', '10:30', '16:20'),
  ('Fernanda Pereira', '2026-03-11', '10:00', '15:10'),
  ('Fernanda Pereira', '2026-03-12', '09:40', '15:15'),
  ('Fernanda Pereira', '2026-03-14', '11:00', '14:00'),
  ('Fernanda Pereira', '2026-03-15', '11:00', '15:25'),
  ('Fernanda Pereira', '2026-03-18', '10:25', '15:57'),
  ('Fernanda Pereira', '2026-03-19', '10:58', '15:50'),
  ('Fernanda Pereira', '2026-03-21', '11:00', '15:32'),
  ('Fernanda Pereira', '2026-03-22', '10:30', '15:23'),
  ('Fernanda Pereira', '2026-03-24', '10:30', '14:40'),
  ('Fernanda Pereira', '2026-03-25', '11:00', '14:00'),
  ('Fernanda Pereira', '2026-03-31', '11:00', '15:00'),
  ('Fernanda Pereira', '2026-04-01', '10:50', '14:50'),
  ('Fernanda Pereira', '2026-04-02', '11:00', '16:10'),
  ('Fernanda Pereira', '2026-04-04', '10:40', '14:35'),
  ('Fernanda Pereira', '2026-04-05', '09:08', '12:43'),
  ('Fernanda Pereira', '2026-04-06', '10:20', '15:40'),
  ('Fernanda Pereira', '2026-04-09', '10:40', '14:59'),
  ('Fernanda Pereira', '2026-04-11', '11:00', '15:50'),
  ('Fernanda Pereira', '2026-04-12', '11:00', '15:00'),
  ('Fernanda Pereira', '2026-04-13', '11:40', '14:50'),
  ('Fernanda Pereira', '2026-04-15', '11:00', '13:40'),
  ('Fernanda Pereira', '2026-04-16', '11:00', '16:05'),
  ('Fernanda Pereira', '2026-04-21', '10:58', '15:51'),
  ('Fernanda Pereira', '2026-04-23', '09:10', '14:00'),
  ('Fernanda Pereira', '2026-04-24', '10:00', '15:00'),
  ('Fernanda Pereira', '2026-04-26', '11:00', '15:41'),
  ('Fernanda Pereira', '2026-04-27', '11:10', '13:31'),
  ('Fernanda Pereira', '2026-04-28', '10:00', '14:40'),
  ('Fernanda Pereira', '2026-04-30', '09:30', '13:37'),
  ('Fernanda Pereira', '2026-05-01', '11:00', '15:15'),
  ('Fernanda Pereira', '2026-05-03', '10:45', '15:36'),
  ('Fernanda Pereira', '2026-05-04', '10:20', '14:30')
on conflict (person, record_date, start_time, finish_time) do nothing;

insert into public.hours_register_records (
  id,
  person,
  record_date,
  start_time,
  finish_time,
  created_at,
  updated_at
)
select
  case
    when coalesce(item ->> 'id', '') ~* '^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$'
      then (item ->> 'id')::uuid
    else gen_random_uuid()
  end,
  coalesce(nullif(item ->> 'person', ''), 'Fernanda Pereira'),
  (item ->> 'date')::date,
  (item ->> 'start')::time,
  (item ->> 'finish')::time,
  coalesce(nullif(item ->> 'createdAt', '')::timestamptz, now()),
  coalesce(nullif(item ->> 'updatedAt', '')::timestamptz, now())
from public.app_settings settings
cross join lateral jsonb_array_elements(coalesce(settings.payload -> 'records', '[]'::jsonb)) item
where settings.setting_key = 'hours_register'
  and nullif(item ->> 'date', '') is not null
  and nullif(item ->> 'start', '') is not null
  and nullif(item ->> 'finish', '') is not null
on conflict (person, record_date, start_time, finish_time) do nothing;

insert into public.app_profiles (name, app_features, settings_features)
values ('Service Provider', '["services"]'::jsonb, '[]'::jsonb)
on conflict (name) do nothing;

insert into public.properties (name)
values ('Lisboa Central Hostel'), ('Cruz Apartments')
on conflict (name) do nothing;

-- One-time repair for Expedia/Hotels.com imports.
-- Hotels.com is now treated as Expedia; keep the original brand in the review text.
update public.reviews
set
  source = 'expedia',
  body = case
    when coalesce(body, '') ilike '%Brand type:%' then body
    when coalesce(body, '') = '' then 'Brand type: Hotels'
    else trim(body || E'\n\nBrand type: Hotels')
  end
where source = 'hotels';

update public.reviews
set body = case
  when coalesce(body, '') ilike '%Brand type:%' then body
  when coalesce(body, '') = '' then 'Brand type: ' || coalesce(raw_payload->>'brandType', raw_payload->'row'->>1)
  else trim(body || E'\n\nBrand type: ' || coalesce(raw_payload->>'brandType', raw_payload->'row'->>1))
end
where source = 'expedia'
  and coalesce(raw_payload->>'brandType', raw_payload->'row'->>1, '') <> ''
  and coalesce(body, '') not ilike '%Brand type:%';
