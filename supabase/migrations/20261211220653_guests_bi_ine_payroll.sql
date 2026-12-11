-- Monthly payroll aggregates only; individual employee data is never stored.
create table if not exists public.guests_bi_ine_payroll (
  month date primary key check (extract(day from month) = 1),
  remuneration numeric check (remuneration >= 0),
  charges numeric check (charges >= 0),
  other numeric check (other >= 0),
  updated_at timestamptz not null default now(),
  check (remuneration is not null or charges is not null or other is not null)
);
alter table public.guests_bi_ine_payroll enable row level security;
revoke all on table public.guests_bi_ine_payroll from public, anon, authenticated;
grant select, insert, update on public.guests_bi_ine_payroll to service_role;

create or replace function public.replace_guests_bi_ine_payroll(p_months jsonb)
returns void language plpgsql security invoker set search_path = public, pg_temp as $$
declare item jsonb; parsed_month date;
begin
  if jsonb_typeof(p_months) is distinct from 'array' or jsonb_array_length(p_months) = 0 then
    raise exception 'Payroll months must be a nonempty array';
  end if;
  if (select count(*) <> count(distinct value->>'month') from jsonb_array_elements(p_months)) then
    raise exception 'Duplicate payroll month';
  end if;
  for item in select value from jsonb_array_elements(p_months) loop
    if coalesce(item->>'month','') !~ '^\d{4}-(0[1-9]|1[0-2])$' then raise exception 'Invalid payroll month'; end if;
    parsed_month := (item->>'month' || '-01')::date;
    if exists (select 1 from unnest(array['remuneration','charges','other']) k where
      item->k is not null and jsonb_typeof(item->k) not in ('number','null')) then raise exception 'Invalid payroll value'; end if;
    insert into public.guests_bi_ine_payroll (month, remuneration, charges, other)
    values (parsed_month, (item->>'remuneration')::numeric, (item->>'charges')::numeric, (item->>'other')::numeric)
    on conflict (month) do update set remuneration=excluded.remuneration, charges=excluded.charges,
      other=excluded.other, updated_at=now();
  end loop;
end $$;
revoke all on function public.replace_guests_bi_ine_payroll(jsonb) from public, anon, authenticated;
grant execute on function public.replace_guests_bi_ine_payroll(jsonb) to service_role;

-- Availability uses the same item classification and booking-property rules as Results.
create or replace function public.guests_bi_ine_source_availability(p_month date, p_ha text)
returns table(occupancy_complete boolean, sales_present boolean, drinks_complete boolean)
language sql stable security invoker set search_path = public, pg_temp as $$
with bi_sale_config as (
  select distinct on (lower(btrim(coalesce(item->>'saleItem', item->>'sale_item', item->>'SALE_ITEM'))))
    coalesce(item->>'saleItem', item->>'sale_item', item->>'SALE_ITEM') as sale_item,
    coalesce(item->>'saleCategory', item->>'sale_category', item->>'SALE_CATEGORY') as sale_category
  from public.app_settings settings
  cross join lateral jsonb_array_elements((settings.payload::jsonb)->'saleItemCategories') item
  where settings.setting_key in ('bi_settings', 'bi-settings')
    and nullif(btrim(coalesce(item->>'saleItem', item->>'sale_item', item->>'SALE_ITEM')), '') is not null
  order by lower(btrim(coalesce(item->>'saleItem', item->>'sale_item', item->>'SALE_ITEM')))
), scoped_sales as (
  select sales.total, config.sale_category
  from public.import_fdm_sales sales
  left join bi_sale_config config on lower(btrim(config.sale_item)) = lower(btrim(sales.sale_item))
  left join lateral (
    select case when b.room_type ilike '%Cruz%' then 'A' else 'H' end as cc
    from public.import_fdm_bookings b where b.booking_number = sales.reservation_id
    order by b.created_at desc limit 1
  ) booking on true
  where sales.sale_date >= p_month and sales.sale_date < (p_month + interval '1 month')
    and coalesce(booking.cc, 'H') = p_ha
), scoped_occupancy as (
  select charge from public.import_fdm_occupancy_kpi
  where mes >= p_month and mes < (p_month + interval '1 month')
    and property = case when p_ha = 'H' then 'Hostel' else 'Apartamentos' end
)
select
  exists(select 1 from scoped_occupancy) and not exists(select 1 from scoped_occupancy where charge is null),
  exists(select 1 from scoped_sales),
  not exists(select 1 from scoped_sales where nullif(btrim(sale_category), '') is null or (lower(btrim(sale_category)) = 'drinks' and total is null));
$$;
revoke all on function public.guests_bi_ine_source_availability(date,text) from public, anon, authenticated;
grant execute on function public.guests_bi_ine_source_availability(date,text) to service_role;
