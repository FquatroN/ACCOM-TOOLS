-- Return only the grouped values needed by Guests BI, not individual stays.
create or replace function public.guests_bi_summary_data(p_ha text default null)
returns jsonb
language sql
stable
security invoker
set search_path = public, pg_temp
set statement_timeout = '30s'
as $$
  with source as materialized (
    select check_in, check_out, birth_date,
      coalesce(nullif(btrim(nationality), ''), nullif(btrim(nationality_code), ''), 'Unknown') as country
    from public.guest_records
    where check_in is not null
      and (p_ha is null or p_ha = '' or ha = p_ha)
  ), grouped as (
    select date_trunc('month', check_in)::date as check_in,
      country as nationality,
      count(*)::bigint as guest_count,
      sum(case when check_out is not null then greatest(check_out - check_in, 0) else 0 end)::bigint as total_nights,
      sum(case when check_out is not null then greatest(check_out - check_in - 7, 0) else 0 end)::bigint as exempt_7_days,
      sum(case when check_out is not null and birth_date is not null
                    and extract(year from age(check_in, birth_date)) < 13
               then greatest(check_out - check_in, 0) else 0 end)::bigint as exempt_13_year
    from source
    group by 1, 2
  ), months as (
    select distinct to_char(m.month, 'YYYY-MM') as value
    from source s
    cross join lateral generate_series(
      date_trunc('month', s.check_in),
      date_trunc('month', greatest(s.check_in, coalesce(s.check_out - 1, s.check_in))),
      interval '1 month'
    ) as m(month)
  )
  select jsonb_build_object(
    'rows', coalesce((select jsonb_agg(to_jsonb(g)) from grouped g), '[]'::jsonb),
    'months', coalesce((select jsonb_agg(value order by value desc) from months), '[]'::jsonb)
  );
$$;

revoke all on function public.guests_bi_summary_data(text) from public, anon, authenticated;
grant execute on function public.guests_bi_summary_data(text) to service_role;
