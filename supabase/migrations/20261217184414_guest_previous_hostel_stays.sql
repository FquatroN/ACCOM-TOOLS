-- Historical lookup indexes are partial to keep the guest-list load efficient.
create index if not exists guest_previous_hostel_name_birth_checkout_idx
  on public.guest_records (birth_date, lower(regexp_replace(btrim(name), '\s+', ' ', 'g')), check_out)
  where ha = 'H' and check_out is not null and name <> '';

create index if not exists guest_previous_hostel_document_birth_checkout_idx
  on public.guest_records (birth_date, lower(btrim(doc_number)), check_out)
  where ha = 'H' and check_out is not null and doc_number <> '';

create or replace function public.guest_previous_hostel_stays(p_guest_ids uuid[])
returns table (guest_id uuid, previous_stays bigint, last_checkout date)
language sql stable security invoker
set search_path = public, pg_temp
as $$
  with selected as (
    select id, birth_date, check_in,
      lower(regexp_replace(btrim(name), '\s+', ' ', 'g')) as name_key,
      lower(btrim(doc_number)) as doc_key
    from public.guest_records
    where id = any(p_guest_ids) and birth_date is not null and check_in is not null
      and cardinality(p_guest_ids) <= 200
  ), matches as (
    select s.id as target_id, p.id, p.check_out
    from selected s join public.guest_records p
      on p.birth_date = s.birth_date and p.ha = 'H' and p.name <> ''
      and s.name_key <> '' and lower(regexp_replace(btrim(p.name), '\s+', ' ', 'g')) = s.name_key
      and p.check_out is not null and p.check_out < s.check_in
      and p.check_out < (now() at time zone 'Europe/Lisbon')::date and p.id <> s.id
    union
    select s.id as target_id, p.id, p.check_out
    from selected s join public.guest_records p
      on p.birth_date = s.birth_date and p.ha = 'H' and p.doc_number <> ''
      and s.doc_key <> '' and lower(btrim(p.doc_number)) = s.doc_key
      and p.check_out is not null and p.check_out < s.check_in
      and p.check_out < (now() at time zone 'Europe/Lisbon')::date and p.id <> s.id
  )
  select target_id, count(*), max(check_out) from matches group by target_id;
$$;

revoke all on function public.guest_previous_hostel_stays(uuid[]) from public, anon, authenticated;
grant execute on function public.guest_previous_hostel_stays(uuid[]) to service_role;
