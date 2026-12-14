-- Database search for Communications. The API performs feature authorization.
create or replace function public.search_communications(
  p_search text default '', p_active boolean default false, p_status text default '',
  p_category text default '', p_from date default null, p_to date default null,
  p_sort text default 'date', p_dir text default 'desc', p_offset integer default 0,
  p_limit integer default 101
)
returns table(id uuid, date date, "time" time without time zone, person text, status text,
  category text, message text, created_at timestamptz, updated_at timestamptz)
language sql stable security invoker set search_path = public, pg_temp as $$
with configured as (
  select coalesce((select payload::jsonb->'communications'->'categories'
    from public.app_settings where setting_key='communications' limit 1),
    '[{"name":"Warning"},{"name":"Maintenance"},{"name":"Information"},{"name":"Task"}]'::jsonb) as categories
), raw_categories as (
  select trim(item->>'name') as name, ord
  from configured, jsonb_array_elements(case when jsonb_typeof(categories)='array' then categories else '[]'::jsonb end) with ordinality as x(item,ord)
  where nullif(trim(item->>'name'),'') is not null
), renamed as (
  select case when lower(name)='very important' and not exists(select 1 from raw_categories where lower(name)='task') then 'Task' else name end as name, ord
  from raw_categories
), unique_categories as (
  select name, ord, row_number() over(partition by lower(name) order by ord) as rn from renamed
), categories as (
  select name, ord from unique_categories where rn=1
  union all
  select name, ord from (values ('Warning',1),('Maintenance',2),('Information',3),('Task',4)) defaults(name,ord)
  where not exists(select 1 from unique_categories)
), normalized as (
  select c.*, case when lower(trim(c.status)) in ('closed','resolved','archived') then 'Closed' else 'Open' end as ui_status,
    coalesce((select x.name from categories x where lower(x.name)=lower(trim(c.category)) order by x.ord limit 1),
             (select x.name from categories x order by x.ord limit 1)) as ui_category
  from public.communications c
), filtered as (
  select n.* from normalized n
  where (coalesce(p_search,'')='' or position(lower(p_search) in lower(trim(n.person) || ' ' || trim(n.message)))>0)
    and (not coalesce(p_active,false) or n.ui_status='Open' or coalesce(n.updated_at,n.created_at,(n.date+n.time) at time zone 'Europe/Lisbon') >= now()-interval '24 hours')
    and (coalesce(p_status,'')='' or n.ui_status=p_status)
    and (coalesce(p_category,'')='' or n.ui_category=p_category)
    and (p_from is null or n.date>=p_from)
    and (p_to is null or n.date<=p_to)
)
select f.id,f.date,f.time,f.person,f.status,f.category,f.message,f.created_at,f.updated_at from filtered f
order by
  case when p_sort='date' and p_dir='asc' then f.date end asc, case when p_sort='date' and p_dir='asc' then f.time end asc,
  case when p_sort='date' and p_dir='desc' then f.date end desc, case when p_sort='date' and p_dir='desc' then f.time end desc,
  case when p_sort='person' and p_dir='asc' then lower(trim(f.person)) end asc,
  case when p_sort='person' and p_dir='desc' then lower(trim(f.person)) end desc,
  case when p_sort='category' and p_dir='asc' then lower(f.ui_category) end asc,
  case when p_sort='category' and p_dir='desc' then lower(f.ui_category) end desc,
  case when p_sort='status' and p_dir='asc' then f.ui_status end desc,
  case when p_sort='status' and p_dir='desc' then f.ui_status end asc,
  case when p_dir='asc' then f.id end asc, case when p_dir='desc' then f.id end desc
offset greatest(coalesce(p_offset,0),0) limit least(greatest(coalesce(p_limit,101),1),101)
$$;
revoke all on function public.search_communications(text,boolean,text,text,date,date,text,text,integer,integer) from public, anon, authenticated;
grant execute on function public.search_communications(text,boolean,text,text,date,date,text,text,integer,integer) to service_role;
