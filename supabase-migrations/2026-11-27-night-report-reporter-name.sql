-- Preserve existing reports with a blank name. Newly submitted reports require a name in the API.
alter table public.night_reports add column if not exists reporter_name text not null default '';

-- Add an overload so the deployed version remains operational until the new version is published.
create or replace function public.submit_night_report(p_id uuid, p_updated_at timestamptz, p_report_date date, p_items jsonb, p_user_id uuid, p_email text, p_recipients jsonb, p_reporter_name text)
returns jsonb language plpgsql security definer set search_path = public as $$
declare r public.night_reports%rowtype;
begin
  if length(trim(coalesce(p_reporter_name, ''))) = 0 then
    raise exception 'Name is required.' using errcode = '22023';
  end if;
  update public.night_reports set report_date = p_report_date, items = p_items, status = 'submitted',
    reporter_name = trim(p_reporter_name), revision = revision + 1, submitted_at = now(), submitted_by_user_id = p_user_id,
    submitted_by_email = p_email, updated_at = now()
  where id = p_id and status = 'open' and updated_at = p_updated_at returning * into r;
  if not found then return null; end if;
  insert into public.night_report_deliveries(report_id, revision, report_snapshot, recipients)
    values (r.id, r.revision, to_jsonb(r), p_recipients);
  return to_jsonb(r);
end $$;
revoke all on function public.submit_night_report(uuid,timestamptz,date,jsonb,uuid,text,jsonb,text) from public, anon, authenticated;
grant execute on function public.submit_night_report(uuid,timestamptz,date,jsonb,uuid,text,jsonb,text) to service_role;
