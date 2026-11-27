-- All application deletes must go through the administrator-checked API.
revoke delete on table public.reviews from public, anon, authenticated;
-- Prevent direct self-assignment or renaming of an Administrator profile.
-- Existing user/profile management uses the service-role API.
revoke insert, update, delete on table public.app_profiles, public.user_profile_assignments from public, anon, authenticated;

do $$
declare policy_row record;
begin
  for policy_row in
    select policyname from pg_policies
    where schemaname = 'public' and tablename = 'reviews' and cmd = 'DELETE'
  loop
    execute format('drop policy if exists %I on public.reviews', policy_row.policyname);
  end loop;
end $$;
