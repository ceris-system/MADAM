create table if not exists public.profiles (
  id uuid primary key references auth.users (id) on delete cascade,
  username text not null unique,
  role text not null default 'user' check (role in ('master_admin', 'user')),
  must_change_password boolean not null default true,
  created_at timestamptz not null default now()
);

create table if not exists public.user_dashboards (
  user_id uuid primary key references public.profiles (id) on delete cascade,
  category text not null,
  spreadsheet_id text not null,
  sheet_name text not null,
  created_at timestamptz not null default now()
);

create table if not exists public.password_change_challenges (
  user_id uuid primary key references auth.users (id) on delete cascade,
  temporary_password_hash text not null,
  created_at timestamptz not null default now()
);

alter table public.profiles enable row level security;
alter table public.user_dashboards enable row level security;
alter table public.password_change_challenges enable row level security;

revoke all on public.profiles from anon, authenticated;
revoke all on public.user_dashboards from anon, authenticated;
revoke all on public.password_change_challenges from anon, authenticated;
grant select on public.profiles to authenticated;
grant select on public.user_dashboards to authenticated;
grant all on public.profiles to service_role;
grant all on public.user_dashboards to service_role;
grant all on public.password_change_challenges to service_role;

drop policy if exists "Users can read their own profile" on public.profiles;
create policy "Users can read their own profile"
  on public.profiles
  for select
  to authenticated
  using (id = auth.uid());

drop policy if exists "Users can read their own dashboard" on public.user_dashboards;
create policy "Users can read their own dashboard"
  on public.user_dashboards
  for select
  to authenticated
  using (user_id = auth.uid());

create or replace function public.create_profile_for_auth_user()
returns trigger
language plpgsql
security definer
set search_path = public
as $$
declare
  new_username text;
begin
  new_username := lower(coalesce(
    nullif(new.raw_user_meta_data ->> 'username', ''),
    split_part(new.email, '@', 1)
  ));

  insert into public.profiles (id, username, role, must_change_password)
  values (new.id, new_username, 'user', true)
  on conflict (id) do nothing;

  return new;
end;
$$;

drop trigger if exists create_profile_after_auth_signup on auth.users;
create trigger create_profile_after_auth_signup
  after insert on auth.users
  for each row execute function public.create_profile_for_auth_user();

create or replace function public.complete_password_change_for_user(target_user_id uuid)
returns void
language plpgsql
security definer
set search_path = public
as $$
begin
  delete from public.password_change_challenges where user_id = target_user_id;
  if not found then
    raise exception 'No pending password-change challenge exists';
  end if;

  update public.profiles
  set must_change_password = false
  where id = target_user_id;
  if not found then
    raise exception 'Account profile does not exist';
  end if;
end;
$$;

revoke all on function public.complete_password_change_for_user(uuid) from public, anon, authenticated;
grant execute on function public.complete_password_change_for_user(uuid) to service_role;

-- Bootstrap the first admin in Supabase Auth, then promote that profile in the SQL editor:
-- update public.profiles set role = 'master_admin', must_change_password = false
-- where username = 'your-admin-username';
-- Assign its initial spreadsheet, if needed:
-- insert into public.user_dashboards (user_id, category, spreadsheet_id, sheet_name)
-- select id, 'Your category', 'YOUR_SPREADSHEET_ID', 'Your sheet tab'
-- from public.profiles where username = 'your-admin-username';
