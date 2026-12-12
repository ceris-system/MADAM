create table if not exists public.shared_manning_summaries (
  user_id uuid primary key references public.profiles (id) on delete cascade,
  summary jsonb not null default '{}'::jsonb,
  updated_at timestamptz not null default now()
);

alter table public.shared_manning_summaries enable row level security;

revoke all on public.shared_manning_summaries from public, anon, authenticated;
grant all on public.shared_manning_summaries to service_role;
