create table if not exists public.dashboard_dropdown_options (
  category text not null,
  spreadsheet_id text not null,
  field text not null,
  option_key text not null,
  option_value text not null
    check (length(btrim(option_value)) between 1 and 200),
  created_at timestamptz not null default now(),
  primary key (category, spreadsheet_id, field, option_key)
);

alter table public.dashboard_dropdown_options enable row level security;

revoke all on public.dashboard_dropdown_options from public, anon, authenticated;
grant all on public.dashboard_dropdown_options to service_role;
