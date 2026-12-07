alter table public.dashboard_dropdown_options
  add column if not exists is_deleted boolean not null default false;
