alter table public.user_dashboards
  add column spreadsheet_name text not null default '';

update public.user_dashboards
set spreadsheet_name = category
where spreadsheet_name = '';

alter table public.user_dashboards
  alter column spreadsheet_name drop default;

alter table public.user_dashboards
  drop constraint user_dashboards_pkey;

alter table public.user_dashboards
  add constraint user_dashboards_pkey
  primary key (user_id, category, spreadsheet_id);
