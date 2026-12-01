alter table public.user_dashboards
  add column allowed_sheets text[] not null default array[]::text[];

update public.user_dashboards
set allowed_sheets = array[sheet_name];

alter table public.user_dashboards
  alter column allowed_sheets drop default;

alter table public.user_dashboards
  add constraint user_dashboards_allowed_sheets_not_empty
  check (
    cardinality(allowed_sheets) > 0
    and array_position(allowed_sheets, '') is null
  );
