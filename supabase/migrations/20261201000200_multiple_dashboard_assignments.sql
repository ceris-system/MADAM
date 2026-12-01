alter table public.user_dashboards
  drop constraint user_dashboards_pkey;

alter table public.user_dashboards
  add constraint user_dashboards_pkey primary key (user_id, category);
