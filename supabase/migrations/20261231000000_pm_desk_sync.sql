-- PM Desk sync: each signed-in user can only reach their own rows.
create table public.quotes (
  id         uuid primary key,
  user_id    uuid not null default auth.uid() references auth.users(id) on delete cascade,
  data       jsonb not null check (jsonb_typeof(data) = 'object' and pg_column_size(data) < 65536),
  created_at timestamptz not null default now()
);
create index quotes_user_created_idx on public.quotes (user_id, created_at desc);

create table public.settings (
  user_id    uuid primary key default auth.uid() references auth.users(id) on delete cascade,
  data       jsonb not null check (jsonb_typeof(data) = 'object' and pg_column_size(data) < 16384),
  updated_at timestamptz not null default now()
);

alter table public.quotes   enable row level security;
alter table public.settings enable row level security;

revoke all on public.quotes, public.settings from anon, authenticated;
grant select, insert, delete on public.quotes   to authenticated;
grant select, insert, update on public.settings to authenticated;

create policy "own quotes: read"   on public.quotes for select to authenticated using ((select auth.uid()) = user_id);
create policy "own quotes: add"    on public.quotes for insert to authenticated with check ((select auth.uid()) = user_id);
create policy "own quotes: delete" on public.quotes for delete to authenticated using ((select auth.uid()) = user_id);

create policy "own settings: read"   on public.settings for select to authenticated using ((select auth.uid()) = user_id);
create policy "own settings: add"    on public.settings for insert to authenticated with check ((select auth.uid()) = user_id);
create policy "own settings: change" on public.settings for update to authenticated
  using ((select auth.uid()) = user_id) with check ((select auth.uid()) = user_id);
