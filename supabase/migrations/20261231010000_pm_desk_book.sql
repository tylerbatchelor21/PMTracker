-- The service book (customers, units, pricing). Readable only by the confirmed
-- email it belongs to. Rows are loaded by an admin; the app can never write here.
create table public.book (
  owner_email text primary key check (owner_email = lower(owner_email)),
  data        jsonb not null,
  updated_at  timestamptz not null default now()
);
alter table public.book enable row level security;
revoke all on public.book from anon, authenticated;
grant select on public.book to authenticated;
create policy "own book: read" on public.book for select to authenticated
  using ((select lower(auth.jwt() ->> 'email')) = owner_email);
