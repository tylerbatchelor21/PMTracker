-- Let the owner replace their own book. The database keeps the version it replaced,
-- so an update can be undone, and refuses anything that is not shaped like a book.
alter table public.book
  add column previous_data jsonb,
  add constraint book_shape check (
    coalesce(jsonb_typeof(data->'meta') = 'object' and jsonb_typeof(data->'dict') = 'object'
      and jsonb_typeof(data->'customers') = 'array' and jsonb_typeof(data->'units') = 'array', false)
    and jsonb_array_length(data->'units') > 0
    and pg_column_size(data) < 10485760);

create function public.book_keep_previous() returns trigger
language plpgsql security invoker set search_path = '' as $$
begin
  new.previous_data := old.data;
  new.updated_at := now();
  return new;
end $$;
revoke all on function public.book_keep_previous() from public, anon, authenticated;

create trigger book_keep_previous before update on public.book
  for each row execute function public.book_keep_previous();

grant update (data) on public.book to authenticated;
create policy "own book: update" on public.book for update to authenticated
  using ((select lower(auth.jwt() ->> 'email')) = owner_email)
  with check ((select lower(auth.jwt() ->> 'email')) = owner_email);
