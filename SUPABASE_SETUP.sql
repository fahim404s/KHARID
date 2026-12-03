-- Run once in Supabase Dashboard > SQL Editor > New query > Run.
-- Anyone with the public app URL can read/write this shared family list.
create table if not exists public.kharid_shared (
 id text primary key,
 payload jsonb not null default '{}'::jsonb,
 updated_at timestamptz not null default now()
);
alter table public.kharid_shared enable row level security;
drop policy if exists "KHARID public shared access" on public.kharid_shared;
create policy "KHARID public shared access"
on public.kharid_shared for all to anon, authenticated
using (true) with check (true);
grant select, insert, update on public.kharid_shared to anon, authenticated;
