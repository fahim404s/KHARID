-- KHARID shared realtime data schema (Supabase)
-- Uses Supabase Auth. Do NOT enable anonymous access to these tables.
create table if not exists public.kharid_households (
  id uuid primary key default gen_random_uuid(),
  name text not null default 'KHARID Family',
  created_by uuid not null references auth.users(id) on delete cascade,
  created_at timestamptz not null default now()
);

create table if not exists public.kharid_members (
  household_id uuid not null references public.kharid_households(id) on delete cascade,
  user_id uuid not null references auth.users(id) on delete cascade,
  role text not null default 'member' check (role in ('owner','member')),
  added_at timestamptz not null default now(),
  primary key (household_id, user_id)
);

create table if not exists public.kharid_shared_state (
  household_id uuid primary key references public.kharid_households(id) on delete cascade,
  catalog jsonb not null default '[]'::jsonb,
  shopping jsonb not null default '{}'::jsonb,
  updated_by uuid references auth.users(id) on delete set null,
  updated_at timestamptz not null default now()
);

alter table public.kharid_households enable row level security;
alter table public.kharid_members enable row level security;
alter table public.kharid_shared_state enable row level security;


-- Members can see households they belong to.
drop policy if exists "Members can read own household" on public.kharid_households;
create policy "Members can read own household" on public.kharid_households
for select to authenticated using (
  public.kharid_is_member(id)
);

-- Members can read the membership list of their household.
drop policy if exists "Members can read household members" on public.kharid_members;
create policy "Members can read household members" on public.kharid_members
for select to authenticated using (
  public.kharid_is_member(kharid_members.household_id)
);
-- Members can read and update shared state only for their household.
drop policy if exists "Members read shared state" on public.kharid_shared_state;
create policy "Members read shared state" on public.kharid_shared_state
for select to authenticated using (
  public.kharid_is_member(kharid_shared_state.household_id)
);
drop policy if exists "Members update shared state" on public.kharid_shared_state;
create policy "Members update shared state" on public.kharid_shared_state
for update to authenticated using (
  public.kharid_is_member(kharid_shared_state.household_id)
) with check (
  public.kharid_is_member(kharid_shared_state.household_id)
);
drop policy if exists "Members insert shared state" on public.kharid_shared_state;
create policy "Members insert shared state" on public.kharid_shared_state
for insert to authenticated with check (
  public.kharid_is_member(kharid_shared_state.household_id)
);
-- Realtime updates
alter publication supabase_realtime add table public.kharid_shared_state;
