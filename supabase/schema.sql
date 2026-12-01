-- Run this entire file once in Supabase > SQL Editor.

create extension if not exists pgcrypto;

create table if not exists public.replenishment_batches (
  id uuid primary key default gen_random_uuid(),
  batch_key text not null unique,
  batch_date date not null,
  source_name text not null default '',
  tasks jsonb not null default '[]'::jsonb,
  created_by uuid not null default auth.uid(),
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now()
);

create table if not exists public.replenishment_task_states (
  batch_id uuid not null references public.replenishment_batches(id) on delete cascade,
  task_key text not null,
  status text not null default 'pending' check (status in ('pending', 'done', 'exception')),
  exception_type text check (exception_type in ('缺货', '损坏', '暂跳')),
  note text not null default '' check (char_length(note) <= 500),
  updated_at timestamptz not null default now(),
  updated_by text not null default '',
  device_id uuid,
  primary key (batch_id, task_key)
);

create index if not exists replenishment_task_states_batch_idx
  on public.replenishment_task_states (batch_id);

alter table public.replenishment_batches enable row level security;
alter table public.replenishment_task_states enable row level security;

drop policy if exists "authenticated batch access" on public.replenishment_batches;
create policy "authenticated batch access"
  on public.replenishment_batches
  for all
  to authenticated
  using (true)
  with check (true);

drop policy if exists "authenticated task state access" on public.replenishment_task_states;
create policy "authenticated task state access"
  on public.replenishment_task_states
  for all
  to authenticated
  using (true)
  with check (true);

create or replace function public.apply_replenishment_task_state(
  p_batch_id uuid,
  p_task_key text,
  p_status text,
  p_exception_type text,
  p_note text,
  p_updated_at timestamptz,
  p_updated_by text,
  p_device_id uuid
)
returns public.replenishment_task_states
language plpgsql
security invoker
set search_path = public
as $$
declare
  saved public.replenishment_task_states;
begin
  insert into public.replenishment_task_states (
    batch_id,
    task_key,
    status,
    exception_type,
    note,
    updated_at,
    updated_by,
    device_id
  )
  values (
    p_batch_id,
    p_task_key,
    p_status,
    nullif(p_exception_type, ''),
    coalesce(p_note, ''),
    p_updated_at,
    coalesce(p_updated_by, ''),
    p_device_id
  )
  on conflict (batch_id, task_key) do update
    set status = excluded.status,
        exception_type = excluded.exception_type,
        note = excluded.note,
        updated_at = excluded.updated_at,
        updated_by = excluded.updated_by,
        device_id = excluded.device_id
    where public.replenishment_task_states.updated_at <= excluded.updated_at
  returning * into saved;

  if saved is null then
    select * into saved
    from public.replenishment_task_states
    where batch_id = p_batch_id and task_key = p_task_key;
  end if;

  return saved;
end;
$$;

grant execute on function public.apply_replenishment_task_state(
  uuid, text, text, text, text, timestamptz, text, uuid
) to authenticated;

do $$
begin
  if not exists (
    select 1
    from pg_publication_tables
    where pubname = 'supabase_realtime'
      and schemaname = 'public'
      and tablename = 'replenishment_task_states'
  ) then
    alter publication supabase_realtime add table public.replenishment_task_states;
  end if;
end
$$;
