-- Run this in the Supabase SQL Editor before deploying the app.
-- This is intentionally a link-sharing app: anyone who knows a project UUID can edit it.
-- Do not upload confidential or personally identifying data until you add authentication.

create table if not exists public.projects (
  id uuid primary key,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  data jsonb not null default '{"events":[],"registrations":[],"feedback":[]}'::jsonb
);

alter table public.projects enable row level security;

create policy "shared projects can be read" on public.projects
for select to anon using (true);

create policy "shared projects can be created" on public.projects
for insert to anon with check (true);

create policy "shared projects can be updated" on public.projects
for update to anon using (true) with check (true);

alter publication supabase_realtime add table public.projects;
