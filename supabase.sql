-- Control presupuestario Provagro Pack: estructura en Supabase.
-- Ejecutar una vez en Supabase → SQL Editor → New query → Run.

create table if not exists public.docs (
  path text primary key,
  col text not null,
  data jsonb not null,
  updated_at timestamptz not null default now(),
  updated_by uuid default auth.uid()
);
create index if not exists docs_col on public.docs (col);
create index if not exists docs_col_k on public.docs (col, (data->>'k'));
create index if not exists docs_imp on public.docs ((data->>'imp')) where col = 'chunks';

create table if not exists public.blobs (
  id text primary key,
  content text not null,
  created_at timestamptz not null default now(),
  created_by uuid default auth.uid()
);

create table if not exists public.perfiles (
  id uuid primary key references auth.users (id) on delete cascade,
  email text,
  nombre text
);

alter table public.docs enable row level security;
alter table public.blobs enable row level security;
alter table public.perfiles enable row level security;

-- Solo usuarios con sesión iniciada (las cuentas las crea usted en Authentication → Users).
drop policy if exists docs_leer on public.docs;
drop policy if exists docs_escribir on public.docs;
create policy docs_leer on public.docs for select to authenticated using (true);
create policy docs_escribir on public.docs for all to authenticated using (true) with check (true);

drop policy if exists blobs_leer on public.blobs;
drop policy if exists blobs_escribir on public.blobs;
create policy blobs_leer on public.blobs for select to authenticated using (true);
create policy blobs_escribir on public.blobs for insert to authenticated with check (true);

drop policy if exists perfiles_leer on public.perfiles;
drop policy if exists perfiles_propio on public.perfiles;
create policy perfiles_leer on public.perfiles for select to authenticated using (true);
create policy perfiles_propio on public.perfiles for all to authenticated using (id = auth.uid()) with check (id = auth.uid());
