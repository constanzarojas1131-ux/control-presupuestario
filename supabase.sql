-- =====================================================================
-- Control presupuestario Provagro Pack · tablas en Supabase
-- Usa el MISMO proyecto de Supabase que Cuentas por pagar: mismos usuarios
-- y misma tabla "miembros" (roles admin / editor / lector).
-- Pegar completo en Supabase → SQL Editor → New query → Run.
-- No toca las tablas de Cuentas por pagar y se puede ejecutar más de una vez.
-- =====================================================================

-- Datos de la página: cargas, ediciones, configuración y registro de cambios.
create table if not exists public.cp_docs (
  path        text primary key,
  col         text not null,
  data        jsonb not null,
  updated_at  timestamptz not null default now(),
  updated_by  uuid default auth.uid()
);
create index if not exists cp_docs_col on public.cp_docs (col);
create index if not exists cp_docs_col_k on public.cp_docs (col, (data->>'k'));
create index if not exists cp_docs_imp on public.cp_docs ((data->>'imp')) where col = 'chunks';

-- Copias de los archivos originales subidos (no se modifican).
create table if not exists public.cp_blobs (
  id          text primary key,
  content     text not null,
  created_at  timestamptz not null default now(),
  created_by  uuid default auth.uid()
);

-- Nombre visible de quien hizo cada cambio.
create table if not exists public.cp_perfiles (
  id      uuid primary key references auth.users (id) on delete cascade,
  email   text,
  nombre  text
);

alter table public.cp_docs     enable row level security;
alter table public.cp_blobs    enable row level security;
alter table public.cp_perfiles enable row level security;

-- Acceso: solo correos de la tabla miembros. Lector solo ve; admin y editor también modifican.
-- (public.rol_actual() ya existe: la creó el esquema de Cuentas por pagar.)
drop policy if exists leer on public.cp_docs;
drop policy if exists escribir on public.cp_docs;
create policy leer on public.cp_docs for select to authenticated using (public.rol_actual() is not null);
create policy escribir on public.cp_docs for all to authenticated
  using (public.rol_actual() in ('admin','editor')) with check (public.rol_actual() in ('admin','editor'));

drop policy if exists leer on public.cp_blobs;
drop policy if exists escribir on public.cp_blobs;
create policy leer on public.cp_blobs for select to authenticated using (public.rol_actual() is not null);
create policy escribir on public.cp_blobs for insert to authenticated with check (public.rol_actual() in ('admin','editor'));

drop policy if exists leer on public.cp_perfiles;
drop policy if exists propio on public.cp_perfiles;
create policy leer on public.cp_perfiles for select to authenticated using (public.rol_actual() is not null);
create policy propio on public.cp_perfiles for all to authenticated
  using (id = auth.uid()) with check (id = auth.uid());
