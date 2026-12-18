-- =====================================================================
-- Control presupuestario Provagro Pack · tablas en Supabase
-- Se instala en el proyecto de Supabase que ya existe (el plan gratis permite solo 2),
-- pero es una página aparte: tablas propias (cp_...) y su PROPIA lista de usuarios
-- autorizados (cp_miembros). Estar en Cuentas por pagar no da acceso a esta página.
-- Pegar completo en Supabase → SQL Editor → New query → Run.
-- No toca las tablas de Cuentas por pagar y se puede ejecutar más de una vez.
-- =====================================================================

-- Usuarios autorizados de ESTA página.
create table if not exists public.cp_miembros (
  email   text primary key,
  nombre  text,
  rol     text not null default 'editor' check (rol in ('admin','editor','lector')),
  creado  timestamptz not null default now()
);

create or replace function public.cp_rol() returns text
language sql stable security definer set search_path = public as $$
  select rol from public.cp_miembros where lower(email) = lower(coalesce(auth.jwt() ->> 'email',''))
$$;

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

alter table public.cp_miembros enable row level security;
drop policy if exists ver on public.cp_miembros;
drop policy if exists administrar on public.cp_miembros;
create policy ver on public.cp_miembros for select to authenticated using (public.cp_rol() is not null);
create policy administrar on public.cp_miembros for all to authenticated
  using (public.cp_rol() = 'admin') with check (public.cp_rol() = 'admin');

-- Acceso: solo correos de cp_miembros. Lector solo ve; admin y editor también modifican.
drop policy if exists leer on public.cp_docs;
drop policy if exists escribir on public.cp_docs;
create policy leer on public.cp_docs for select to authenticated using (public.cp_rol() is not null);
create policy escribir on public.cp_docs for all to authenticated
  using (public.cp_rol() in ('admin','editor')) with check (public.cp_rol() in ('admin','editor'));

drop policy if exists leer on public.cp_blobs;
drop policy if exists escribir on public.cp_blobs;
create policy leer on public.cp_blobs for select to authenticated using (public.cp_rol() is not null);
create policy escribir on public.cp_blobs for insert to authenticated with check (public.cp_rol() in ('admin','editor'));

drop policy if exists leer on public.cp_perfiles;
drop policy if exists propio on public.cp_perfiles;
create policy leer on public.cp_perfiles for select to authenticated using (public.cp_rol() is not null);
create policy propio on public.cp_perfiles for all to authenticated
  using (id = auth.uid()) with check (id = auth.uid());

-- Permisos de acceso por la API. La seguridad real la ponen las políticas de arriba.
grant usage on schema public to authenticated;
grant select, insert, update, delete on public.cp_docs, public.cp_blobs, public.cp_perfiles, public.cp_miembros to authenticated;
grant execute on function public.cp_rol() to authenticated;

-- =====================================================================
-- USUARIOS DE ESTA PÁGINA: cambia el correo y el nombre, quita los dos guiones
-- del inicio y ejecuta. Repite con cada persona (rol: admin, editor o lector).
-- Si la persona aún no tiene usuario, créalo en Authentication → Users → Add user
-- (correo + contraseña, marcar Auto confirm).
-- =====================================================================
-- insert into public.cp_miembros (email, nombre, rol) values ('tu-correo@empresa.cl', 'Tu nombre', 'admin') on conflict (email) do update set rol = excluded.rol;
