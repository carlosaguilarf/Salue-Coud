-- Salue: acceso seguro para vendedores.
-- Pégalo en Supabase > SQL Editor > New query > Run. Se ejecuta UNA vez (si lo repites no pasa nada).
--
-- Qué logra: un usuario registrado como "vendedor" solo puede
--   * LEER el catálogo sin costos (srtf-catalogo) y el estado de sus pedidos (srtf-pedidos-estado)
--   * LEER Y ESCRIBIR su propia lista de pedidos (srtf-pedidos-<su id>)
-- Todo lo demás (costos, ventas, usuarios, PIN, cartera, compras...) la base de datos se lo niega,
-- aunque abra las herramientas del navegador. Los usuarios que NO estén en la tabla perfiles siguen
-- teniendo acceso completo (es decir, tú).

create table if not exists public.perfiles (
  user_id uuid primary key references auth.users(id) on delete cascade,
  rol text not null default 'vendedor',
  nombre text
);
alter table public.perfiles enable row level security;
drop policy if exists perfil_propio on public.perfiles;
create policy perfil_propio on public.perfiles for select to authenticated using (user_id = auth.uid());
grant select on public.perfiles to authenticated;

create or replace function public.es_vendedor() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.perfiles where user_id = auth.uid() and rol = 'vendedor');
$$;
grant execute on function public.es_vendedor() to authenticated;

drop policy if exists kv_leer on public.kv;
drop policy if exists kv_insertar on public.kv;
drop policy if exists kv_actualizar on public.kv;

create policy kv_leer on public.kv for select to authenticated using (
  not public.es_vendedor()
  or key in ('srtf-catalogo', 'srtf-pedidos-estado')
  or key = 'srtf-pedidos-' || auth.uid()::text
);
create policy kv_insertar on public.kv for insert to authenticated with check (
  not public.es_vendedor() or key = 'srtf-pedidos-' || auth.uid()::text
);
create policy kv_actualizar on public.kv for update to authenticated
  using (not public.es_vendedor() or key = 'srtf-pedidos-' || auth.uid()::text)
  with check (not public.es_vendedor() or key = 'srtf-pedidos-' || auth.uid()::text);

-- ============ PARA CREAR UN VENDEDOR ============
-- 1) Authentication > Users > Add user (correo + contraseña, con "Auto Confirm User").
-- 2) Ejecuta esto cambiando el correo y el nombre:
--
-- insert into public.perfiles (user_id, rol, nombre)
-- select id, 'vendedor', 'Nombre del vendedor' from auth.users where email = 'correo@del.vendedor'
-- on conflict (user_id) do update set rol = 'vendedor', nombre = excluded.nombre;
--
-- Para quitarle el acceso: Authentication > Users > ... > Delete user.
