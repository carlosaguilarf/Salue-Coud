-- Surtifer Analytics (versión web rápida): almacén compartido de datos.
-- Pégalo en Supabase > SQL Editor > New query > Run.
create table if not exists public.kv (
  key text primary key,
  value text not null,
  version bigint not null default 1,
  updated_at timestamptz not null default now(),
  updated_by uuid default auth.uid()
);
alter table public.kv enable row level security;

-- Solo usuarios con sesión iniciada leen y escriben. Desactiva "Allow new users to sign up"
-- en Authentication > Providers > Email, y crea tú los usuarios manualmente.
drop policy if exists kv_leer on public.kv;
drop policy if exists kv_insertar on public.kv;
drop policy if exists kv_actualizar on public.kv;
create policy kv_leer on public.kv for select to authenticated using (true);
create policy kv_insertar on public.kv for insert to authenticated with check (true);
create policy kv_actualizar on public.kv for update to authenticated using (true) with check (true);
-- Sin política de borrado: nadie puede borrar datos desde la app.

-- Respaldo diario automático dentro de la misma base (se conservan 30 días).
create table if not exists public.kv_respaldo (
  id bigserial primary key,
  key text not null,
  value text not null,
  version bigint not null,
  guardado_el timestamptz not null default now()
);
alter table public.kv_respaldo enable row level security; -- sin políticas: solo tú desde el panel de Supabase

create or replace function public.kv_guardar_historial() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  -- una copia por llave y por hora como máximo
  if not exists (select 1 from public.kv_respaldo r where r.key = old.key and r.guardado_el > now() - interval '1 hour') then
    insert into public.kv_respaldo (key, value, version) values (old.key, old.value, old.version);
    delete from public.kv_respaldo where guardado_el < now() - interval '30 days';
  end if;
  return new;
end $$;
drop trigger if exists kv_historial on public.kv;
create trigger kv_historial before update on public.kv for each row execute function public.kv_guardar_historial();
