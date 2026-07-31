-- ════════════════════════════════════════════════════════════
--  MI HORARIO — Tablas en Supabase
--  Pegá TODO esto en: Supabase → SQL Editor → New query → Run
-- ════════════════════════════════════════════════════════════

-- Tabla de notas/tareas por día
create table if not exists notas (
  id        bigint generated always as identity primary key,
  persona   text not null,
  fecha     date not null,
  texto     text not null,
  hecho     boolean not null default false,
  creado_en timestamptz not null default now()
);

-- Tabla de ediciones de horario (cambios manuales sobre el Excel)
create table if not exists ediciones (
  persona   text not null,
  fecha     date not null,
  franco    boolean not null default false,
  horas     int[],                       -- ej: {14,15,16,17} = 14 a 18hs
  creado_en timestamptz not null default now(),
  primary key (persona, fecha)           -- una edición por persona+día
);

-- Índices para que las consultas por persona sean rápidas
create index if not exists idx_notas_persona on notas (persona);
create index if not exists idx_ediciones_persona on ediciones (persona);

-- ────────────────────────────────────────────────────────────
--  Seguridad (RLS)
--  Como la app no tiene login y la usa solo ella, habilitamos
--  RLS y dejamos una política abierta para la clave pública (anon).
--  Si más adelante querés login, se ajustan estas políticas.
-- ────────────────────────────────────────────────────────────
alter table notas enable row level security;
alter table ediciones enable row level security;

create policy "acceso_notas" on notas
  for all using (true) with check (true);

create policy "acceso_ediciones" on ediciones
  for all using (true) with check (true);
