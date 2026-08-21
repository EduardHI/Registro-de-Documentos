-- ============================================================
-- Registro de Documentos — Estructura de base de datos
-- Ejecutar esto UNA VEZ en Supabase: Dashboard > SQL Editor > New query
-- Pega todo, dale "Run", y listo.
-- ============================================================

create table if not exists documentos (
  id text primary key,
  mes text not null,
  fecha text,
  proveedor text,
  oc text,
  factura text,
  monto numeric default 0,
  tipo_doc text default 'factura',
  recibida_por text,
  firma_img text,
  fecha_firma text,
  creado_en timestamptz default now(),
  creado_por text,
  historial jsonb default '[]'::jsonb
);

create index if not exists idx_documentos_mes on documentos(mes);
create index if not exists idx_documentos_proveedor on documentos(proveedor);

create table if not exists config (
  id int primary key default 1,
  pin_hash text not null,
  check (id = 1)
);

-- PIN inicial: 1234
-- (hash sha256 de "1234")
insert into config (id, pin_hash)
values (1, '03ac674216f3e15c761ee1a5e255f067953623c8b388b4459e13f978d7c846f4')
on conflict (id) do nothing;

create table if not exists auditoria (
  id bigserial primary key,
  fecha timestamptz default now(),
  usuario text,
  accion text,
  mes text,
  registro_id text,
  detalle text
);

create index if not exists idx_auditoria_fecha on auditoria(fecha desc);
