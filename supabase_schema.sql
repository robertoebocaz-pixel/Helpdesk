-- Esquema SQL genérico para Supabase (Mesa de Servicio TI)
create table if not exists helpdesk_config (
  id integer primary key,
  data jsonb not null,
  updated_at timestamptz default now()
);

create table if not exists tickets (
  id uuid default gen_random_uuid() primary key,
  numero integer not null unique,
  asunto text not null,
  descripcion text default '',
  categoria text default 'Soporte General',
  prioridad text default 'Media',
  estado text default 'Abierto',
  area text default 'Soporte TI',
  solicitante_nombre text default 'Usuario',
  solicitante_correo text default '',
  agente_user text,
  agente_nombre text,
  origen text default 'Web',
  mensajes jsonb default '[]'::jsonb,
  cloud_sync jsonb,
  creado_en timestamptz default now(),
  resuelto_en timestamptz
);
