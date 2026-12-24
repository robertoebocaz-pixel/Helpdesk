-- 1. Extensión para UUID (por si no está activa)
CREATE EXTENSION IF NOT EXISTS "pgcrypto";

-- 2. Tabla de configuración general
CREATE TABLE IF NOT EXISTS public.helpdesk_config (
  id integer PRIMARY KEY,
  data jsonb NOT NULL DEFAULT '{}'::jsonb,
  updated_at timestamptz DEFAULT now()
);

-- 3. Tabla de tickets
CREATE TABLE IF NOT EXISTS public.tickets (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  numero integer UNIQUE NOT NULL,
  asunto text NOT NULL,
  descripcion text DEFAULT '',
  categoria text DEFAULT 'Soporte General',
  prioridad text DEFAULT 'Media',
  estado text DEFAULT 'Abierto',
  area text DEFAULT 'Soporte TI',
  solicitante_nombre text NOT NULL,
  solicitante_correo text NOT NULL,
  agente_user text,
  agente_nombre text,
  origen text DEFAULT 'Web',
  mensajes jsonb DEFAULT '[]'::jsonb,
  cloud_sync jsonb,
  creado_en timestamptz DEFAULT now(),
  resuelto_en timestamptz
);

-- 4. Asegurar columnas faltantes si la tabla ya existía
ALTER TABLE public.tickets
  ADD COLUMN IF NOT EXISTS area text DEFAULT 'Soporte TI',
  ADD COLUMN IF NOT EXISTS origen text DEFAULT 'Web',
  ADD COLUMN IF NOT EXISTS mensajes jsonb DEFAULT '[]'::jsonb,
  ADD COLUMN IF NOT EXISTS cloud_sync jsonb,
  ADD COLUMN IF NOT EXISTS resuelto_en timestamptz;

-- 5. Recargar caché del esquema en PostgREST
NOTIFY pgrst, 'reload schema';

-- 6. Índice para acelerar consultas por fecha del Support Wrapped
CREATE INDEX IF NOT EXISTS idx_tickets_creado_en ON public.tickets (creado_en);
