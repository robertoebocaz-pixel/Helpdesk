-- ==========================================================
-- SQL de configuración para Supabase (Mesa de Ayuda + Wrapped)
-- ==========================================================

-- 1. Tabla de tickets
CREATE TABLE IF NOT EXISTS tickets (
  id BIGSERIAL PRIMARY KEY,
  ticket_number BIGSERIAL UNIQUE,
  subject TEXT NOT NULL,
  description TEXT NOT NULL,
  requester_name TEXT,
  requester_email TEXT NOT NULL,
  area TEXT DEFAULT 'Soporte TI',
  category TEXT DEFAULT 'General',
  status TEXT DEFAULT 'Abierto',
  assigned_agent TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  closed_at TIMESTAMPTZ
);

-- Asegurar columnas si la tabla ya existía
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS area TEXT DEFAULT 'Soporte TI';
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS category TEXT DEFAULT 'General';
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS assigned_agent TEXT;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS closed_at TIMESTAMPTZ;

CREATE INDEX IF NOT EXISTS idx_tickets_created_at ON tickets (created_at);

-- 2. Tabla de configuración general (incluye Support Wrapped)
CREATE TABLE IF NOT EXISTS settings (
  id INTEGER PRIMARY KEY DEFAULT 1,
  company_name TEXT DEFAULT 'Mesa de Ayuda',
  company_logo_url TEXT DEFAULT '',
  wrapped_enabled BOOLEAN DEFAULT true,
  wrapped_frequency TEXT DEFAULT 'semestral', -- 'semestral' | 'anual'
  wrapped_email TEXT DEFAULT '',
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

-- Insertar fila por defecto si no existe
INSERT INTO settings (id, company_name, wrapped_enabled, wrapped_frequency)
VALUES (1, 'Mesa de Ayuda', true, 'semestral')
ON CONFLICT (id) DO NOTHING;
