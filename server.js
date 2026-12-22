const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const { createClient } = require('@supabase/supabase-js');
const { ImapFlow } = require('imapflow');
const nodemailer = require('nodemailer');

const app = express();
const PORT = process.env.PORT || 3000;
const LOCAL_CONFIG_PATH = path.join(__dirname, 'db-config.json');

app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true, limit: '10mb' }));
app.use(express.static(__dirname));

// ==========================================================
// CONFIGURACIÓN PERSISTENTE (db-config.json + ENV)
// ==========================================================
function readLocalConfig() {
  try {
    if (fs.existsSync(LOCAL_CONFIG_PATH)) {
      return JSON.parse(fs.readFileSync(LOCAL_CONFIG_PATH, 'utf8'));
    }
  } catch (e) {
    console.error('Error leyendo db-config.json:', e.message);
  }
  return {};
}

function saveLocalConfig(partial) {
  try {
    const current = readLocalConfig();
    const merged = { ...current, ...partial };
    fs.writeFileSync(LOCAL_CONFIG_PATH, JSON.stringify(merged, null, 2), 'utf8');
    return true;
  } catch (e) {
    console.error('Error guardando db-config.json:', e.message);
    return false;
  }
}

const localCfg = readLocalConfig();

const runtimeConfig = {
  // DB
  provider: process.env.DB_PROVIDER || localCfg.provider || 'supabase',
  supabaseUrl: process.env.SUPABASE_URL || localCfg.supabaseUrl || '',
  supabaseKey: process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_KEY || localCfg.supabaseKey || '',
  spTenantId: process.env.SP_TENANT_ID || localCfg.spTenantId || '',
  spClientId: process.env.SP_CLIENT_ID || localCfg.spClientId || '',
  spClientSecret: process.env.SP_CLIENT_SECRET || localCfg.spClientSecret || '',
  spSiteId: process.env.SP_SITE_ID || localCfg.spSiteId || '',
  spConfigList: process.env.SP_CONFIG_LIST || localCfg.spConfigList || 'helpdesk_config',
  spTicketsList: process.env.SP_TICKETS_LIST || localCfg.spTicketsList || 'tickets',
  driveDbWebhookUrl: process.env.DRIVE_DB_WEBHOOK_URL || localCfg.driveDbWebhookUrl || '',
  driveDbSecret: process.env.DRIVE_DB_SECRET || localCfg.driveDbSecret || '',
  renderServiceId: process.env.RENDER_SERVICE_ID || localCfg.renderServiceId || '',
  renderApiKey: process.env.RENDER_API_KEY || localCfg.renderApiKey || '',

  // Mail Out
  mailOutProvider: process.env.MAIL_OUT_PROVIDER || localCfg.mailOutProvider || 'brevo',
  mailFrom: process.env.MAIL_FROM || localCfg.mailFrom || '',
  mailFromName: process.env.MAIL_FROM_NAME || localCfg.mailFromName || 'Mesa de Servicio TI',
  brevoApiKey: process.env.BREVO_API_KEY || localCfg.brevoApiKey || '',
  smtpHost: process.env.SMTP_HOST || localCfg.smtpHost || '',
  smtpPort: Number(process.env.SMTP_PORT || localCfg.smtpPort || 587),
  smtpUser: process.env.SMTP_USER || localCfg.smtpUser || '',
  smtpPass: process.env.SMTP_PASS || localCfg.smtpPass || '',
  m365TenantId: process.env.M365_TENANT_ID || localCfg.m365TenantId || '',
  m365ClientId: process.env.M365_CLIENT_ID || localCfg.m365ClientId || '',
  m365ClientSecret: process.env.M365_CLIENT_SECRET || localCfg.m365ClientSecret || '',
  m365MailUser: process.env.M365_MAIL_USER || localCfg.m365MailUser || '',

  // Mail In
  mailInMode: process.env.MAIL_IN_MODE || localCfg.mailInMode || 'webhook',
  inboundWebhookKey: process.env.INBOUND_WEBHOOK_KEY || localCfg.inboundWebhookKey || '',
  imapHost: process.env.IMAP_HOST || localCfg.imapHost || '',
  imapPort: Number(process.env.IMAP_PORT || localCfg.imapPort || 993),
  imapUser: process.env.IMAP_USER || localCfg.imapUser || '',
  imapPass: process.env.IMAP_PASS || localCfg.imapPass || ''
};

// ==========================================================
// SEGURIDAD / SESIONES (HMAC)
// ==========================================================
const SESSION_SECRET = process.env.SESSION_SECRET || localCfg.sessionSecret || 'helpdesk-ti-secret-key-2026';

function hashPassword(pass) {
  return crypto.createHash('sha256').update(String(pass) + SESSION_SECRET).digest('hex');
}

function signToken(payload) {
  const data = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  return `${data}.${sig}`;
}

function verifyToken(token) {
  if (!token || !token.includes('.')) return null;
  const [data, sig] = token.split('.');
  const expected = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  if (sig !== expected) return null;
  try {
    const payload = JSON.parse(Buffer.from(data, 'base64url').toString('utf8'));
    if (payload.exp && Date.now() > payload.exp) return null;
    return payload;
  } catch {
    return null;
  }
}

function requireAuth(req, res, next) {
  const auth = req.headers.authorization || '';
  const token = auth.startsWith('Bearer ') ? auth.slice(7) : null;
  const payload = verifyToken(token);
  if (!payload) return res.status(401).json({ error: 'Sesión inválida o expirada' });
  req.user = payload;
  next();
}

function requireAdmin(req, res, next) {
  if (!req.user || req.user.rol !== 'admin') {
    return res.status(403).json({ error: 'Acceso restringido a administradores' });
  }
  next();
}

// ==========================================================
// ESTADO POR DEFECTO
// ==========================================================
function defaultEstado() {
  const initialPass = process.env.INITIAL_ADMIN_PASS || process.env.ADMIN_INITIAL_PASS || 'admin1234';
  return {
    empresa: { nombre: 'Mesa de Servicio TI', correo: runtimeConfig.mailFrom || '' },
    logo: null,
    loginBg: null,
    areas: [
      { id: 'soporte-ti', nombre: 'Soporte TI', correo: runtimeConfig.mailFrom || '' },
      { id: 'desarrollo', nombre: 'Desarrollo', correo: '' }
    ],
    categorias: [
      'Soporte General',
      'Hardware / Equipos',
      'Software / ERP',
      'Red / VPN / Internet',
      'Correo / Microsoft 365',
      'Cuentas y Permisos'
    ],
    usuarios: [
      {
        user: 'admin',
        nombre: 'Administrador TI',
        correo: runtimeConfig.mailFrom || 'admin@empresa.cl',
        rol: 'admin',
        area: '',
        passHash: hashPassword(initialPass)
      }
    ],
    integraciones: {
      tipo: 'ninguna',
      spTenantId: '',
      spClientId: '',
      spClientSecret: '',
      spSiteId: '',
      spFolder: 'Helpdesk_Tickets',
      driveWebhookUrl: ''
    }
  };
}

// ==========================================================
// ADAPTADOR EN MEMORIA (fallback si aún no se conecta BD)
// ==========================================================
let memEstado = defaultEstado();
let memTickets = [];

// ==========================================================
// ADAPTADOR SUPABASE
// ==========================================================
function getSupabaseClient(cfg = runtimeConfig) {
  if (!cfg.supabaseUrl || !cfg.supabaseKey) return null;
  return createClient(cfg.supabaseUrl, cfg.supabaseKey);
}

// ==========================================================
// ADAPTADOR GOOGLE DRIVE (APPS SCRIPT WEBHOOK)
// ==========================================================
async function driveRequest(action, body = {}, cfg = runtimeConfig) {
  if (!cfg.driveDbWebhookUrl) throw new Error('Falta URL de Google Apps Script');
  const r = await fetch(cfg.driveDbWebhookUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ action, secret: cfg.driveDbSecret || '', ...body })
  });
  const text = await r.text();
  let json;
  try {
    json = JSON.parse(text);
  } catch {
    throw new Error('Respuesta inválida desde Google Apps Script');
  }
  if (json.error) throw new Error(json.error);
  return json;
}

// ==========================================================
// MICROSOFT GRAPH HELPER (SHAREPOINT / M365 MAIL)
// ==========================================================
async function getGraphToken(tenantId, clientId, clientSecret) {
  const url = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const params = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials'
  });
  const r = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: params.toString()
  });
  const d = await r.json();
  if (!r.ok) throw new Error(d.error_description || d.error || 'Error autenticando con Entra ID');
  return d.access_token;
}

// ==========================================================
// CAPA DE ABSTRACCIÓN DE BASE DE DATOS
// ==========================================================
async function dbGetEstado() {
  try {
    if (runtimeConfig.provider === 'supabase') {
      const sb = getSupabaseClient();
      if (!sb) return memEstado;
      const { data, error } = await sb.from('helpdesk_config').select('data').eq('id', 1).maybeSingle();
      if (error || !data || !data.data) {
        return memEstado;
      }
      return { ...defaultEstado(), ...data.data };
    }

    if (runtimeConfig.provider === 'drive') {
      const res = await driveRequest('getConfig');
      return res.data ? { ...defaultEstado(), ...res.data } : memEstado;
    }

    return memEstado;
  } catch (e) {
    console.error('dbGetEstado fallback:', e.message);
    return memEstado;
  }
}

async function dbSaveEstado(estado) {
  memEstado = estado;
  try {
    if (runtimeConfig.provider === 'supabase') {
      const sb = getSupabaseClient();
      if (!sb) return;
      await sb.from('helpdesk_config').upsert({
        id: 1,
        data: estado,
        updated_at: new Date().toISOString()
      });
      return;
    }

    if (runtimeConfig.provider === 'drive') {
      await driveRequest('saveConfig', { data: estado });
      return;
    }
  } catch (e) {
    console.error('dbSaveEstado error:', e.message);
  }
}

async function dbListTickets() {
  try {
    if (runtimeConfig.provider === 'supabase') {
      const sb = getSupabaseClient();
      if (!sb) return memTickets;
      const { data, error } = await sb.from('tickets').select('*').order('numero', { ascending: false });
      if (error) {
        console.error('dbListTickets Supabase error:', error.message);
        return memTickets;
      }
      return data || [];
    }

    if (runtimeConfig.provider === 'drive') {
      const res = await driveRequest('listTickets');
      return (res.tickets || []).sort((a, b) => Number(b.numero) - Number(a.numero));
    }

    return [...memTickets].sort((a, b) => Number(b.numero) - Number(a.numero));
  } catch (e) {
    console.error('dbListTickets error:', e.message);
    return memTickets;
  }
}

async function dbCreateTicket(payload) {
  const now = new Date().toISOString();
  const baseTicket = {
    asunto: payload.asunto || 'Sin asunto',
    descripcion: payload.descripcion || '',
    categoria: payload.categoria || 'Soporte General',
    prioridad: payload.prioridad || 'Media',
    estado: payload.estado || 'Abierto',
    area: payload.area || 'Soporte TI',
    solicitante_nombre: payload.solicitante_nombre || 'Usuario',
    solicitante_correo: (payload.solicitante_correo || '').toLowerCase(),
    agente_user: payload.agente_user || null,
    agente_nombre: payload.agente_nombre || null,
    origen: payload.origen || 'Web',
    mensajes: Array.isArray(payload.mensajes) && payload.mensajes.length
      ? payload.mensajes
      : [{
          autor: payload.solicitante_nombre || 'Usuario',
          rol: 'solicitante',
          texto: payload.descripcion || payload.asunto || '',
          fecha: now
        }],
    cloud_sync: null,
    creado_en: now,
    resuelto_en: null
  };

  if (runtimeConfig.provider === 'supabase') {
    const sb = getSupabaseClient();
    if (sb) {
      const existing = await dbListTickets();
      const maxNum = existing.reduce((m, t) => Math.max(m, Number(t.numero) || 0), 100);
      const record = { ...baseTicket, numero: maxNum + 1 };
      const { data, error } = await sb.from('tickets').insert(record).select().single();
      if (error) {
        console.error('Supabase insert error:', error.message);
        throw new Error(`Error en Supabase al crear ticket: ${error.message}`);
      }
      if (data) return data;
    }
  }

  if (runtimeConfig.provider === 'drive') {
    const res = await driveRequest('createTicket', { payload: baseTicket });
    if (res.ticket) return res.ticket;
  }

  const maxNum = memTickets.reduce((m, t) => Math.max(m, Number(t.numero) || 0), 100);
  const created = { id: crypto.randomUUID(), numero: maxNum + 1, ...baseTicket };
  memTickets.unshift(created);
  return created;
}

async function dbUpdateTicket(id, updates) {
  if (runtimeConfig.provider === 'supabase') {
    const sb = getSupabaseClient();
    if (sb) {
      const { data, error } = await sb.from('tickets').update(updates).eq('id', id).select().single();
      if (!error && data) return data;
    }
  }

  if (runtimeConfig.provider === 'drive') {
    const res = await driveRequest('updateTicket', { id, updates });
    if (res.ticket) return res.ticket;
  }

  const idx = memTickets.findIndex(t => String(t.id) === String(id));
  if (idx === -1) throw
