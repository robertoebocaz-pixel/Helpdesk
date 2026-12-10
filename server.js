try { require('dotenv').config(); } catch (_) {}
const express = require('express');
const crypto = require('crypto');
const path = require('path');
const fs = require('fs');
const { createClient } = require('@supabase/supabase-js');

const app = express();
const PORT = process.env.PORT || 10000;
const LOCAL_DB_CONFIG_PATH = path.join(__dirname, 'db-config.json');

function loadLocalDbSettings() {
  try {
    if (fs.existsSync(LOCAL_DB_CONFIG_PATH)) {
      return JSON.parse(fs.readFileSync(LOCAL_DB_CONFIG_PATH, 'utf8'));
    }
  } catch (e) {
    console.warn('Aviso leyendo db-config.json:', e.message);
  }
  return {};
}

function saveLocalDbSettings(settings) {
  try {
    fs.writeFileSync(LOCAL_DB_CONFIG_PATH, JSON.stringify(settings, null, 2), 'utf8');
    return true;
  } catch (e) {
    console.warn('No se pudo guardar db-config.json local:', e.message);
    return false;
  }
}

const savedLocal = loadLocalDbSettings();

// ==========================================================
// VARIABLES DE ENTORNO (ARRANQUE MULTI-MOTOR)
// ==========================================================
const SESSION_SECRET = (process.env.SESSION_SECRET || 'helpdesk-pcint-secret-2026').trim();
const INITIAL_ADMIN_PASS = (process.env.INITIAL_ADMIN_PASS || 'Admin1234!').trim();
const ADMIN_EMAIL = (process.env.ADMIN_EMAIL || process.env.MAIL_FROM || '').trim().toLowerCase();
const BREVO_API_KEY = (process.env.BREVO_API_KEY || '').trim();
const MAIL_FROM = (process.env.MAIL_FROM || '').trim();
const MAIL_FROM_NAME = (process.env.MAIL_FROM_NAME || 'Mesa de Servicio TI').trim();
const INBOUND_WEBHOOK_KEY = (process.env.INBOUND_WEBHOOK_KEY || '').trim();

// Estado activo del motor de base de datos (prioriza db-config.json local en servidor físico o env vars en Render)
let activeDbSettings = {
  provider: (savedLocal.provider || process.env.DB_PROVIDER || (process.env.SUPABASE_URL ? 'supabase' : (process.env.SP_SITE_ID ? 'sharepoint' : (process.env.DRIVE_DB_WEBHOOK_URL ? 'drive' : 'supabase')))).trim().toLowerCase(),
  // Supabase
  supabaseUrl: (savedLocal.supabaseUrl || process.env.SUPABASE_URL || '').trim(),
  supabaseKey: (savedLocal.supabaseKey || process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_SERVICE_KEY || '').trim(),
  // SharePoint (Listas via Graph API)
  spTenantId: (savedLocal.spTenantId || process.env.SP_TENANT_ID || '').trim(),
  spClientId: (savedLocal.spClientId || process.env.SP_CLIENT_ID || '').trim(),
  spClientSecret: (savedLocal.spClientSecret || process.env.SP_CLIENT_SECRET || '').trim(),
  spSiteId: (savedLocal.spSiteId || process.env.SP_SITE_ID || '').trim(),
  spConfigList: (savedLocal.spConfigList || process.env.SP_CONFIG_LIST || 'helpdesk_config').trim(),
  spTicketsList: (savedLocal.spTicketsList || process.env.SP_TICKETS_LIST || 'tickets').trim(),
  // Google Drive (Google Sheets via Apps Script)
  driveDbWebhookUrl: (savedLocal.driveDbWebhookUrl || process.env.DRIVE_DB_WEBHOOK_URL || '').trim(),
  driveDbSecret: (savedLocal.driveDbSecret || process.env.DRIVE_DB_SECRET || '').trim(),
  // Persistencia automática en Render API (opcional, solo si se despliega en Render)
  renderApiKey: (savedLocal.renderApiKey || process.env.RENDER_API_KEY || '').trim(),
  renderServiceId: (savedLocal.renderServiceId || process.env.RENDER_SERVICE_ID || '').trim()
};

app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true, limit: '10mb' }));
app.use(express.static(__dirname));

// ==========================================================
// UTILIDADES DE SEGURIDAD (HASHING Y TOKENS)
// ==========================================================
function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(String(password), salt, 64).toString('hex');
  return `${salt}:${hash}`;
}

function verifyPassword(password, stored) {
  if (!stored) return false;
  if (!stored.includes(':')) {
    return String(password) === String(stored);
  }
  const [salt, key] = stored.split(':');
  const keyBuffer = Buffer.from(key, 'hex');
  const derivedKey = crypto.scryptSync(String(password), salt, 64);
  if (keyBuffer.length !== derivedKey.length) return false;
  return crypto.timingSafeEqual(keyBuffer, derivedKey);
}

function signToken(payload) {
  const data = Buffer.from(JSON.stringify({ ...payload, exp: Date.now() + 12 * 3600 * 1000 })).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  return `${data}.${sig}`;
}

function verifyToken(token) {
  if (!token || !token.includes('.')) return null;
  const [data, sig] = token.split('.');
  const expected = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  if (sig !== expected) return null;
  try {
    const parsed = JSON.parse(Buffer.from(data, 'base64url').toString('utf8'));
    if (parsed.exp && Date.now() > parsed.exp) return null;
    return parsed;
  } catch {
    return null;
  }
}

const DEFAULT_CONFIG = {
  empresa: { nombre: 'PCint', correo: MAIL_FROM || '' },
  logo: null,
  loginBg: null,
  categorias: [
    'Soporte General',
    'Correo / Microsoft 365',
    'Redes / VPN / WiFi',
    'Hardware / Impresoras',
    'ERP Softland / Sistemas',
    'Accesos y Contraseñas'
  ],
  usuarios: [
    {
      user: 'admin',
      nombre: 'Administrador TI',
      correo: ADMIN_EMAIL,
      rol: 'admin',
      pass: hashPassword(INITIAL_ADMIN_PASS)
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

function normalizeLoadedConfig(rawCfg) {
  const cfg = { ...DEFAULT_CONFIG, ...(rawCfg || {}) };
  let dirty = false;
  if (!Array.isArray(cfg.usuarios) || !cfg.usuarios.length) {
    cfg.usuarios = [{
      user: 'admin',
      nombre: 'Administrador TI',
      correo: ADMIN_EMAIL,
      rol: 'admin',
      pass: hashPassword(INITIAL_ADMIN_PASS)
    }];
    dirty = true;
  } else if (process.env.INITIAL_ADMIN_PASS) {
    const adminIdx = cfg.usuarios.findIndex(u => u.user.toLowerCase() === 'admin');
    if (adminIdx !== -1) {
      if (!verifyPassword(INITIAL_ADMIN_PASS, cfg.usuarios[adminIdx].pass)) {
        cfg.usuarios[adminIdx].pass = hashPassword(INITIAL_ADMIN_PASS);
        dirty = true;
      }
      if (ADMIN_EMAIL && cfg.usuarios[adminIdx].correo !== ADMIN_EMAIL) {
        cfg.usuarios[adminIdx].correo = ADMIN_EMAIL;
        dirty = true;
      }
    }
  }
  return { cfg, dirty };
}

// ==========================================================
// ADAPTADOR 1: SUPABASE
// ==========================================================
function getSupabaseClient(settings = activeDbSettings) {
  if (!settings.supabaseUrl || !settings.supabaseKey) {
    throw new Error('Faltan credenciales de Supabase (URL o Service Role Key).');
  }
  return createClient(settings.supabaseUrl, settings.supabaseKey, {
    auth: { persistSession: false, autoRefreshToken: false }
  });
}

const supabaseAdapter = {
  async test(settings) {
    const sb = getSupabaseClient(settings);
    const { error } = await sb.from('helpdesk_config').select('id').limit(1);
    if (error) throw new Error(`Supabase respondió: ${error.message}`);
    return 'Conexión exitosa con Supabase PostgreSQL.';
  },
  async getConfig(settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { data, error } = await sb.from('helpdesk_config').select('data').eq('id', 1).maybeSingle();
    if (error) throw new Error(`Error Supabase (helpdesk_config): ${error.message}`);
    if (!data) {
      const initial = JSON.parse(JSON.stringify(DEFAULT_CONFIG));
      initial.usuarios[0].pass = hashPassword(INITIAL_ADMIN_PASS);
      initial.usuarios[0].correo = ADMIN_EMAIL;
      const { error: insErr } = await sb.from('helpdesk_config').insert({ id: 1, data: initial, updated_at: new Date().toISOString() });
      if (insErr) throw new Error(insErr.message);
      return initial;
    }
    const { cfg, dirty } = normalizeLoadedConfig(data.data);
    if (dirty) await this.saveConfig(cfg, settings);
    return cfg;
  },
  async saveConfig(newData, settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { error } = await sb.from('helpdesk_config').upsert({ id: 1, data: newData, updated_at: new Date().toISOString() }, { onConflict: 'id' });
    if (error) throw new Error(error.message);
    return newData;
  },
  async listTickets(settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { data, error } = await sb.from('tickets').select('*').order('numero', { ascending: false });
    if (error) throw new Error(error.message);
    return data || [];
  },
  async createTicket(payload, settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { data, error } = await sb.from('tickets').insert(payload).select().single();
    if (error) throw new Error(error.message);
    return data;
  },
  async updateTicket(id, updates, settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { data, error } = await sb.from('tickets').update(updates).eq('id', id).select().single();
    if (error) throw new Error(error.message);
    return data;
  },
  async deleteTicket(id, settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { error } = await sb.from('tickets').delete().eq('id', id);
    if (error) throw new Error(error.message);
    return true;
  },
  async findTicketByNumAndEmail(numero, correo, settings = activeDbSettings) {
    const sb = getSupabaseClient(settings);
    const { data, error } = await sb.from('tickets').select('*').eq('numero', Number(numero)).ilike('solicitante_correo', correo).maybeSingle();
    if (error) throw new Error(error.message);
    return data;
  }
};

// ==========================================================
// ADAPTADOR 2: MICROSOFT SHAREPOINT (LISTAS VIA GRAPH API)
// ==========================================================
let spTokenCache = { token: '', exp: 0, key: '' };

async function getGraphToken(settings = activeDbSettings) {
  const { spTenantId, spClientId, spClientSecret } = settings;
  if (!spTenantId || !spClientId || !spClientSecret) {
    throw new Error('Faltan credenciales de Entra ID / SharePoint (Tenant ID, Client ID o Secret).');
  }
  const cacheKey = `${spTenantId}:${spClientId}:${spClientSecret.slice(0, 6)}`;
  if (spTokenCache.token && spTokenCache.key === cacheKey && Date.now() < spTokenCache.exp) {
    return spTokenCache.token;
  }
  const resp = await fetch(`https://login.microsoftonline.com/${spTenantId}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: spClientId,
      client_secret: spClientSecret,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials'
    })
  });
  const data = await resp.json();
  if (!data.access_token) {
    throw new Error(`Error autenticando en Entra ID: ${data.error_description || data.error || 'Token vacío'}`);
  }
  spTokenCache = { token: data.access_token, exp: Date.now() + (Number(data.expires_in || 3500) - 120) * 1000, key: cacheKey };
  return data.access_token;
}

async function graphFetch(url, options = {}, settings = activeDbSettings) {
  const token = await getGraphToken(settings);
  const resp = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json',
      ...(options.headers || {})
    }
  });
  if (resp.status === 204) return null;
  const text = await resp.text();
  let json = {};
  try { json = text ? JSON.parse(text) : {}; } catch {}
  if (!resp.ok) {
    throw new Error(`Graph API (${resp.status}): ${json.error?.message || text || 'Error en SharePoint'}`);
  }
  return json;
}

async function ensureSharePointSchema(settings = activeDbSettings) {
  const siteId = settings.spSiteId;
  if (!siteId) throw new Error('Falta Site ID de SharePoint.');
  const listsResp = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${siteId}/lists?$select=id,name,displayName`, {}, settings);
  const existing = listsResp.value || [];

  const ensureList = async (listName, columns) => {
    let found = existing.find(l => l.name === listName || l.displayName === listName);
    if (!found) {
      found = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${siteId}/lists`, {
        method: 'POST',
        body: JSON.stringify({
          displayName: listName,
          columns,
          list: { template: 'genericList' }
        })
      }, settings);
    }
    return found.id;
  };

  const cfgListId = await ensureList(settings.spConfigList || 'helpdesk_config', [
    { name: 'ConfigJson', text: { allowMultipleLines: true } },
    { name: 'UpdatedAt', text: {} }
  ]);

  const tktListId = await ensureList(settings.spTicketsList || 'tickets', [
    { name: 'Numero', number: { decimalPlaces: 'zero' } },
    { name: 'Asunto', text: {} },
    { name: 'Descripcion', text: { allowMultipleLines: true } },
    { name: 'Categoria', text: {} },
    { name: 'Prioridad', text: {} },
    { name: 'Estado', text: {} },
    { name: 'SolicitanteNombre', text: {} },
    { name: 'SolicitanteCorreo', text: {} },
    { name: 'AgenteUser', text: {} },
    { name: 'AgenteNombre', text: {} },
    { name: 'Origen', text: {} },
    { name: 'MensajesJson', text: { allowMultipleLines: true } },
    { name: 'CloudSyncJson', text: { allowMultipleLines: true } },
    { name: 'CreadoEn', text: {} },
    { name: 'ResueltoEn', text: {} }
  ]);

  return { cfgListId, tktListId };
}

function spItemToTicket(item) {
  const f = item.fields || {};
  let mensajes = [];
  let cloud_sync = null;
  try { mensajes = f.MensajesJson ? JSON.parse(f.MensajesJson) : []; } catch {}
  try { cloud_sync = f.CloudSyncJson ? JSON.parse(f.CloudSyncJson) : null; } catch {}
  return {
    id: String(item.id),
    numero: Number(f.Numero || item.id || 0),
    asunto: f.Asunto || f.Title || '',
    descripcion: f.Descripcion || '',
    categoria: f.Categoria || 'Soporte General',
    prioridad: f.Prioridad || 'Media',
    estado: f.Estado || 'Abierto',
    solicitante_nombre: f.SolicitanteNombre || '',
    solicitante_correo: f.SolicitanteCorreo || '',
    agente_user: f.AgenteUser || null,
    agente_nombre: f.AgenteNombre || null,
    origen: f.Origen || 'Web',
    mensajes,
    cloud_sync,
    creado_en: f.CreadoEn || item.createdDateTime || new Date().toISOString(),
    resuelto_en: f.ResueltoEn || null
  };
}

const sharepointAdapter = {
  async test(settings) {
    const { cfgListId, tktListId } = await ensureSharePointSchema(settings);
    return `Conexión exitosa con SharePoint. Listas listas (${cfgListId.slice(0, 8)}... / ${tktListId.slice(0, 8)}...).`;
  },
  async getConfig(settings = activeDbSettings) {
    const { cfgListId } = await ensureSharePointSchema(settings);
    const items = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${cfgListId}/items?$expand=fields&$top=5`, {}, settings);
    const first = (items.value || [])[0];
    if (!first || !first.fields?.ConfigJson) {
      const initial = JSON.parse(JSON.stringify(DEFAULT_CONFIG));
      initial.usuarios[0].pass = hashPassword(INITIAL_ADMIN_PASS);
      initial.usuarios[0].correo = ADMIN_EMAIL;
      await this.saveConfig(initial, settings);
      return initial;
    }
    const parsed = JSON.parse(first.fields.ConfigJson);
    const { cfg, dirty } = normalizeLoadedConfig(parsed);
    if (dirty) await this.saveConfig(cfg, settings);
    return cfg;
  },
  async saveConfig(newData, settings = activeDbSettings) {
    const { cfgListId } = await ensureSharePointSchema(settings);
    const items = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${cfgListId}/items?$select=id&$top=5`, {}, settings);
    const first = (items.value || [])[0];
    const fields = {
      Title: 'ConfiguracionPrincipal',
      ConfigJson: JSON.stringify(newData),
      UpdatedAt: new Date().toISOString()
    };
    if (first) {
      await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${cfgListId}/items/${first.id}/fields`, {
        method: 'PATCH',
        body: JSON.stringify(fields)
      }, settings);
    } else {
      await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${cfgListId}/items`, {
        method: 'POST',
        body: JSON.stringify({ fields })
      }, settings);
    }
    return newData;
  },
  async listTickets(settings = activeDbSettings) {
    const { tktListId } = await ensureSharePointSchema(settings);
    const res = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${tktListId}/items?$expand=fields&$top=999`, {}, settings);
    return (res.value || []).map(spItemToTicket).sort((a, b) => b.numero - a.numero);
  },
  async createTicket(payload, settings = activeDbSettings) {
    const { tktListId } = await ensureSharePointSchema(settings);
    const actuales = await this.listTickets(settings);
    const maxNum = actuales.reduce((m, t) => Math.max(m, Number(t.numero) || 0), 100);
    const nextNum = maxNum + 1;
    const fields = {
      Title: `TKT-${nextNum}`,
      Numero: nextNum,
      Asunto: payload.asunto,
      Descripcion: payload.descripcion || '',
      Categoria: payload.categoria || 'Soporte General',
      Prioridad: payload.prioridad || 'Media',
      Estado: payload.estado || 'Abierto',
      SolicitanteNombre: payload.solicitante_nombre || '',
      SolicitanteCorreo: payload.solicitante_correo || '',
      AgenteUser: payload.agente_user || '',
      AgenteNombre: payload.agente_nombre || '',
      Origen: payload.origen || 'Web',
      MensajesJson: JSON.stringify(payload.mensajes || []),
      CloudSyncJson: payload.cloud_sync ? JSON.stringify(payload.cloud_sync) : '',
      CreadoEn: payload.creado_en || new Date().toISOString(),
      ResueltoEn: payload.resuelto_en || ''
    };
    const created = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${tktListId}/items`, {
      method: 'POST',
      body: JSON.stringify({ fields })
    }, settings);
    return spItemToTicket(created);
  },
  async updateTicket(id, updates, settings = activeDbSettings) {
    const { tktListId } = await ensureSharePointSchema(settings);
    const fields = {};
    if (updates.estado !== undefined) fields.Estado = updates.estado;
    if (updates.prioridad !== undefined) fields.Prioridad = updates.prioridad;
    if (updates.categoria !== undefined) fields.Categoria = updates.categoria;
    if (updates.agente_user !== undefined) fields.AgenteUser = updates.agente_user || '';
    if (updates.agente_nombre !== undefined) fields.AgenteNombre = updates.agente_nombre || '';
    if (updates.mensajes !== undefined) fields.MensajesJson = JSON.stringify(updates.mensajes);
    if (updates.cloud_sync !== undefined) fields.CloudSyncJson = JSON.stringify(updates.cloud_sync);
    if (updates.resuelto_en !== undefined) fields.ResueltoEn = updates.resuelto_en || '';

    await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${tktListId}/items/${encodeURIComponent(id)}/fields`, {
      method: 'PATCH',
      body: JSON.stringify(fields)
    }, settings);
    const item = await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${tktListId}/items/${encodeURIComponent(id)}?$expand=fields`, {}, settings);
    return spItemToTicket(item);
  },
  async deleteTicket(id, settings = activeDbSettings) {
    const { tktListId } = await ensureSharePointSchema(settings);
    await graphFetch(`https://graph.microsoft.com/v1.0/sites/${settings.spSiteId}/lists/${tktListId}/items/${encodeURIComponent(id)}`, {
      method: 'DELETE'
    }, settings);
    return true;
  },
  async findTicketByNumAndEmail(numero, correo, settings = activeDbSettings) {
    const all = await this.listTickets(settings);
    return all.find(t => Number(t.numero) === Number(numero) && String(t.solicitante_correo).toLowerCase() === correo) || null;
  }
};

// ==========================================================
// ADAPTADOR 3: GOOGLE DRIVE (GOOGLE SHEETS VIA APPS SCRIPT)
// ==========================================================
async function driveRpc(action, body = {}, settings = activeDbSettings) {
  if (!settings.driveDbWebhookUrl) {
    throw new Error('Falta URL Web App de Google Apps Script para Google Drive.');
  }
  const resp = await fetch(settings.driveDbWebhookUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      secret: settings.driveDbSecret || '',
      action,
      ...body
    })
  });
  const text = await resp.text();
  let data = {};
  try { data = JSON.parse(text); } catch {
    throw new Error(`Respuesta inválida de Google Apps Script (${resp.status}). Verifica permisos de implementación.`);
  }
  if (!resp.ok || data.error) {
    throw new Error(data.error || `Error en Google Drive Apps Script (${resp.status})`);
  }
  return data;
}

const driveAdapter = {
  async test(settings) {
    const res = await driveRpc('ping', {}, settings);
    return res.message || 'Conexión exitosa con Google Drive (Google Sheets).';
  },
  async getConfig(settings = activeDbSettings) {
    const res = await driveRpc('getConfig', {}, settings);
    if (!res.data) {
      const initial = JSON.parse(JSON.stringify(DEFAULT_CONFIG));
      initial.usuarios[0].pass = hashPassword(INITIAL_ADMIN_PASS);
      initial.usuarios[0].correo = ADMIN_EMAIL;
      await this.saveConfig(initial, settings);
      return initial;
    }
    const { cfg, dirty } = normalizeLoadedConfig(res.data);
    if (dirty) await this.saveConfig(cfg, settings);
    return cfg;
  },
  async saveConfig(newData, settings = activeDbSettings) {
    await driveRpc('saveConfig', { data: newData }, settings);
    return newData;
  },
  async listTickets(settings = activeDbSettings) {
    const res = await driveRpc('listTickets', {}, settings);
    return (res.tickets || []).sort((a, b) => Number(b.numero) - Number(a.numero));
  },
  async createTicket(payload, settings = activeDbSettings) {
    const res = await driveRpc('createTicket', { payload }, settings);
    return res.ticket;
  },
  async updateTicket(id, updates, settings = activeDbSettings) {
    const res = await driveRpc('updateTicket', { id, updates }, settings);
    return res.ticket;
  },
  async deleteTicket(id, settings = activeDbSettings) {
    await driveRpc('deleteTicket', { id }, settings);
    return true;
  },
  async findTicketByNumAndEmail(numero, correo, settings = activeDbSettings) {
    const all = await this.listTickets(settings);
    return all.find(t => Number(t.numero) === Number(numero) && String(t.solicitante_correo).toLowerCase() === correo) || null;
  }
};

function getDbAdapter(provider = activeDbSettings.provider) {
  if (provider === 'sharepoint') return sharepointAdapter;
  if (provider === 'drive') return driveAdapter;
  return supabaseAdapter;
}

async function getConfig() {
  return getDbAdapter().getConfig();
}

async function saveConfig(newData) {
  return getDbAdapter().saveConfig(newData);
}

function sanitizeConfigForClient(cfg) {
  const copy = JSON.parse(JSON.stringify(cfg));
  if (Array.isArray(copy.usuarios)) {
    copy.usuarios = copy.usuarios.map(({ pass, ...rest }) => rest);
  }
  if (copy.integraciones && copy.integraciones.spClientSecret) {
    copy.integraciones.spClientSecret = '';
  }
  return copy;
}

// ==========================================================
// ENVÍO DE CORREOS CON BREVO API
// ==========================================================
async function enviarCorreoBrevo({ toEmail, toName, subject, htmlContent }) {
  if (!BREVO_API_KEY || !MAIL_FROM || !toEmail) {
    return { sent: false, error: 'Servicio de correo no configurado (BREVO_API_KEY / MAIL_FROM).' };
  }
  try {
    const resp = await fetch('https://api.brevo.com/v3/smtp/email', {
      method: 'POST',
      headers: {
        'accept': 'application/json',
        'api-key': BREVO_API_KEY,
        'content-type': 'application/json'
      },
      body: JSON.stringify({
        sender: { name: MAIL_FROM_NAME, email: MAIL_FROM },
        to: [{ email: toEmail, name: toName || toEmail }],
        subject,
        htmlContent
      })
    });
    if (!resp.ok) {
      const errTxt = await resp.text();
      return { sent: false, error: `Brevo ${resp.status}: ${errTxt}` };
    }
    return { sent: true };
  } catch (e) {
    return { sent: false, error: e.message };
  }
}

// ==========================================================
// MIDDLEWARES DE AUTENTICACIÓN
// ==========================================================
function requireAuth(req, res, next) {
  const authHeader = req.headers.authorization || '';
  const token = authHeader.startsWith('Bearer ') ? authHeader.slice(7) : null;
  const decoded = verifyToken(token);
  if (!decoded) return res.status(401).json({ error: 'Sesión no válida o expirada' });
  req.user = decoded;
  next();
}

function requireAdmin(req, res, next) {
  if (!req.user || req.user.rol !== 'admin') {
    return res.status(403).json({ error: 'Requiere permisos de administrador' });
  }
  next();
}

// ==========================================================
// ENDPOINTS PÚBLICOS (BRANDING, LOGIN, PORTAL, CHAT, WEBHOOK)
// ==========================================================
app.get('/api/branding', async (req, res) => {
  try {
    const cfg = await getConfig();
    res.json({
      nombre: cfg.empresa?.nombre || 'PCint',
      logo: cfg.logo || null,
      loginBg: cfg.loginBg || null,
      dbProvider: activeDbSettings.provider
    });
  } catch (e) {
    res.json({
      nombre: 'PCint',
      logo: null,
      loginBg: null,
      dbProvider: activeDbSettings.provider,
      dbWarning: e.message
    });
  }
});

app.post('/api/login', async (req, res) => {
  try {
    const { user, pass } = req.body || {};
    if (!user || !pass) return res.status(400).json({ error: 'Completa usuario y contraseña' });

    const loginInput = String(user).trim().toLowerCase();
    const cfg = await getConfig();

    const found = (cfg.usuarios || []).find(u =>
      u.user.toLowerCase() === loginInput ||
      (u.correo && u.correo.trim().toLowerCase() === loginInput)
    );

    if (!found || !verifyPassword(pass, found.pass)) {
      return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
    }

    const userSafe = { user: found.user, nombre: found.nombre, correo: found.correo || '', rol: found.rol };
    const token = signToken(userSafe);
    res.json({ token, user: userSafe, dbProvider: activeDbSettings.provider });
  } catch (e) {
    console.error('Error en /api/login:', e.message);
    res.status(500).json({ error: `Error de conexión con ${activeDbSettings.provider}: ${e.message}` });
  }
});

app.post('/api/portal/tickets', async (req, res) => {
  try {
    const { nombre, correo, asunto, descripcion } = req.body || {};
    if (!nombre || !correo || !asunto || !descripcion) {
      return res.status(400).json({ error: 'Todos los campos son obligatorios' });
    }

    const cfg = await getConfig();
    const catDefault = (cfg.categorias && cfg.categorias[0]) || 'Soporte General';
    const ahora = new Date().toISOString();
    const mensajes = [{
      autor: nombre.trim(),
      rol: 'solicitante',
      texto: descripcion.trim(),
      fecha: ahora
    }];

    const data = await getDbAdapter().createTicket({
      asunto: asunto.trim(),
      descripcion: descripcion.trim(),
      categoria: catDefault,
      prioridad: 'Media',
      estado: 'Abierto',
      solicitante_nombre: nombre.trim(),
      solicitante_correo: correo.trim().toLowerCase(),
      origen: 'Portal Público',
      mensajes,
      creado_en: ahora
    });

    await enviarCorreoBrevo({
      toEmail: data.solicitante_correo,
      toName: data.solicitante_nombre,
      subject: `[Ticket #TKT-${data.numero}] Solicitud recibida: ${data.asunto}`,
      htmlContent: `<p>Hola <strong>${data.solicitante_nombre}</strong>,</p>
        <p>Hemos recibido tu requerimiento con el número <strong>#TKT-${data.numero}</strong>.</p>
        <p><strong>Asunto:</strong> ${data.asunto}</p>
        <p>Puedes consultar el estado o chatear con nuestro equipo en línea usando tu número de ticket y correo.</p>`
    });

    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/portal/seguimiento', async (req, res) => {
  try {
    const rawNum = String(req.body?.numero || '').replace(/[^0-9]/g, '');
    const correo = String(req.body?.correo || '').trim().toLowerCase();
    if (!rawNum || !correo) {
      return res.status(400).json({ error: 'Ingresa el número de ticket y tu correo' });
    }

    const data = await getDbAdapter().findTicketByNumAndEmail(Number(rawNum), correo);
    if (!data) return res.status(404).json({ error: 'No se encontró un ticket con ese número y correo' });

    const publicMensajes = (Array.isArray(data.mensajes) ? data.mensajes : []).filter(m => m.rol !== 'nota_interna');
    res.json({ ...data, mensajes: publicMensajes });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/portal/seguimiento/mensaje', async (req, res) => {
  try {
    const rawNum = String(req.body?.numero || '').replace(/[^0-9]/g, '');
    const correo = String(req.body?.correo || '').trim().toLowerCase();
    const texto = String(req.body?.texto || '').trim();
    if (!rawNum || !correo || !texto) {
      return res.status(400).json({ error: 'Datos incompletos' });
    }

    const db = getDbAdapter();
    const ticket = await db.findTicketByNumAndEmail(Number(rawNum), correo);
    if (!ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const mensajes = Array.isArray(ticket.mensajes) ? [...ticket.mensajes] : [];
    mensajes.push({
      autor: ticket.solicitante_nombre,
      rol: 'solicitante',
      texto,
      fecha: new Date().toISOString()
    });

    const nuevoEstado = ticket.estado === 'Resuelto' || ticket.estado === 'Cerrado' ? 'Abierto' : ticket.estado;
    const updated = await db.updateTicket(ticket.id, { mensajes, estado: nuevoEstado });

    const publicMensajes = (updated.mensajes || []).filter(m => m.rol !== 'nota_interna');
    res.json({ ...updated, mensajes: publicMensajes });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Webhook correo entrante -> Ticket automático
app.post('/api/webhooks/email', async (req, res) => {
  try {
    const key = req.query.key || req.headers['x-webhook-key'] || '';
    if (INBOUND_WEBHOOK_KEY && key !== INBOUND_WEBHOOK_KEY) {
      return res.status(401).json({ error: 'Webhook key inválida' });
    }

    const body = req.body || {};
    const fromRaw = body.sender?.email || body.from || body.email || '';
    const fromName = body.sender?.name || body.fromName || fromRaw.split('@')[0] || 'Usuario Correo';
    const subject = body.subject || 'Solicitud vía Correo Electrónico';
    const text = body.text || body['body-plain'] || body.html || '(Sin contenido)';

    if (!fromRaw) return res.status(400).json({ error: 'Remitente no detectado' });

    const cfg = await getConfig();
    const ahora = new Date().toISOString();
    const data = await getDbAdapter().createTicket({
      asunto: String(subject).slice(0, 200),
      descripcion: String(text).slice(0, 5000),
      categoria: (cfg.categorias && cfg.categorias[0]) || 'Soporte General',
      prioridad: 'Media',
      estado: 'Abierto',
      solicitante_nombre: String(fromName).slice(0, 120),
      solicitante_correo: String(fromRaw).trim().toLowerCase(),
      origen: 'Correo Entrante',
      mensajes: [{
        autor: fromName,
        rol: 'solicitante',
        texto: String(text).slice(0, 5000),
        fecha: ahora
      }],
      creado_en: ahora
    });

    res.json({ ok: true, ticket: data.numero });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// ENDPOINTS DE MOTOR DE BASE DE DATOS (SUPABASE / SHAREPOINT / DRIVE)
// ==========================================================
function buildCandidateSettings(body = {}) {
  const provider = (body.provider || activeDbSettings.provider).trim().toLowerCase();
  return {
    provider,
    supabaseUrl: (body.supabaseUrl !== undefined ? body.supabaseUrl : activeDbSettings.supabaseUrl).trim(),
    supabaseKey: body.supabaseKey ? body.supabaseKey.trim() : activeDbSettings.supabaseKey,
    spTenantId: (body.spTenantId !== undefined ? body.spTenantId : activeDbSettings.spTenantId).trim(),
    spClientId: (body.spClientId !== undefined ? body.spClientId : activeDbSettings.spClientId).trim(),
    spClientSecret: body.spClientSecret ? body.spClientSecret.trim() : activeDbSettings.spClientSecret,
    spSiteId: (body.spSiteId !== undefined ? body.spSiteId : activeDbSettings.spSiteId).trim(),
    spConfigList: (body.spConfigList || activeDbSettings.spConfigList || 'helpdesk_config').trim(),
    spTicketsList: (body.spTicketsList || activeDbSettings.spTicketsList || 'tickets').trim(),
    driveDbWebhookUrl: (body.driveDbWebhookUrl !== undefined ? body.driveDbWebhookUrl : activeDbSettings.driveDbWebhookUrl).trim(),
    driveDbSecret: body.driveDbSecret ? body.driveDbSecret.trim() : activeDbSettings.driveDbSecret,
    renderApiKey: body.renderApiKey ? body.renderApiKey.trim() : activeDbSettings.renderApiKey,
    renderServiceId: (body.renderServiceId !== undefined ? body.renderServiceId : activeDbSettings.renderServiceId).trim()
  };
}

async function persistToRenderEnvVars(settings) {
  const { renderApiKey, renderServiceId } = settings;
  if (!renderApiKey || !renderServiceId) {
    return { persisted: false, reason: 'Sin credenciales de Render API configuradas (se mantiene en memoria).' };
  }

  const headers = {
    Authorization: `Bearer ${renderApiKey}`,
    'Content-Type': 'application/json',
    Accept: 'application/json'
  };

  // 1. Obtener variables existentes en Render para no borrar otras (como BREVO_API_KEY, SESSION_SECRET, etc.)
  const getResp = await fetch(`https://api.render.com/v1/services/${encodeURIComponent(renderServiceId)}/env-vars`, { headers });
  if (!getResp.ok) {
    const errTxt = await getResp.text();
    throw new Error(`No se pudo leer variables de Render (${getResp.status}): ${errTxt}`);
  }
  const existingList = await getResp.json();
  const envMap = new Map();
  for (const item of existingList) {
    const ev = item.envVar || item;
    if (ev && ev.key) envMap.set(ev.key, ev.value ?? '');
  }

  // 2. Actualizar claves del motor activo
  envMap.set('DB_PROVIDER', settings.provider);
  envMap.set('RENDER_API_KEY', renderApiKey);
  envMap.set('RENDER_SERVICE_ID', renderServiceId);

  if (settings.supabaseUrl) envMap.set('SUPABASE_URL', settings.supabaseUrl);
  if (settings.supabaseKey) envMap.set('SUPABASE_SERVICE_ROLE_KEY', settings.supabaseKey);

  if (settings.spTenantId) envMap.set('SP_TENANT_ID', settings.spTenantId);
  if (settings.spClientId) envMap.set('SP_CLIENT_ID', settings.spClientId);
  if (settings.spClientSecret) envMap.set('SP_CLIENT_SECRET', settings.spClientSecret);
  if (settings.spSiteId) envMap.set('SP_SITE_ID', settings.spSiteId);
  if (settings.spConfigList) envMap.set('SP_CONFIG_LIST', settings.spConfigList);
  if (settings.spTicketsList) envMap.set('SP_TICKETS_LIST', settings.spTicketsList);

  if (settings.driveDbWebhookUrl) envMap.set('DRIVE_DB_WEBHOOK_URL', settings.driveDbWebhookUrl);
  if (settings.driveDbSecret) envMap.set('DRIVE_DB_SECRET', settings.driveDbSecret);

  const payload = Array.from(envMap.entries()).map(([key, value]) => ({ key, value: String(value) }));

  const putResp = await fetch(`https://api.render.com/v1/services/${encodeURIComponent(renderServiceId)}/env-vars`, {
    method: 'PUT',
    headers,
    body: JSON.stringify(payload)
  });
  if (!putResp.ok) {
    const errTxt = await putResp.text();
    throw new Error(`Error guardando variables en Render (${putResp.status}): ${errTxt}`);
  }

  return { persisted: true };
}

app.get('/api/db-settings', requireAuth, requireAdmin, (req, res) => {
  res.json({
    provider: activeDbSettings.provider,
    supabaseUrl: activeDbSettings.supabaseUrl,
    hasSupabaseKey: Boolean(activeDbSettings.supabaseKey),
    spTenantId: activeDbSettings.spTenantId,
    spClientId: activeDbSettings.spClientId,
    hasSpClientSecret: Boolean(activeDbSettings.spClientSecret),
    spSiteId: activeDbSettings.spSiteId,
    spConfigList: activeDbSettings.spConfigList,
    spTicketsList: activeDbSettings.spTicketsList,
    driveDbWebhookUrl: activeDbSettings.driveDbWebhookUrl,
    hasDriveDbSecret: Boolean(activeDbSettings.driveDbSecret),
    renderServiceId: activeDbSettings.renderServiceId,
    hasRenderApiKey: Boolean(activeDbSettings.renderApiKey)
  });
});

app.post('/api/db-settings/test', requireAuth, requireAdmin, async (req, res) => {
  try {
    const candidate = buildCandidateSettings(req.body || {});
    const adapter = getDbAdapter(candidate.provider);
    const message = await adapter.test(candidate);
    res.json({ ok: true, message });
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});

app.post('/api/db-settings/activate', requireAuth, requireAdmin, async (req, res) => {
  try {
    const candidate = buildCandidateSettings(req.body || {});
    const adapter = getDbAdapter(candidate.provider);
    await adapter.test(candidate);

    // Si el usuario pidió migrar los datos actuales hacia el nuevo motor antes de activarlo
    if (req.body?.migrarDatos) {
      const currentCfg = await getConfig();
      const currentTickets = await getDbAdapter().listTickets();
      await adapter.saveConfig(currentCfg, candidate);
      const destTickets = await adapter.listTickets(candidate);
      const existingNums = new Set(destTickets.map(t => Number(t.numero)));
      for (const t of [...currentTickets].reverse()) {
        if (!existingNums.has(Number(t.numero))) {
          await adapter.createTicket(t, candidate);
        }
      }
    }

    activeDbSettings = candidate;
    const localSaved = saveLocalDbSettings(candidate);

    let renderSync = { persisted: false };
    try {
      renderSync = await persistToRenderEnvVars(candidate);
    } catch (renderErr) {
      renderSync = { persisted: false, warning: renderErr.message };
    }

    const cfg = await getConfig();
    res.json({
      ok: true,
      provider: activeDbSettings.provider,
      localSaved,
      renderSync,
      estado: sanitizeConfigForClient(cfg)
    });
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});

// ==========================================================
// ENDPOINTS PROTEGIDOS (PANEL AGENTES / ADMIN)
// ==========================================================
app.get('/api/estado', requireAuth, async (req, res) => {
  try {
    const cfg = await getConfig();
    res.json({ ...sanitizeConfigForClient(cfg), dbProvider: activeDbSettings.provider });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.put('/api/estado', requireAuth, requireAdmin, async (req, res) => {
  try {
    const cfg = await getConfig();
    const body = req.body || {};

    if (body.empresa !== undefined) cfg.empresa = body.empresa;
    if (body.logo !== undefined) cfg.logo = body.logo;
    if (body.loginBg !== undefined) cfg.loginBg = body.loginBg;
    if (body.categorias !== undefined) cfg.categorias = body.categorias;
    if (body.integraciones !== undefined) {
      const prevSecret = cfg.integraciones?.spClientSecret || '';
      cfg.integraciones = {
        ...cfg.integraciones,
        ...body.integraciones,
        spClientSecret: body.integraciones.spClientSecret ? body.integraciones.spClientSecret : prevSecret
      };
    }

    await saveConfig(cfg);
    res.json({ ok: true, estado: sanitizeConfigForClient(cfg) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios', requireAuth, requireAdmin, async (req, res) => {
  try {
    const { user, nombre, correo, pass, rol } = req.body || {};
    if (!user || !nombre || !pass || pass.length < 8) {
      return res.status(400).json({ error: 'Datos inválidos o contraseña menor a 8 caracteres' });
    }
    const cfg = await getConfig();
    if ((cfg.usuarios || []).some(u => u.user.toLowerCase() === user.trim().toLowerCase())) {
      return res.status(400).json({ error: 'Ese nombre de usuario ya existe' });
    }
    cfg.usuarios.push({
      user: user.trim(),
      nombre: nombre.trim(),
      correo: (correo || '').trim(),
      rol: rol === 'admin' ? 'admin' : 'agente',
      pass: hashPassword(pass)
    });
    await saveConfig(cfg);
    res.json({ usuarios: sanitizeConfigForClient(cfg).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/usuarios/:user', requireAuth, requireAdmin, async (req, res) => {
  try {
    const target = req.params.user;
    if (target === req.user.user) return res.status(400).json({ error: 'No puedes eliminar tu propio usuario' });
    const cfg = await getConfig();
    cfg.usuarios = (cfg.usuarios || []).filter(u => u.user !== target);
    await saveConfig(cfg);
    res.json({ usuarios: sanitizeConfigForClient(cfg).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios/cambiar-clave', requireAuth, async (req, res) => {
  try {
    const { actual, nueva } = req.body || {};
    if (!actual || !nueva || nueva.length < 8) {
      return res.status(400).json({ error: 'La nueva contraseña debe tener al menos 8 caracteres' });
    }
    const cfg = await getConfig();
    const idx = (cfg.usuarios || []).findIndex(u => u.user === req.user.user);
    if (idx === -1 || !verifyPassword(actual, cfg.usuarios[idx].pass)) {
      return res.status(400).json({ error: 'La contraseña actual es incorrecta' });
    }
    cfg.usuarios[idx].pass = hashPassword(nueva);
    await saveConfig(cfg);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// CRUD Y GESTIÓN DE TICKETS
// ==========================================================
app.get('/api/tickets', requireAuth, async (req, res) => {
  try {
    const data = await getDbAdapter().listTickets();
    res.json(data || []);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets', requireAuth, async (req, res) => {
  try {
    const { solicitante_nombre, solicitante_correo, asunto, descripcion, categoria, prioridad, agente_user } = req.body || {};
    if (!solicitante_nombre || !solicitante_correo || !asunto) {
      return res.status(400).json({ error: 'Faltan campos obligatorios' });
    }

    const cfg = await getConfig();
    const ag = (cfg.usuarios || []).find(u => u.user === agente_user);
    const ahora = new Date().toISOString();

    const data = await getDbAdapter().createTicket({
      asunto: asunto.trim(),
      descripcion: (descripcion || '').trim(),
      categoria: categoria || 'Soporte General',
      prioridad: prioridad || 'Media',
      estado: 'Abierto',
      solicitante_nombre: solicitante_nombre.trim(),
      solicitante_correo: solicitante_correo.trim().toLowerCase(),
      agente_user: ag ? ag.user : null,
      agente_nombre: ag ? ag.nombre : null,
      origen: `Manual (${req.user.nombre || req.user.user})`,
      mensajes: [{
        autor: solicitante_nombre.trim(),
        rol: 'solicitante',
        texto: (descripcion || asunto).trim(),
        fecha: ahora
      }],
      creado_en: ahora
    });

    await enviarCorreoBrevo({
      toEmail: data.solicitante_correo,
      toName: data.solicitante_nombre,
      subject: `[Ticket #TKT-${data.numero}] Creado: ${data.asunto}`,
      htmlContent: `<p>Hola <strong>${data.solicitante_nombre}</strong>,</p>
        <p>Se ha registrado tu ticket <strong>#TKT-${data.numero}</strong> en la Mesa de Servicio TI.</p>
        <p><strong>Asunto:</strong> ${data.asunto}</p>`
    });

    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.patch('/api/tickets/:id', requireAuth, async (req, res) => {
  try {
    const { id } = req.params;
    const { estado, prioridad, agente_user, categoria } = req.body || {};
    const cfg = await getConfig();

    const updates = {};
    if (estado !== undefined) {
      updates.estado = estado;
      if (estado === 'Resuelto' || estado === 'Cerrado') {
        updates.resuelto_en = new Date().toISOString();
      }
    }
    if (prioridad !== undefined) updates.prioridad = prioridad;
    if (categoria !== undefined) updates.categoria = categoria;
    if (agente_user !== undefined) {
      const ag = (cfg.usuarios || []).find(u => u.user === agente_user);
      updates.agente_user = ag ? ag.user : null;
      updates.agente_nombre = ag ? ag.nombre : null;
    }

    const data = await getDbAdapter().updateTicket(id, updates);
    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets/:id/responder', requireAuth, async (req, res) => {
  try {
    const { id } = req.params;
    const { texto, nuevo_estado, enviar_email, nota_interna } = req.body || {};
    if (!texto) return res.status(400).json({ error: 'El mensaje no puede estar vacío' });

    const db = getDbAdapter();
    const all = await db.listTickets();
    const ticket = all.find(t => String(t.id) === String(id));
    if (!ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    let mailEnviado = false;
    let mailError = null;

    if (enviar_email && !nota_interna) {
      const mailRes = await enviarCorreoBrevo({
        toEmail: ticket.solicitante_correo,
        toName: ticket.solicitante_nombre,
        subject: `Re: [Ticket #TKT-${ticket.numero}] ${ticket.asunto}`,
        htmlContent: `<p>Hola <strong>${ticket.solicitante_nombre}</strong>,</p>
          <p>El equipo de Soporte TI ha respondido a tu ticket <strong>#TKT-${ticket.numero}</strong>:</p>
          <blockquote style="border-left:3px solid #2f4a6d;padding-left:12px;color:#1f2937">${texto.replace(/\n/g, '<br>')}</blockquote>
          <p><strong>Estado actual:</strong> ${nuevo_estado || ticket.estado}</p>`
      });
      mailEnviado = mailRes.sent;
      if (!mailRes.sent) mailError = mailRes.error;
    }

    const mensajes = Array.isArray(ticket.mensajes) ? [...ticket.mensajes] : [];
    mensajes.push({
      autor: req.user.nombre || req.user.user,
      rol: nota_interna ? 'nota_interna' : 'agente',
      texto,
      correo_enviado: mailEnviado,
      fecha: new Date().toISOString()
    });

    const updates = {
      mensajes,
      estado: nuevo_estado || ticket.estado
    };
    if (!ticket.agente_user) {
      updates.agente_user = req.user.user;
      updates.agente_nombre = req.user.nombre || req.user.user;
    }
    if (updates.estado === 'Resuelto' || updates.estado === 'Cerrado') {
      updates.resuelto_en = ticket.resuelto_en || new Date().toISOString();
    }

    const updated = await db.updateTicket(id, updates);
    res.json({ ticket: updated, mailEnviado, mailError });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/tickets/:id', requireAuth, requireAdmin, async (req, res) => {
  try {
    await getDbAdapter().deleteTicket(req.params.id);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// RESPALDO DE ARCHIVOS JSON EN SHAREPOINT / DRIVE
// ==========================================================
app.post('/api/tickets/:id/sync-cloud', requireAuth, async (req, res) => {
  try {
    const cfg = await getConfig();
    const integ = cfg.integraciones || {};
    if (!integ.tipo || integ.tipo === 'ninguna') {
      return res.status(400).json({ error: 'No hay proveedor de respaldo configurado en Configuración' });
    }

    const db = getDbAdapter();
    const all = await db.listTickets();
    const ticket = all.find(t => String(t.id) === String(req.params.id));
    if (!ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const fileName = `TKT-${ticket.numero}_${new Date().toISOString().slice(0, 10)}.json`;
    let destino = '';

    if (integ.tipo === 'drive_webhook') {
      if (!integ.driveWebhookUrl) return res.status(400).json({ error: 'Falta URL Webhook de Google Drive' });
      const r = await fetch(integ.driveWebhookUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'backupJson', fileName, ticket })
      });
      if (!r.ok) throw new Error(`Error Google Drive Webhook (${r.status})`);
      destino = 'Google Drive';
    } else if (integ.tipo === 'sharepoint') {
      const { spTenantId, spClientId, spClientSecret, spSiteId, spFolder } = integ;
      if (!spTenantId || !spClientId || !spClientSecret || !spSiteId) {
        return res.status(400).json({ error: 'Faltan credenciales de SharePoint en Configuración' });
      }
      const tokenResp = await fetch(`https://login.microsoftonline.com/${spTenantId}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          client_id: spClientId,
          client_secret: spClientSecret,
          scope: 'https://graph.microsoft.com/.default',
          grant_type: 'client_credentials'
        })
      });
      const tokenData = await tokenResp.json();
      if (!tokenData.access_token) throw new Error('No se pudo obtener token de Entra ID');

      const folder = encodeURIComponent(spFolder || 'Helpdesk_Tickets');
      const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${spSiteId}/drive/root:/${folder}/${fileName}:/content`;
      const upResp = await fetch(uploadUrl, {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${tokenData.access_token}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(ticket, null, 2)
      });
      if (!upResp.ok) throw new Error(`Error subiendo a SharePoint (${upResp.status})`);
      destino = 'SharePoint';
    }

    const syncInfo = { destino, archivo: fileName, fecha: new Date().toISOString() };
    await db.updateTicket(ticket.id, { cloud_sync: syncInfo });

    res.json({ ok: true, syncInfo });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.listen(PORT, () => {
  console.log(`Mesa de Servicio TI corriendo en el puerto ${PORT} (Motor BD: ${activeDbSettings.provider})`);
});
