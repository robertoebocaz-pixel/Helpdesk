const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const cron = require('node-cron');
const { createClient } = require('@supabase/supabase-js');
const { ImapFlow } = require('imapflow');
const nodemailer = require('nodemailer');
const { simpleParser } = require('mailparser');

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
      { id: 'soporte-ti', nombre: 'Soporte TI', correo: runtimeConfig.mailFrom || '', mailOut: '', mailIn: '', mailMode: 'webhook', agentes: [] },
      { id: 'desarrollo', nombre: 'Desarrollo', correo: '', mailOut: '', mailIn: '', mailMode: 'webhook', agentes: [] }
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
          imagen: payload.imagen || null,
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
  if (idx === -1) throw new Error('Ticket no encontrado');
  memTickets[idx] = { ...memTickets[idx], ...updates };
  return memTickets[idx];
}

async function dbDeleteTicket(id) {
  if (runtimeConfig.provider === 'supabase') {
    const sb = getSupabaseClient();
    if (sb) {
      await sb.from('tickets').delete().eq('id', id);
    }
  }
  if (runtimeConfig.provider === 'drive') {
    await driveRequest('deleteTicket', { id });
  }
  memTickets = memTickets.filter(t => String(t.id) !== String(id));
}

function sanitizeEstadoForClient(estado) {
  return {
    ...estado,
    usuarios: (estado.usuarios || []).map(u => {
      const copy = { ...u };
      delete copy.passHash;
      return copy;
    }),
    integraciones: {
      ...(estado.integraciones || {}),
      spClientSecret: ''
    },
    dbProvider: runtimeConfig.provider
  };
}

// ==========================================================
// SINCRONIZACIÓN OPCIONAL CON RENDER API
// ==========================================================
async function syncRenderEnvVars(varsMap) {
  if (!runtimeConfig.renderServiceId || !runtimeConfig.renderApiKey) {
    return { persisted: false };
  }
  try {
    const envVars = Object.entries(varsMap)
      .filter(([, v]) => v !== undefined && v !== null)
      .map(([key, value]) => ({ key, value: String(value) }));

    const r = await fetch(`https://api.render.com/v1/services/${runtimeConfig.renderServiceId}/env-vars`, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${runtimeConfig.renderApiKey}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(envVars)
    });
    if (!r.ok) {
      const t = await r.text();
      return { persisted: false, warning: `HTTP ${r.status}: ${t.slice(0, 120)}` };
    }
    return { persisted: true };
  } catch (e) {
    return { persisted: false, warning: e.message };
  }
}

// ==========================================================
// ENVÍO DE CORREO SALIENTE (BREVO / SMTP / M365 GRAPH)
// ==========================================================
async function sendMail({ to, subject, html, text, fromEmail, fromName }, cfg = runtimeConfig) {
  const from = fromEmail || cfg.mailFrom || cfg.smtpUser || cfg.m365MailUser;
  const senderName = fromName || cfg.mailFromName || 'Mesa de Servicio TI';
  if (!to || !from) throw new Error('Falta correo remitente o destinatario');

  if (cfg.mailOutProvider === 'brevo') {
    if (!cfg.brevoApiKey) throw new Error('Falta Brevo API Key');
    const r = await fetch('https://api.brevo.com/v3/smtp/email', {
      method: 'POST',
      headers: {
        'api-key': cfg.brevoApiKey,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        sender: { name: senderName, email: from },
        to: [{ email: to }],
        subject,
        htmlContent: html || `<pre>${text || ''}</pre>`,
        textContent: text || ''
      })
    });
    if (!r.ok) {
      const errTxt = await r.text();
      throw new Error(`Brevo error ${r.status}: ${errTxt}`);
    }
    return true;
  }

  if (cfg.mailOutProvider === 'smtp') {
    if (!cfg.smtpHost || !cfg.smtpUser || !cfg.smtpPass) {
      throw new Error('Configuración SMTP incompleta');
    }
    const transporter = nodemailer.createTransport({
      host: cfg.smtpHost,
      port: Number(cfg.smtpPort || 587),
      secure: Number(cfg.smtpPort) === 465,
      auth: { user: cfg.smtpUser, pass: cfg.smtpPass }
    });
    await transporter.sendMail({
      from: `"${senderName}" <${from}>`,
      to,
      subject,
      text: text || '',
      html: html || undefined
    });
    return true;
  }

  if (cfg.mailOutProvider === 'graph') {
    if (!cfg.m365TenantId || !cfg.m365ClientId || !cfg.m365ClientSecret || !cfg.m365MailUser) {
      throw new Error('Credenciales Microsoft 365 Graph incompletas');
    }
    const token = await getGraphToken(cfg.m365TenantId, cfg.m365ClientId, cfg.m365ClientSecret);
    const r = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(cfg.m365MailUser)}/sendMail`, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        message: {
          subject,
          body: { contentType: 'HTML', content: html || `<p>${text || ''}</p>` },
          toRecipients: [{ emailAddress: { address: to } }]
        }
      })
    });
    if (!r.ok) {
      const errTxt = await r.text();
      throw new Error(`Graph sendMail error ${r.status}: ${errTxt}`);
    }
    return true;
  }

  throw new Error('Proveedor de correo no soportado');
}

// ==========================================================
// PROCESAR CORREO ENTRANTE -> TICKET O RESPUESTA
// ==========================================================
function extractFirstImageDataUrl(attachments) {
  if (!Array.isArray(attachments) || !attachments.length) return null;
  const MAX_BYTES = 3 * 1024 * 1024;
  for (const att of attachments) {
    if (!att) continue;
    // Direct data URL string
    if (typeof att === 'string' && att.startsWith('data:image/')) return att;
    const ctype = String(att.contentType || att.ContentType || att.type || att.mimeType || '').toLowerCase();
    if (!ctype.startsWith('image/')) continue;
    // Buffer (mailparser)
    if (att.content && Buffer.isBuffer(att.content)) {
      if (att.content.length > 0 && att.content.length <= MAX_BYTES) {
        return `data:${ctype};base64,${att.content.toString('base64')}`;
      }
    }
    // Base64 string (Brevo / Cloudflare / Power Automate / Graph)
    const b64 = att.Content || att.contentBytes || (typeof att.content === 'string' ? att.content : null);
    if (b64 && typeof b64 === 'string') {
      if (b64.startsWith('data:image/')) return b64;
      const approxBytes = Math.floor(b64.length * 0.75);
      if (approxBytes > 0 && approxBytes <= MAX_BYTES) {
        return `data:${ctype};base64,${b64}`;
      }
    }
  }
  return null;
}

async function procesarCorreoEntrante({ fromEmail, fromName, toEmail, subject, body, imagen, attachments }) {
  const estado = await dbGetEstado();
  const cleanSubject = String(subject || 'Solicitud por correo').trim();
  const cleanBody = String(body || '').trim();
  const senderEmail = String(fromEmail || '').toLowerCase().trim();
  const destEmail = String(toEmail || '').toLowerCase().trim();
  const imgData = (typeof imagen === 'string' && imagen.startsWith('data:image/'))
    ? imagen
    : extractFirstImageDataUrl(attachments);

  // Detectar si es respuesta a un ticket existente (#TKT-123)
  const match = cleanSubject.match(/#(?:TKT-)?(\d+)/i);
  if (match) {
    const num = Number(match[1]);
    const tickets = await dbListTickets();
    const existente = tickets.find(t => Number(t.numero) === num);
    if (existente) {
      const msgs = Array.isArray(existente.mensajes) ? [...existente.mensajes] : [];
      msgs.push({
        autor: fromName || senderEmail || 'Solicitante',
        rol: 'solicitante',
        texto: cleanBody || '(Sin contenido)',
        imagen: imgData || null,
        fecha: new Date().toISOString()
      });
      await dbUpdateTicket(existente.id, {
        mensajes: msgs,
        estado: existente.estado === 'Cerrado' ? 'Abierto' : existente.estado
      });
      return { action: 'appended', numero: num };
    }
  }

  // Asignar área según correo de destino
  const areaObj = (estado.areas || []).find(a =>
    (a.mailIn && destEmail.includes(a.mailIn.toLowerCase())) ||
    (a.correo && destEmail.includes(a.correo.toLowerCase()))
  );
  const areaNombre = areaObj ? areaObj.nombre : ((estado.areas && estado.areas[0]?.nombre) || 'Soporte TI');

  const nuevo = await dbCreateTicket({
    asunto: cleanSubject,
    descripcion: cleanBody || cleanSubject,
    imagen: imgData || null,
    area: areaNombre,
    categoria: (estado.categorias && estado.categorias[0]) || 'Soporte General',
    prioridad: 'Media',
    solicitante_nombre: fromName || senderEmail.split('@')[0] || 'Usuario',
    solicitante_correo: senderEmail,
    origen: 'Correo'
  });

  return { action: 'created', numero: nuevo.numero };
}

// ==========================================================
// REVISIÓN AUTOMÁTICA DE BANDEJA (IMAP)
// ==========================================================
async function checkImapInbox(cfg = runtimeConfig) {
  if (!cfg.imapHost || !cfg.imapUser || !cfg.imapPass) {
    return { imported: 0, message: 'Configuración IMAP incompleta' };
  }
  const client = new ImapFlow({
    host: cfg.imapHost,
    port: Number(cfg.imapPort || 993),
    secure: true,
    auth: { user: cfg.imapUser, pass: cfg.imapPass },
    logger: false
  });

  let imported = 0;
  await client.connect();
  const lock = await client.getMailboxLock('INBOX');
  try {
    for await (const msg of client.fetch({ seen: false }, { envelope: true, source: true })) {
      const parsed = await simpleParser(msg.source);
      const fromAddr = parsed.from?.value?.[0] || msg.envelope?.from?.[0];
      const toAddr = parsed.to?.value?.[0] || msg.envelope?.to?.[0];
      const subject = parsed.subject || msg.envelope?.subject || 'Solicitud por correo';
      const bodyText = (parsed.text || subject).trim().slice(0, 4000);
      const imagen = extractFirstImageDataUrl(parsed.attachments || []);

      await procesarCorreoEntrante({
        fromEmail: fromAddr?.address || '',
        fromName: fromAddr?.name || fromAddr?.address || 'Usuario',
        toEmail: toAddr?.address || cfg.imapUser,
        subject,
        body: bodyText,
        imagen
      });

      await client.messageFlagsAdd(msg.uid, ['\\Seen'], { uid: true });
      imported++;
    }
  } finally {
    lock.release();
    await client.logout();
  }
  return { imported, message: `Revisión IMAP completada. Correos procesados: ${imported}` };
}

// ==========================================================
// ENDPOINTS PÚBLICOS
// ==========================================================
app.get('/api/health', (req, res) => {
  res.json({ ok: true, provider: runtimeConfig.provider, time: new Date().toISOString() });
});

app.get('/api/branding', async (req, res) => {
  const estado = await dbGetEstado();
  res.json({
    nombre: estado.empresa?.nombre || 'Mesa de Servicio TI',
    logo: estado.logo || null,
    loginBg: estado.loginBg || null,
    areas: estado.areas || [],
    dbProvider: runtimeConfig.provider
  });
});

app.post('/api/login', async (req, res) => {
  const { user, pass } = req.body || {};
  if (!user || !pass) return res.status(400).json({ error: 'Usuario y contraseña requeridos' });

  const estado = await dbGetEstado();
  const initialPass = process.env.INITIAL_ADMIN_PASS || process.env.ADMIN_INITIAL_PASS || 'admin1234';
  let u = (estado.usuarios || []).find(
    x => x.user.toLowerCase() === String(user).toLowerCase() || (x.correo && x.correo.toLowerCase() === String(user).toLowerCase())
  );

  // Auto-reparación: si el usuario es admin y coincide con INITIAL_ADMIN_PASS, actualiza el hash en BD
  if (u && u.user.toLowerCase() === 'admin' && String(pass) === String(initialPass) && u.passHash !== hashPassword(pass)) {
    u.passHash = hashPassword(pass);
    await dbSaveEstado(estado);
  }

  if (!u || u.passHash !== hashPassword(pass)) {
    return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
  }

  const token = signToken({
    user: u.user,
    nombre: u.nombre,
    correo: u.correo || '',
    rol: u.rol,
    area: u.area || '',
    exp: Date.now() + 24 * 60 * 60 * 1000
  });

  res.json({
    token,
    user: { user: u.user, nombre: u.nombre, correo: u.correo || '', rol: u.rol, area: u.area || '' }
  });
});

app.post('/api/portal/tickets', async (req, res) => {
  try {
    const { nombre, correo, area, asunto, descripcion, imagen } = req.body || {};
    if (!nombre || !correo || !asunto || !descripcion) {
      return res.status(400).json({ error: 'Completa todos los campos obligatorios' });
    }

    const estado = await dbGetEstado();
    const areaNombre = area || (estado.areas && estado.areas[0]?.nombre) || 'Soporte TI';
    const areaObj = (estado.areas || []).find(a => a.nombre.toLowerCase() === areaNombre.toLowerCase());

    const ticket = await dbCreateTicket({
      solicitante_nombre: nombre,
      solicitante_correo: correo,
      area: areaNombre,
      asunto,
      descripcion,
      imagen: (typeof imagen === 'string' && imagen.startsWith('data:image/')) ? imagen : null,
      categoria: (estado.categorias && estado.categorias[0]) || 'Soporte General',
      prioridad: 'Media',
      origen: 'Portal Web'
    });

    // Enviar correo de confirmación al solicitante y aviso al área
    let mailError = null;
    try {
      const fromEmail = areaObj?.mailOut || areaObj?.correo || runtimeConfig.mailFrom || undefined;
      await sendMail({
        to: correo,
        subject: `[#${ticket.numero}] Solicitud recibida: ${asunto}`,
        text: `Hola ${nombre},\n\nHemos recibido tu solicitud en ${areaNombre}.\nN° de Ticket: ${ticket.numero}\nAsunto: ${asunto}\n\nPuedes hacer seguimiento en el portal con tu número de ticket y correo.`,
        html: `<p>Hola <strong>${nombre}</strong>,</p><p>Hemos recibido tu solicitud en <strong>${areaNombre}</strong>.</p><p><strong>N° de Ticket:</strong> ${ticket.numero}<br><strong>Asunto:</strong> ${asunto}</p><p>Puedes revisar el estado y chatear con un agente desde el portal web.</p>`,
        fromEmail
      });

      const correoArea = areaObj?.mailIn || areaObj?.correo || runtimeConfig.mailFrom;
      if (correoArea && correoArea.toLowerCase() !== correo.toLowerCase()) {
        await sendMail({
          to: correoArea,
          subject: `[#${ticket.numero}] Nuevo ticket web: ${asunto}`,
          text: `Nuevo ticket creado desde el portal web.\nSolicitante: ${nombre} (${correo})\nÁrea: ${areaNombre}\nAsunto: ${asunto}\n\nDetalle:\n${descripcion}`,
          fromEmail
        });
      }
    } catch (err) {
      mailError = err.message;
      console.error('Error enviando correo de nuevo ticket:', err.message);
    }

    res.json({ ok: true, id: ticket.id, numero: ticket.numero, mailError });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/portal/seguimiento', async (req, res) => {
  try {
    const numRaw = String(req.body?.numero || '').replace(/\D/g, '');
    const correo = String(req.body?.correo || '').toLowerCase().trim();
    if (!numRaw || !correo) return res.status(400).json({ error: 'Número de ticket y correo requeridos' });

    const tickets = await dbListTickets();
    const t = tickets.find(x => Number(x.numero) === Number(numRaw) && String(x.solicitante_correo || '').toLowerCase() === correo);
    if (!t) return res.status(404).json({ error: 'No se encontró un ticket con ese número y correo.' });

    const msgsPublicos = (t.mensajes || []).filter(m => m.rol !== 'nota_interna');
    res.json({ ...t, mensajes: msgsPublicos });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/portal/seguimiento/mensaje', async (req, res) => {
  try {
    const numRaw = String(req.body?.numero || '').replace(/\D/g, '');
    const correo = String(req.body?.correo || '').toLowerCase().trim();
    const texto = String(req.body?.texto || '').trim();
    if (!numRaw || !correo || !texto) return res.status(400).json({ error: 'Datos incompletos' });

    const tickets = await dbListTickets();
    const t = tickets.find(x => Number(x.numero) === Number(numRaw) && String(x.solicitante_correo || '').toLowerCase() === correo);
    if (!t) return res.status(404).json({ error: 'Ticket no encontrado' });

    const msgs = Array.isArray(t.mensajes) ? [...t.mensajes] : [];
    msgs.push({
      autor: t.solicitante_nombre || correo,
      rol: 'solicitante',
      texto,
      fecha: new Date().toISOString()
    });

    const updated = await dbUpdateTicket(t.id, {
      mensajes: msgs,
      estado: t.estado === 'Cerrado' ? 'Abierto' : t.estado
    });
    res.json({ ...updated, mensajes: (updated.mensajes || []).filter(m => m.rol !== 'nota_interna') });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// WEBHOOK ENTRANTE DE CORREO (Brevo / Cloudflare / Power Automate)
app.post('/api/webhooks/email', async (req, res) => {
  try {
    if (runtimeConfig.inboundWebhookKey) {
      const provided = req.query.key || req.headers['x-webhook-key'] || '';
      if (provided !== runtimeConfig.inboundWebhookKey) {
        return res.status(403).json({ error: 'Clave secreta inválida' });
      }
    }
    const p = req.body || {};
    const items = Array.isArray(p.items) ? p.items : [p];
    const results = [];

    for (const item of items) {
      const fromEmail = item.From?.Address || item.from?.email || item.sender || item.from || '';
      const fromName = item.From?.Name || item.from?.name || fromEmail;
      const toEmail = item.To?.[0]?.Address || item.to?.[0]?.email || item.recipient || item.to || '';
      const subject = item.Subject || item.subject || 'Solicitud por correo';
      const body = item.RawTextBody || item.text || item.ExtractedMarkdownMessage || item.body || '';
      const attachments = item.Attachments || item.attachments || [];
      results.push(await procesarCorreoEntrante({ fromEmail, fromName, toEmail, subject, body, attachments }));
    }

    res.json({ ok: true, results });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// ENDPOINTS AUTENTICADOS
// ==========================================================
app.get('/api/estado', requireAuth, async (req, res) => {
  const estado = await dbGetEstado();
  res.json(sanitizeEstadoForClient(estado));
});

app.put('/api/estado', requireAuth, requireAdmin, async (req, res) => {
  try {
    const actual = await dbGetEstado();
    const nuevo = {
      ...actual,
      ...req.body
    };
    if (req.body.integraciones) {
      nuevo.integraciones = {
        ...(actual.integraciones || {}),
        ...req.body.integraciones,
        spClientSecret: req.body.integraciones.spClientSecret || actual.integraciones?.spClientSecret || ''
      };
    }
    await dbSaveEstado(nuevo);
    res.json({ ok: true, estado: sanitizeEstadoForClient(nuevo) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// TICKETS FILTRADOS POR ÁREA DEL AGENTE (Admin ve todos)
app.get('/api/tickets', requireAuth, async (req, res) => {
  const list = await dbListTickets();

  if (req.user.rol === 'admin') {
    return res.json(list);
  }

  const rawArea = req.user.area || '';
  const areasAgente = (Array.isArray(rawArea) ? rawArea : String(rawArea).split(','))
    .map(a => a.trim().toLowerCase())
    .filter(Boolean);

  const filtrados = list.filter(t => {
    const ticketArea = String(t.area || '').trim().toLowerCase();
    const esDeSuArea = areasAgente.length > 0 && areasAgente.includes(ticketArea);
    const esAsignadoAEl = t.agente_user && t.agente_user === req.user.user;
    return esDeSuArea || esAsignadoAEl;
  });

  res.json(filtrados);
});

app.post('/api/tickets', requireAuth, async (req, res) => {
  try {
    const estado = await dbGetEstado();
    const ag = req.body.agente_user
      ? (estado.usuarios || []).find(u => u.user === req.body.agente_user)
      : null;

    const ticket = await dbCreateTicket({
      ...req.body,
      agente_user: ag ? ag.user : null,
      agente_nombre: ag ? ag.nombre : null,
      origen: 'Manual'
    });
    res.json(ticket);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.patch('/api/tickets/:id', requireAuth, async (req, res) => {
  try {
    const estado = await dbGetEstado();
    const updates = { ...req.body };
    if (updates.agente_user !== undefined) {
      const ag = (estado.usuarios || []).find(u => u.user === updates.agente_user);
      updates.agente_user = ag ? ag.user : null;
      updates.agente_nombre = ag ? ag.nombre : null;
    }
    if (updates.estado === 'Resuelto' || updates.estado === 'Cerrado') {
      updates.resuelto_en = new Date().toISOString();
    }
    const updated = await dbUpdateTicket(req.params.id, updates);
    res.json(updated);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets/:id/responder', requireAuth, async (req, res) => {
  try {
    const { texto, nuevo_estado, enviar_email, nota_interna } = req.body || {};
    if (!texto) return res.status(400).json({ error: 'Texto requerido' });

    const tickets = await dbListTickets();
    const t = tickets.find(x => String(x.id) === String(req.params.id));
    if (!t) return res.status(404).json({ error: 'Ticket no encontrado' });

    let mailEnviado = false;
    let mailError = null;

    if (enviar_email && !nota_interna && t.solicitante_correo) {
      try {
        const estado = await dbGetEstado();
        const areaObj = (estado.areas || []).find(a => a.nombre === t.area);
        const agenteObj = (estado.usuarios || []).find(u => u.user === req.user.user);
        const firmaTexto = (agenteObj && agenteObj.firma) ? `\n\n--\n${agenteObj.firma}` : '';
        const logoEmpresaHtml = estado.logo
          ? `<div style="margin-top:8px"><img src="${estado.logo}" alt="${(estado.empresa && estado.empresa.nombre) || 'Logo'}" style="max-height:48px;max-width:180px;object-fit:contain;display:block"></div>`
          : '';
        const hasFirma = (agenteObj && agenteObj.firma) || estado.logo;
        const firmaHtml = hasFirma
          ? `<br><div style="margin-top:12px;padding-top:10px;border-top:1px solid #e2e8f0;color:#475569;font-size:13px">${(agenteObj && agenteObj.firma) ? agenteObj.firma.replace(/\n/g, '<br>') : ''}${logoEmpresaHtml}</div>`
          : '';
        await sendMail({
          to: t.solicitante_correo,
          subject: `[#${t.numero}] Re: ${t.asunto}`,
          text: `${texto}${firmaTexto}`,
          html: `<p>${texto.replace(/\n/g, '<br>')}</p>${firmaHtml}<hr><small>${(estado.empresa && estado.empresa.nombre) || 'Mesa de Servicio TI'} — Ticket #${t.numero}</small>`,
          fromEmail: areaObj?.mailOut || areaObj?.correo || runtimeConfig.mailFrom || undefined
        });
        mailEnviado = true;
      } catch (err) {
        mailError = err.message;
      }
    }

    const msgs = Array.isArray(t.mensajes) ? [...t.mensajes] : [];
    msgs.push({
      autor: req.user.nombre || req.user.user,
      rol: nota_interna ? 'nota_interna' : 'agente',
      texto,
      correo_enviado: mailEnviado,
      fecha: new Date().toISOString()
    });

    const updates = {
      mensajes: msgs,
      estado: nuevo_estado || t.estado
    };
    if (updates.estado === 'Resuelto' || updates.estado === 'Cerrado') {
      updates.resuelto_en = new Date().toISOString();
    }

    const updated = await dbUpdateTicket(t.id, updates);
    res.json({ ok: true, ticket: updated, mailEnviado, mailError });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/tickets/:id', requireAuth, requireAdmin, async (req, res) => {
  try {
    await dbDeleteTicket(req.params.id);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets/:id/sync-cloud', requireAuth, async (req, res) => {
  try {
    const estado = await dbGetEstado();
    const integ = estado.integraciones || {};
    const tickets = await dbListTickets();
    const t = tickets.find(x => String(x.id) === String(req.params.id));
    if (!t) return res.status(404).json({ error: 'Ticket no encontrado' });

    const fileName = `${t.numero}.json`;
    if (integ.tipo === 'drive_webhook' && integ.driveWebhookUrl) {
      await fetch(integ.driveWebhookUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ action: 'backupJson', fileName, ticket: t })
      });
      const syncInfo = { destino: 'Google Drive', archivo: fileName, fecha: new Date().toISOString() };
      await dbUpdateTicket(t.id, { cloud_sync: syncInfo });
      return res.json({ ok: true, syncInfo });
    }

    return res.status(400).json({ error: 'Configura primero un destino en Configuración -> Respaldo Secundario' });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// USUARIOS / AGENTES
// ==========================================================
app.post('/api/usuarios', requireAuth, requireAdmin, async (req, res) => {
  const { user, nombre, correo, pass, rol, area } = req.body || {};
  if (!user || !nombre || !pass || pass.length < 8) {
    return res.status(400).json({ error: 'Datos inválidos (contraseña mín. 8 caracteres)' });
  }
  const estado = await dbGetEstado();
  if ((estado.usuarios || []).some(u => u.user.toLowerCase() === String(user).toLowerCase())) {
    return res.status(400).json({ error: 'Ese usuario ya existe' });
  }
  estado.usuarios.push({
    user: String(user).trim(),
    nombre: String(nombre).trim(),
    correo: String(correo || '').trim(),
    rol: rol === 'admin' ? 'admin' : 'agente',
    area: Array.isArray(area) ? area.join(', ') : String(area || '').trim(),
    firma: String(req.body.firma || '').trim(),
    passHash: hashPassword(pass)
  });
  await dbSaveEstado(estado);
  res.json({ ok: true, usuarios: sanitizeEstadoForClient(estado).usuarios });
});

app.put('/api/usuarios/:user', requireAuth, requireAdmin, async (req, res) => {
  try {
    const targetUser = req.params.user;
    const { nombre, correo, rol, area, pass, firma } = req.body || {};
    const estado = await dbGetEstado();
    const u = (estado.usuarios || []).find(x => x.user === targetUser);
    if (!u) return res.status(404).json({ error: 'Agente no encontrado' });

    if (nombre !== undefined && String(nombre).trim()) u.nombre = String(nombre).trim();
    if (correo !== undefined) u.correo = String(correo).trim();
    if (rol === 'admin' || rol === 'agente') u.rol = rol;
    if (area !== undefined) {
      u.area = Array.isArray(area) ? area.join(', ') : String(area || '').trim();
    }
    if (firma !== undefined) u.firma = String(firma).trim();
    if (pass && String(pass).length > 0) {
      if (String(pass).length < 8) {
        return res.status(400).json({ error: 'La nueva contraseña debe tener al menos 8 caracteres' });
      }
      u.passHash = hashPassword(pass);
    }

    await dbSaveEstado(estado);
    res.json({ ok: true, usuarios: sanitizeEstadoForClient(estado).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/usuarios/:user', requireAuth, requireAdmin, async (req, res) => {
  const estado = await dbGetEstado();
  estado.usuarios = (estado.usuarios || []).filter(u => u.user !== req.params.user);
  await dbSaveEstado(estado);
  res.json({ ok: true, usuarios: sanitizeEstadoForClient(estado).usuarios });
});

app.get('/api/usuarios/mi-firma', requireAuth, async (req, res) => {
  const estado = await dbGetEstado();
  const u = (estado.usuarios || []).find(x => x.user === req.user.user);
  res.json({ firma: (u && u.firma) || '' });
});

app.put('/api/usuarios/mi-firma', requireAuth, async (req, res) => {
  const firma = String(req.body?.firma || '').trim();
  const estado = await dbGetEstado();
  const u = (estado.usuarios || []).find(x => x.user === req.user.user);
  if (!u) return res.status(404).json({ error: 'Usuario no encontrado' });
  u.firma = firma;
  await dbSaveEstado(estado);
  res.json({ ok: true, firma: u.firma });
});

app.post('/api/usuarios/cambiar-clave', requireAuth, async (req, res) => {
  const { actual, nueva } = req.body || {};
  if (!nueva || nueva.length < 8) return res.status(400).json({ error: 'La nueva contraseña debe tener al menos 8 caracteres' });
  const estado = await dbGetEstado();
  const u = (estado.usuarios || []).find(x => x.user === req.user.user);
  if (!u || u.passHash !== hashPassword(actual)) {
    return res.status(400).json({ error: 'Contraseña actual incorrecta' });
  }
  u.passHash = hashPassword(nueva);
  await dbSaveEstado(estado);
  res.json({ ok: true });
});

// ==========================================================
// AJUSTES DE BASE DE DATOS DESDE HTML
// ==========================================================
app.get('/api/db-settings', requireAuth, requireAdmin, (req, res) => {
  res.json({
    provider: runtimeConfig.provider,
    supabaseUrl: runtimeConfig.supabaseUrl,
    hasSupabaseKey: Boolean(runtimeConfig.supabaseKey),
    spTenantId: runtimeConfig.spTenantId,
    spClientId: runtimeConfig.spClientId,
    hasSpClientSecret: Boolean(runtimeConfig.spClientSecret),
    spSiteId: runtimeConfig.spSiteId,
    spConfigList: runtimeConfig.spConfigList,
    spTicketsList: runtimeConfig.spTicketsList,
    driveDbWebhookUrl: runtimeConfig.driveDbWebhookUrl,
    hasDriveDbSecret: Boolean(runtimeConfig.driveDbSecret),
    renderServiceId: runtimeConfig.renderServiceId,
    hasRenderApiKey: Boolean(runtimeConfig.renderApiKey)
  });
});

app.post('/api/db-settings/test', requireAuth, requireAdmin, async (req, res) => {
  try {
    const p = req.body || {};
    const provider = p.provider || 'supabase';
    if (provider === 'supabase') {
      const url = p.supabaseUrl || runtimeConfig.supabaseUrl;
      const key = p.supabaseKey || runtimeConfig.supabaseKey;
      const sb = createClient(url, key);
      const { error } = await sb.from('tickets').select('id').limit(1);
      if (error) throw new Error(error.message);
      return res.json({ ok: true, message: 'Conexión exitosa con Supabase.' });
    }
    if (provider === 'drive') {
      const r = await driveRequest('ping', {}, {
        driveDbWebhookUrl: p.driveDbWebhookUrl || runtimeConfig.driveDbWebhookUrl,
        driveDbSecret: p.driveDbSecret || runtimeConfig.driveDbSecret
      });
      return res.json({ ok: true, message: r.message || 'Conexión exitosa con Google Drive.' });
    }
    if (provider === 'sharepoint') {
      await getGraphToken(
        p.spTenantId || runtimeConfig.spTenantId,
        p.spClientId || runtimeConfig.spClientId,
        p.spClientSecret || runtimeConfig.spClientSecret
      );
      return res.json({ ok: true, message: 'Token de Microsoft Graph obtenido correctamente.' });
    }
    throw new Error('Proveedor no soportado');
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});

app.post('/api/db-settings/activate', requireAuth, requireAdmin, async (req, res) => {
  try {
    const p = req.body || {};
    runtimeConfig.provider = p.provider || runtimeConfig.provider;
    if (p.supabaseUrl) runtimeConfig.supabaseUrl = p.supabaseUrl;
    if (p.supabaseKey) runtimeConfig.supabaseKey = p.supabaseKey;
    if (p.spTenantId) runtimeConfig.spTenantId = p.spTenantId;
    if (p.spClientId) runtimeConfig.spClientId = p.spClientId;
    if (p.spClientSecret) runtimeConfig.spClientSecret = p.spClientSecret;
    if (p.spSiteId) runtimeConfig.spSiteId = p.spSiteId;
    if (p.spConfigList) runtimeConfig.spConfigList = p.spConfigList;
    if (p.spTicketsList) runtimeConfig.spTicketsList = p.spTicketsList;
    if (p.driveDbWebhookUrl) runtimeConfig.driveDbWebhookUrl = p.driveDbWebhookUrl;
    if (p.driveDbSecret) runtimeConfig.driveDbSecret = p.driveDbSecret;
    if (p.renderServiceId) runtimeConfig.renderServiceId = p.renderServiceId;
    if (p.renderApiKey) runtimeConfig.renderApiKey = p.renderApiKey;

    const localSaved = saveLocalConfig({ ...runtimeConfig });
    const renderSync = await syncRenderEnvVars({
      DB_PROVIDER: runtimeConfig.provider,
      SUPABASE_URL: runtimeConfig.supabaseUrl,
      SUPABASE_SERVICE_ROLE_KEY: runtimeConfig.supabaseKey,
      DRIVE_DB_WEBHOOK_URL: runtimeConfig.driveDbWebhookUrl
    });

    const estado = await dbGetEstado();
    res.json({
      ok: true,
      provider: runtimeConfig.provider,
      localSaved,
      renderSync,
      estado: sanitizeEstadoForClient(estado)
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// AJUSTES DE CORREO DESDE HTML
// ==========================================================
app.get('/api/mail-settings', requireAuth, requireAdmin, (req, res) => {
  res.json({
    mailOutProvider: runtimeConfig.mailOutProvider,
    mailFrom: runtimeConfig.mailFrom,
    mailFromName: runtimeConfig.mailFromName,
    hasBrevoApiKey: Boolean(runtimeConfig.brevoApiKey),
    smtpHost: runtimeConfig.smtpHost,
    smtpPort: runtimeConfig.smtpPort,
    smtpUser: runtimeConfig.smtpUser,
    hasSmtpPass: Boolean(runtimeConfig.smtpPass),
    m365TenantId: runtimeConfig.m365TenantId,
    m365ClientId: runtimeConfig.m365ClientId,
    hasM365ClientSecret: Boolean(runtimeConfig.m365ClientSecret),
    m365MailUser: runtimeConfig.m365MailUser,
    mailInMode: runtimeConfig.mailInMode,
    inboundWebhookKey: runtimeConfig.inboundWebhookKey,
    imapHost: runtimeConfig.imapHost,
    imapPort: runtimeConfig.imapPort,
    imapUser: runtimeConfig.imapUser,
    hasImapPass: Boolean(runtimeConfig.imapPass)
  });
});

app.post('/api/mail-settings/save', requireAuth, requireAdmin, async (req, res) => {
  const p = req.body || {};
  runtimeConfig.mailOutProvider = p.mailOutProvider || runtimeConfig.mailOutProvider;
  if (p.mailFrom !== undefined) runtimeConfig.mailFrom = p.mailFrom;
  if (p.mailFromName) runtimeConfig.mailFromName = p.mailFromName;
  if (p.brevoApiKey) runtimeConfig.brevoApiKey = p.brevoApiKey;
  if (p.smtpHost !== undefined) runtimeConfig.smtpHost = p.smtpHost;
  if (p.smtpPort) runtimeConfig.smtpPort = Number(p.smtpPort);
  if (p.smtpUser !== undefined) runtimeConfig.smtpUser = p.smtpUser;
  if (p.smtpPass) runtimeConfig.smtpPass = p.smtpPass;
  if (p.m365TenantId !== undefined) runtimeConfig.m365TenantId = p.m365TenantId;
  if (p.m365ClientId !== undefined) runtimeConfig.m365ClientId = p.m365ClientId;
  if (p.m365ClientSecret) runtimeConfig.m365ClientSecret = p.m365ClientSecret;
  if (p.m365MailUser !== undefined) runtimeConfig.m365MailUser = p.m365MailUser;
  if (p.mailInMode) runtimeConfig.mailInMode = p.mailInMode;
  if (p.inboundWebhookKey !== undefined) runtimeConfig.inboundWebhookKey = p.inboundWebhookKey;
  if (p.imapHost !== undefined) runtimeConfig.imapHost = p.imapHost;
  if (p.imapPort) runtimeConfig.imapPort = Number(p.imapPort);
  if (p.imapUser !== undefined) runtimeConfig.imapUser = p.imapUser;
  if (p.imapPass) runtimeConfig.imapPass = p.imapPass;

  const localSaved = saveLocalConfig({ ...runtimeConfig });
  res.json({ ok: true, localSaved });
});

app.post('/api/mail-settings/test-out', requireAuth, requireAdmin, async (req, res) => {
  try {
    const p = req.body || {};
    if (!p.testTo) return res.status(400).json({ error: 'Ingresa un correo de destino para la prueba' });
    await sendMail({
      to: p.testTo,
      subject: 'Prueba de correo — Mesa de Servicio TI',
      text: 'Si recibes este mensaje, tu correo saliente está funcionando correctamente.'
    }, { ...runtimeConfig, ...p, brevoApiKey: p.brevoApiKey || runtimeConfig.brevoApiKey, smtpPass: p.smtpPass || runtimeConfig.smtpPass });
    res.json({ ok: true, message: `Correo de prueba enviado a ${p.testTo}` });
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});

app.post('/api/mail-settings/check-inbox', requireAuth, requireAdmin, async (req, res) => {
  try {
    const result = await checkImapInbox(runtimeConfig);
    res.json({ ok: true, ...result });
  } catch (e) {
    res.status(400).json({ error: e.message });
  }
});


// ==========================================
// RUTAS DE ÁREAS Y CONFIGURACIÓN DE CORREO POR ÁREA
// ==========================================
app.get('/api/areas', requireAuth, async (req, res) => {
  try {
    const estado = await dbGetEstado();
    if (Array.isArray(estado.areas) && estado.areas.length) {
      return res.json(estado.areas);
    }
    res.json([]);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/areas', requireAuth, requireAdmin, async (req, res) => {
  try {
    const { nombre, mailOut, mailIn, mailMode, agentes } = req.body || {};
    if (!nombre || !String(nombre).trim()) {
      return res.status(400).json({ error: 'El nombre del área es obligatorio' });
    }
    const estado = await dbGetEstado();
    const areas = Array.isArray(estado.areas) ? [...estado.areas] : [];
    const id = String(nombre).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
    const nueva = {
      id,
      nombre: String(nombre).trim(),
      mailOut: mailOut || '',
      mailIn: mailIn || '',
      mailMode: mailMode || 'webhook',
      agentes: Array.isArray(agentes) ? agentes : []
    };
    const idx = areas.findIndex(a => a.id === id);
    if (idx >= 0) areas[idx] = nueva;
    else areas.push(nueva);
    await dbSaveEstado({ ...estado, areas });
    res.status(201).json(nueva);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});


// ==========================================================
// MÓDULO: SUPPORT WRAPPED (Semestral / Anual — Manual y Automático)
// ==========================================================
function calculateWrappedStats(tickets, periodLabel) {
  const totalTickets = tickets.length;
  const closedTickets = tickets.filter(t =>
    ['resuelto', 'cerrado', 'resolved', 'closed'].includes(String(t.estado || '').toLowerCase())
  );

  const byArea = {};
  const byAgent = {};
  const byRequester = {};
  const byCategory = {};
  const byDay = {};
  const byHour = {};

  tickets.forEach(t => {
    const area = t.area || 'Soporte TI';
    byArea[area] = (byArea[area] || 0) + 1;

    const cat = t.categoria || 'Soporte General';
    byCategory[cat] = (byCategory[cat] || 0) + 1;

    if (t.agente_nombre || t.agente_user) {
      const agKey = t.agente_nombre || t.agente_user;
      byAgent[agKey] = (byAgent[agKey] || 0) + 1;
    }

    const reqName = t.solicitante_nombre || t.solicitante_correo || 'Anónimo';
    byRequester[reqName] = (byRequester[reqName] || 0) + 1;

    const d = new Date(t.creado_en || Date.now());
    if (!isNaN(d.getTime())) {
      const dayName = d.toLocaleDateString('es-CL', { weekday: 'long' });
      byDay[dayName] = (byDay[dayName] || 0) + 1;
      const hour = d.getHours();
      byHour[hour] = (byHour[hour] || 0) + 1;
    }
  });

  const getTop = (obj) => {
    const entries = Object.entries(obj).sort((a, b) => b[1] - a[1]);
    return entries.length ? { name: entries[0][0], count: entries[0][1] } : { name: 'N/A', count: 0 };
  };

  const topArea = getTop(byArea);
  const topCategory = getTop(byCategory);
  const mvpAgent = getTop(byAgent);
  const vipUser = getTop(byRequester);
  const peakDay = getTop(byDay);
  const peakHour = getTop(byHour);

  let personality = 'Equipo Todo Terreno';
  if (peakDay.name !== 'N/A' && peakDay.name.toLowerCase().includes('lunes')) {
    personality = 'Apagafuegos de Lunes';
  } else if (peakHour.name !== 'N/A' && Number(peakHour.name) >= 14) {
    personality = 'Maestros de la Tarde';
  } else if (totalTickets > 0 && closedTickets.length / totalTickets >= 0.9) {
    personality = 'Velocistas del Soporte';
  }

  const resolutionRate = totalTickets ? Math.round((closedTickets.length / totalTickets) * 100) : 0;

  return {
    periodLabel,
    totalTickets,
    closedCount: closedTickets.length,
    resolutionRate,
    topArea,
    topCategory,
    mvpAgent,
    vipUser,
    peakDay: peakDay.name === 'N/A' ? 'N/A' : peakDay.name.charAt(0).toUpperCase() + peakDay.name.slice(1),
    peakHour: peakHour.name === 'N/A' ? 'N/A' : `${String(peakHour.name).padStart(2, '0')}:00 hrs`,
    personality
  };
}

function buildWrappedEmailHtml(stats, companyName, companyLogo, portalUrl) {
  return `
  <div style="font-family: 'Segoe UI', Arial, sans-serif; background:#0f172a; padding:28px 14px; color:#f8fafc;">
    <div style="max-width:560px; margin:0 auto; background:#1e293b; border-radius:18px; overflow:hidden; border:1px solid #334155;">
      <div style="padding:26px 22px; text-align:center; background:linear-gradient(135deg, #1b2a41 0%, #2f4a6d 100%);">
        ${companyLogo ? `<img src="${companyLogo}" alt="Logo" style="max-height:48px; max-width:180px; object-fit:contain; margin-bottom:10px;">` : ''}
        <div style="font-size:11px; letter-spacing:2px; text-transform:uppercase; opacity:0.85;">Support Wrapped</div>
        <h1 style="margin:6px 0 4px; font-size:24px; font-weight:700;">${stats.periodLabel}</h1>
        <p style="margin:0; font-size:13.5px; opacity:0.9;">Resumen de gestión de ${companyName}</p>
      </div>
      <div style="padding:22px;">
        <div style="display:flex; gap:12px; margin-bottom:14px;">
          <div style="flex:1; background:#0f172a; border-radius:12px; padding:14px; text-align:center;">
            <div style="font-size:30px; font-weight:700; color:#60a5fa;">${stats.totalTickets}</div>
            <div style="font-size:12px; color:#94a3b8;">Tickets recibidos</div>
          </div>
          <div style="flex:1; background:#0f172a; border-radius:12px; padding:14px; text-align:center;">
            <div style="font-size:30px; font-weight:700; color:#34d399;">${stats.resolutionRate}%</div>
            <div style="font-size:12px; color:#94a3b8;">Tasa de resolución</div>
          </div>
        </div>
        <div style="background:#0f172a; border-radius:12px; padding:14px; margin-bottom:12px;">
          <div style="font-size:11px; color:#94a3b8; text-transform:uppercase;">Personalidad del equipo</div>
          <div style="font-size:18px; font-weight:700; color:#f8fafc; margin-top:4px;">${stats.personality}</div>
          <div style="font-size:13px; color:#cbd5e1; margin-top:4px;">Día peak: <b>${stats.peakDay}</b> · Hora peak: <b>${stats.peakHour}</b></div>
        </div>
        <table style="width:100%; border-collapse:collapse; font-size:13px; color:#e2e8f0; margin-bottom:18px;">
          <tr>
            <td style="padding:9px 0; border-bottom:1px solid #334155; color:#94a3b8;">Área principal</td>
            <td style="padding:9px 0; border-bottom:1px solid #334155; text-align:right; font-weight:600;">${stats.topArea.name} (${stats.topArea.count})</td>
          </tr>
          <tr>
            <td style="padding:9px 0; border-bottom:1px solid #334155; color:#94a3b8;">Categoría estrella</td>
            <td style="padding:9px 0; border-bottom:1px solid #334155; text-align:right; font-weight:600;">${stats.topCategory.name} (${stats.topCategory.count})</td>
          </tr>
          <tr>
            <td style="padding:9px 0; border-bottom:1px solid #334155; color:#94a3b8;">MVP del equipo</td>
            <td style="padding:9px 0; border-bottom:1px solid #334155; text-align:right; font-weight:600;">${stats.mvpAgent.name} (${stats.mvpAgent.count})</td>
          </tr>
          <tr>
            <td style="padding:9px 0; color:#94a3b8;">Usuario VIP</td>
            <td style="padding:9px 0; text-align:right; font-weight:600;">${stats.vipUser.name} (${stats.vipUser.count})</td>
          </tr>
        </table>
        ${portalUrl ? `<div style="text-align:center;"><a href="${portalUrl}?wrapped=1" style="display:inline-block; background:#2f4a6d; color:#ffffff; text-decoration:none; padding:11px 24px; border-radius:10px; font-weight:600; font-size:13.5px;">Ver Wrapped Interactivo</a></div>` : ''}
      </div>
      <div style="padding:12px; text-align:center; font-size:11px; color:#64748b; background:#0f172a;">
        Generado automáticamente por ${companyName} · Version 1.0.2
      </div>
    </div>
  </div>`;
}

async function generateWrappedData(period = 'semestral') {
  const months = period === 'anual' ? 12 : 6;
  const since = Date.now() - months * 30 * 24 * 60 * 60 * 1000;
  const allTickets = await dbListTickets();
  const filtered = allTickets.filter(t => {
    const ts = new Date(t.creado_en || 0).getTime();
    return !isNaN(ts) && ts >= since;
  });
  const year = new Date().getFullYear();
  const label = months === 12
    ? `Resumen Anual ${year}`
    : `Semestre ${new Date().getMonth() < 6 ? '1' : '2'} · ${year}`;
  return calculateWrappedStats(filtered, label);
}

app.get('/api/wrapped', async (req, res) => {
  try {
    const period = req.query.period === 'anual' ? 'anual' : 'semestral';
    const stats = await generateWrappedData(period);
    res.json({ ok: true, stats });
  } catch (e) {
    res.status(500).json({ ok: false, error: e.message });
  }
});

app.get('/api/wrapped/settings', requireAuth, requireAdmin, async (req, res) => {
  const estado = await dbGetEstado();
  res.json(estado.wrapped || { enabled: true, frequency: 'semestral', email: estado.empresa?.correo || '' });
});

app.post('/api/wrapped/settings', requireAuth, requireAdmin, async (req, res) => {
  try {
    const { enabled, frequency, email } = req.body || {};
    const estado = await dbGetEstado();
    const wrapped = {
      enabled: Boolean(enabled),
      frequency: frequency === 'anual' ? 'anual' : 'semestral',
      email: String(email || '').trim()
    };
    await dbSaveEstado({ ...estado, wrapped });
    res.json({ ok: true, wrapped });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/wrapped/send', requireAuth, requireAdmin, async (req, res) => {
  try {
    const estado = await dbGetEstado();
    const cfgW = estado.wrapped || {};
    const targetEmail = (req.body?.email || cfgW.email || estado.empresa?.correo || runtimeConfig.mailFrom || '').trim();
    const period = (req.body?.frequency || cfgW.frequency || 'semestral') === 'anual' ? 'anual' : 'semestral';

    if (!targetEmail) {
      return res.status(400).json({ error: 'Ingresa un correo de destino para enviar el Wrapped.' });
    }

    const stats = await generateWrappedData(period);
    const companyName = estado.empresa?.nombre || 'Mesa de Servicio TI';
    const portalUrl = process.env.PUBLIC_URL || `${req.protocol}://${req.get('host')}`;
    const html = buildWrappedEmailHtml(stats, companyName, estado.logo || '', portalUrl);

    await sendMail({
      to: targetEmail,
      subject: `Support Wrapped: ${stats.periodLabel} — ${companyName}`,
      text: `Support Wrapped ${stats.periodLabel}: ${stats.totalTickets} tickets recibidos, ${stats.resolutionRate}% tasa de resolución. Personalidad: ${stats.personality}.`,
      html
    });

    res.json({ ok: true, message: `Wrapped enviado a ${targetEmail}`, stats });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Envío automático programado: 1 de enero y 1 de julio a las 09:00 hrs (America/Santiago)
cron.schedule('0 9 1 1,7 *', async () => {
  try {
    const estado = await dbGetEstado();
    const cfgW = estado.wrapped;
    if (!cfgW || !cfgW.enabled || !cfgW.email) return;
    const currentMonth = new Date().getMonth() + 1; // 1 = Enero, 7 = Julio
    if (cfgW.frequency === 'anual' && currentMonth !== 1) return;

    const stats = await generateWrappedData(cfgW.frequency);
    const companyName = estado.empresa?.nombre || 'Mesa de Servicio TI';
    const portalUrl = process.env.PUBLIC_URL || '';
    const html = buildWrappedEmailHtml(stats, companyName, estado.logo || '', portalUrl);

    await sendMail({
      to: cfgW.email,
      subject: `Support Wrapped: ${stats.periodLabel} — ${companyName}`,
      text: `Support Wrapped ${stats.periodLabel}: ${stats.totalTickets} tickets recibidos, ${stats.resolutionRate}% tasa de resolución.`,
      html
    });
    console.log(`[Wrapped Cron] Enviado a ${cfgW.email}`);
  } catch (err) {
    console.error('[Wrapped Cron] Error:', err.message);
  }
}, { timezone: 'America/Santiago' });

// FALLBACK SPA
app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

// POLLING IMAP CADA 1 MINUTO SI ESTÁ ACTIVO
setInterval(async () => {
  if (runtimeConfig.mailInMode === 'imap' && runtimeConfig.imapHost && runtimeConfig.imapUser && runtimeConfig.imapPass) {
    try {
      await checkImapInbox(runtimeConfig);
    } catch (e) {
      console.error('IMAP polling error:', e.message);
    }
  }
}, 60 * 1000);

app.listen(PORT, () => {
  console.log(`Mesa de Servicio TI corriendo en puerto ${PORT} (BD: ${runtimeConfig.provider})`);
});
