try { require('dotenv').config(); } catch (_) {}
const express = require('express');
const crypto = require('crypto');
const path = require('path');
const { createClient } = require('@supabase/supabase-js');

const app = express();
const PORT = process.env.PORT || 10000;

// ==========================================================
// VALIDACIÓN DE VARIABLES DE ENTORNO (COMPATIBLE CON RENDER)
// ==========================================================
const SUPABASE_URL = (process.env.SUPABASE_URL || '').trim();
const SUPABASE_KEY = (process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_SERVICE_KEY || '').trim();
const SESSION_SECRET = (process.env.SESSION_SECRET || 'helpdesk-pcint-secret-2026').trim();
const INITIAL_ADMIN_PASS = (process.env.INITIAL_ADMIN_PASS || 'Admin1234!').trim();
const ADMIN_EMAIL = (process.env.ADMIN_EMAIL || process.env.MAIL_FROM || '').trim().toLowerCase();
const BREVO_API_KEY = (process.env.BREVO_API_KEY || '').trim();
const MAIL_FROM = (process.env.MAIL_FROM || '').trim();
const MAIL_FROM_NAME = (process.env.MAIL_FROM_NAME || 'Mesa de Servicio TI').trim();
const INBOUND_WEBHOOK_KEY = (process.env.INBOUND_WEBHOOK_KEY || '').trim();

if (!SUPABASE_URL || !SUPABASE_KEY) {
  console.error('Faltan variables de entorno SUPABASE_URL o SUPABASE_SERVICE_ROLE_KEY / SUPABASE_SERVICE_KEY');
  process.exit(1);
}

const supabase = createClient(SUPABASE_URL, SUPABASE_KEY, {
  auth: { persistSession: false, autoRefreshToken: false }
});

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

// ==========================================================
// GESTIÓN DE CONFIGURACIÓN EN SUPABASE (helpdesk_config)
// ==========================================================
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

async function getConfig() {
  const { data, error } = await supabase
    .from('helpdesk_config')
    .select('data')
    .eq('id', 1)
    .maybeSingle();

  if (error) throw new Error(`Error Supabase (helpdesk_config): ${error.message}`);

  if (!data) {
    const initial = JSON.parse(JSON.stringify(DEFAULT_CONFIG));
    initial.usuarios[0].pass = hashPassword(INITIAL_ADMIN_PASS);
    initial.usuarios[0].correo = ADMIN_EMAIL;
    const { error: insErr } = await supabase
      .from('helpdesk_config')
      .insert({ id: 1, data: initial, updated_at: new Date().toISOString() });
    if (insErr) throw new Error(`Error insertando config inicial: ${insErr.message}`);
    return initial;
  }

  const cfg = { ...DEFAULT_CONFIG, ...(data.data || {}) };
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
    // Sincroniza la contraseña y correo del admin si cambiaron en las variables de entorno de Render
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

  if (dirty) await saveConfig(cfg);
  return cfg;
}

async function saveConfig(newData) {
  const { error } = await supabase
    .from('helpdesk_config')
    .upsert({ id: 1, data: newData, updated_at: new Date().toISOString() }, { onConflict: 'id' });
  if (error) throw new Error(error.message);
  return newData;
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
      loginBg: cfg.loginBg || null
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/login', async (req, res) => {
  try {
    const { user, pass } = req.body || {};
    if (!user || !pass) return res.status(400).json({ error: 'Completa usuario y contraseña' });

    const loginInput = String(user).trim().toLowerCase();
    const cfg = await getConfig();

    // Permite iniciar sesión tanto con nombre de usuario ("admin") como con correo electrónico
    const found = (cfg.usuarios || []).find(u =>
      u.user.toLowerCase() === loginInput ||
      (u.correo && u.correo.trim().toLowerCase() === loginInput)
    );

    if (!found || !verifyPassword(pass, found.pass)) {
      return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
    }

    const userSafe = { user: found.user, nombre: found.nombre, correo: found.correo || '', rol: found.rol };
    const token = signToken(userSafe);
    res.json({ token, user: userSafe });
  } catch (e) {
    console.error('Error en /api/login:', e.message);
    res.status(500).json({ error: `Error de servidor/BD: ${e.message}` });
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

    const { data, error } = await supabase
      .from('tickets')
      .insert({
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
      })
      .select()
      .single();

    if (error) throw new Error(error.message);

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

    const { data, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('numero', Number(rawNum))
      .ilike('solicitante_correo', correo)
      .maybeSingle();

    if (error) throw new Error(error.message);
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

    const { data: ticket, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('numero', Number(rawNum))
      .ilike('solicitante_correo', correo)
      .maybeSingle();

    if (error) throw new Error(error.message);
    if (!ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const mensajes = Array.isArray(ticket.mensajes) ? [...ticket.mensajes] : [];
    mensajes.push({
      autor: ticket.solicitante_nombre,
      rol: 'solicitante',
      texto,
      fecha: new Date().toISOString()
    });

    const nuevoEstado = ticket.estado === 'Resuelto' || ticket.estado === 'Cerrado' ? 'Abierto' : ticket.estado;

    const { data: updated, error: upErr } = await supabase
      .from('tickets')
      .update({ mensajes, estado: nuevoEstado })
      .eq('id', ticket.id)
      .select()
      .single();

    if (upErr) throw new Error(upErr.message);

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
    const { data, error } = await supabase
      .from('tickets')
      .insert({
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
      })
      .select()
      .single();

    if (error) throw new Error(error.message);
    res.json({ ok: true, ticket: data.numero });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// ENDPOINTS PROTEGIDOS (PANEL AGENTES / ADMIN)
// ==========================================================
app.get('/api/estado', requireAuth, async (req, res) => {
  try {
    const cfg = await getConfig();
    res.json(sanitizeConfigForClient(cfg));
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
    const { data, error } = await supabase
      .from('tickets')
      .select('*')
      .order('numero', { ascending: false });
    if (error) throw new Error(error.message);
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

    const { data, error } = await supabase
      .from('tickets')
      .insert({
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
      })
      .select()
      .single();

    if (error) throw new Error(error.message);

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

    const { data, error } = await supabase
      .from('tickets')
      .update(updates)
      .eq('id', id)
      .select()
      .single();

    if (error) throw new Error(error.message);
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

    const { data: ticket, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('id', id)
      .single();

    if (error || !ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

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

    const { data: updated, error: upErr } = await supabase
      .from('tickets')
      .update(updates)
      .eq('id', id)
      .select()
      .single();

    if (upErr) throw new Error(upErr.message);

    res.json({ ticket: updated, mailEnviado, mailError });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/tickets/:id', requireAuth, requireAdmin, async (req, res) => {
  try {
    const { error } = await supabase.from('tickets').delete().eq('id', req.params.id);
    if (error) throw new Error(error.message);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// SINCRONIZACIÓN EXTERNA (SHAREPOINT / GOOGLE DRIVE WEBHOOK)
// ==========================================================
app.post('/api/tickets/:id/sync-cloud', requireAuth, async (req, res) => {
  try {
    const cfg = await getConfig();
    const integ = cfg.integraciones || {};
    if (!integ.tipo || integ.tipo === 'ninguna') {
      return res.status(400).json({ error: 'No hay proveedor de nube configurado en Configuración' });
    }

    const { data: ticket, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('id', req.params.id)
      .single();

    if (error || !ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const fileName = `TKT-${ticket.numero}_${new Date().toISOString().slice(0, 10)}.json`;
    let destino = '';

    if (integ.tipo === 'drive_webhook') {
      if (!integ.driveWebhookUrl) return res.status(400).json({ error: 'Falta URL Webhook de Google Drive' });
      const r = await fetch(integ.driveWebhookUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ fileName, ticket })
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
    await supabase.from('tickets').update({ cloud_sync: syncInfo }).eq('id', ticket.id);

    res.json({ ok: true, syncInfo });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.get('*', (req, res) => {
  res.sendFile(path.join(__dirname, 'index.html'));
});

app.listen(PORT, () => {
  console.log(`Mesa de Servicio TI corriendo en el puerto ${PORT}`);
});
