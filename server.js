require('dotenv').config();
const express = require('express');
const path = require('path');
const crypto = require('crypto');
const { createClient } = require('@supabase/supabase-js');

const app = express();
app.use(express.json({ limit: '10mb' }));
app.use(express.urlencoded({ extended: true, limit: '10mb' }));
app.use(express.static(path.join(__dirname)));

const PORT = process.env.PORT || 10000;
const SUPABASE_URL = process.env.SUPABASE_URL;
const SUPABASE_KEY = process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_ANON_KEY;

if (!SUPABASE_URL || !SUPABASE_KEY) {
  console.error('Faltan variables de entorno SUPABASE_URL o SUPABASE_SERVICE_ROLE_KEY');
  process.exit(1);
}

const supabase = createClient(SUPABASE_URL, SUPABASE_KEY);

// ==========================================================
// SESIONES EN MEMORIA Y SEGURIDAD DE CONTRASEÑAS
// ==========================================================
const sesiones = new Map();
const SESSION_TTL = 12 * 60 * 60 * 1000;

function hashPass(pass) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(String(pass), salt, 64).toString('hex');
  return `${salt}:${hash}`;
}

function verifyPass(pass, stored) {
  if (!stored) return false;
  if (!stored.includes(':')) return pass === stored;
  const [salt, key] = stored.split(':');
  const derived = crypto.scryptSync(String(pass), salt, 64).toString('hex');
  return crypto.timingSafeEqual(Buffer.from(key, 'hex'), Buffer.from(derived, 'hex'));
}

function authMiddleware(req, res, next) {
  const auth = req.headers.authorization || '';
  const token = auth.startsWith('Bearer ') ? auth.slice(7) : null;
  if (!token || !sesiones.has(token)) {
    return res.status(401).json({ error: 'No autorizado' });
  }
  const ses = sesiones.get(token);
  if (Date.now() > ses.exp) {
    sesiones.delete(token);
    return res.status(401).json({ error: 'Sesión expirada' });
  }
  req.user = ses.user;
  next();
}

function adminOnly(req, res, next) {
  if (req.user?.rol !== 'admin') {
    return res.status(403).json({ error: 'Requiere rol administrador' });
  }
  next();
}

// ==========================================================
// CONFIGURACIÓN GLOBAL (TABLA helpdesk_config)
// ==========================================================
const DEFAULT_CONFIG = {
  empresa: { nombre: 'PCint', correo: process.env.SMTP_FROM || '' },
  logo: null,
  loginBg: null,
  categorias: ['Hardware / PC', 'Software / Office', 'Red / VPN', 'Accesos y Cuentas', 'ERP / Sistemas', 'Impresoras'],
  usuarios: [
    {
      user: 'admin',
      nombre: 'Administrador TI',
      correo: process.env.SMTP_FROM || '',
      pass: hashPass(process.env.ADMIN_INIT_PASS || 'Admin1234!'),
      rol: 'admin'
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

  if (error) throw error;
  if (!data) {
    await supabase.from('helpdesk_config').insert({ id: 1, data: DEFAULT_CONFIG });
    return JSON.parse(JSON.stringify(DEFAULT_CONFIG));
  }
  return { ...DEFAULT_CONFIG, ...(data.data || {}) };
}

async function saveConfig(newCfg) {
  const { error } = await supabase
    .from('helpdesk_config')
    .upsert({ id: 1, data: newCfg, updated_at: new Date().toISOString() });
  if (error) throw error;
  return newCfg;
}

function sanitizeConfigForClient(cfg) {
  const copy = JSON.parse(JSON.stringify(cfg));
  if (Array.isArray(copy.usuarios)) {
    copy.usuarios = copy.usuarios.map(({ pass, ...rest }) => rest);
  }
  if (copy.integraciones?.spClientSecret) {
    copy.integraciones.spClientSecret = '';
  }
  return copy;
}

// ==========================================================
// ENVÍO DE CORREOS (BREVO API O SMTP)
// ==========================================================
async function enviarCorreoNotificacion({ para, asunto, html }) {
  if (!para) return { enviado: false, error: 'Destinatario sin correo' };

  if (process.env.BREVO_API_KEY) {
    try {
      const resp = await fetch('https://api.brevo.com/v3/smtp/email', {
        method: 'POST',
        headers: {
          'accept': 'application/json',
          'api-key': process.env.BREVO_API_KEY,
          'content-type': 'application/json'
        },
        body: JSON.stringify({
          sender: {
            name: process.env.SMTP_FROM_NAME || 'Mesa de Servicio TI',
            email: process.env.SMTP_FROM || 'soporte@empresa.cl'
          },
          to: [{ email: para }],
          subject: asunto,
          htmlContent: html
        })
      });
      if (!resp.ok) {
        const errTxt = await resp.text();
        return { enviado: false, error: `Brevo: ${errTxt}` };
      }
      return { enviado: true };
    } catch (e) {
      return { enviado: false, error: e.message };
    }
  }

  return { enviado: false, error: 'Correo saliente no configurado (BREVO_API_KEY)' };
}

// ==========================================================
// RUTAS PÚBLICAS (BRANDING, LOGIN, PORTAL Y CHAT EN LÍNEA)
// ==========================================================
app.get('/api/branding', async (req, res) => {
  try {
    const cfg = await getConfig();
    res.json({
      nombre: cfg.empresa?.nombre || 'Mesa de Servicio TI',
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
    const cfg = await getConfig();
    const found = (cfg.usuarios || []).find(
      u => u.user.toLowerCase() === String(user || '').trim().toLowerCase()
    );
    if (!found || !verifyPass(pass, found.pass)) {
      return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
    }
    const token = crypto.randomBytes(32).toString('hex');
    const safeUser = { user: found.user, nombre: found.nombre, correo: found.correo, rol: found.rol };
    sesiones.set(token, { user: safeUser, exp: Date.now() + SESSION_TTL });
    res.json({ token, user: safeUser });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Crear solicitud desde el portal público sin iniciar sesión
app.post('/api/portal/tickets', async (req, res) => {
  try {
    const nombre = String(req.body.nombre || '').trim();
    const correo = String(req.body.correo || '').trim().toLowerCase();
    const asunto = String(req.body.asunto || '').trim();
    const descripcion = String(req.body.descripcion || '').trim();

    if (!nombre || !correo || !asunto || !descripcion) {
      return res.status(400).json({ error: 'Todos los campos son obligatorios.' });
    }

    const cfg = await getConfig();
    const catDefault = (cfg.categorias && cfg.categorias[0]) || 'General';
    const ahora = new Date().toISOString();

    const nuevo = {
      solicitante_nombre: nombre,
      solicitante_correo: correo,
      asunto,
      descripcion,
      categoria: catDefault,
      prioridad: 'Media',
      estado: 'Abierto',
      origen: 'Portal Web',
      creado_en: ahora,
      mensajes: [
        { autor: nombre, rol: 'solicitante', texto: descripcion, fecha: ahora }
      ]
    };

    const { data, error } = await supabase
      .from('tickets')
      .insert(nuevo)
      .select()
      .single();

    if (error) throw error;

    await enviarCorreoNotificacion({
      para: correo,
      asunto: `[Ticket #TKT-${data.numero}] Hemos recibido tu solicitud: ${asunto}`,
      html: `<p>Hola <strong>${nombre}</strong>,</p>
             <p>Tu solicitud fue registrada con el número <strong>#TKT-${data.numero}</strong>.</p>
             <p>Puedes consultar su estado o chatear con soporte desde el portal usando tu número de ticket y correo.</p>`
    });

    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Consultar seguimiento público de un ticket (N° + correo del solicitante)
app.post('/api/portal/seguimiento', async (req, res) => {
  try {
    const rawNum = String(req.body.numero || '').replace(/[^0-9]/g, '');
    const correo = String(req.body.correo || '').trim().toLowerCase();
    if (!rawNum || !correo) {
      return res.status(400).json({ error: 'Ingresa el número de ticket y tu correo.' });
    }

    const { data, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('numero', Number(rawNum))
      .ilike('solicitante_correo', correo)
      .maybeSingle();

    if (error) throw error;
    if (!data) {
      return res.status(404).json({ error: 'No se encontró un ticket con ese número y correo.' });
    }

    const mensajesPublicos = (Array.isArray(data.mensajes) ? data.mensajes : [])
      .filter(m => m.rol !== 'nota_interna');

    res.json({
      id: data.id,
      numero: data.numero,
      asunto: data.asunto,
      estado: data.estado,
      prioridad: data.prioridad,
      categoria: data.categoria,
      agente_nombre: data.agente_nombre || 'Por asignar',
      creado_en: data.creado_en,
      mensajes: mensajesPublicos
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Enviar mensaje desde el chat público del solicitante
app.post('/api/portal/seguimiento/mensaje', async (req, res) => {
  try {
    const rawNum = String(req.body.numero || '').replace(/[^0-9]/g, '');
    const correo = String(req.body.correo || '').trim().toLowerCase();
    const texto = String(req.body.texto || '').trim();
    if (!rawNum || !correo || !texto) {
      return res.status(400).json({ error: 'Faltan datos para enviar el mensaje.' });
    }

    const { data: t, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('numero', Number(rawNum))
      .ilike('solicitante_correo', correo)
      .maybeSingle();

    if (error) throw error;
    if (!t) return res.status(404).json({ error: 'Ticket no encontrado.' });

    const nuevoMsg = {
      autor: t.solicitante_nombre || correo,
      rol: 'solicitante',
      texto,
      fecha: new Date().toISOString()
    };

    const mensajes = [...(Array.isArray(t.mensajes) ? t.mensajes : []), nuevoMsg];
    const nuevoEstado = (t.estado === 'Resuelto' || t.estado === 'Cerrado') ? 'Abierto' : t.estado;

    const { data: updated, error: upErr } = await supabase
      .from('tickets')
      .update({ mensajes, estado: nuevoEstado })
      .eq('id', t.id)
      .select()
      .single();

    if (upErr) throw upErr;

    res.json({
      id: updated.id,
      numero: updated.numero,
      asunto: updated.asunto,
      estado: updated.estado,
      prioridad: updated.prioridad,
      categoria: updated.categoria,
      agente_nombre: updated.agente_nombre || 'Por asignar',
      creado_en: updated.creado_en,
      mensajes: (updated.mensajes || []).filter(m => m.rol !== 'nota_interna')
    });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Webhook correo entrante -> Ticket automático
app.post('/api/webhooks/email', async (req, res) => {
  try {
    const expectedKey = process.env.INBOUND_WEBHOOK_KEY;
    const providedKey = req.query.key || req.headers['x-webhook-key'];
    if (expectedKey && providedKey !== expectedKey) {
      return res.status(401).json({ error: 'Webhook key inválida' });
    }

    const body = req.body || {};
    const fromRaw = body.from || body.sender || body.email || '';
    const correoMatch = String(fromRaw).match(/[\w.-]+@[\w.-]+\.\w+/);
    const correo = correoMatch ? correoMatch[0].toLowerCase() : String(fromRaw).trim().toLowerCase();
    const nombre = body.fromName || correo.split('@')[0] || 'Usuario Correo';
    const asunto = String(body.subject || 'Solicitud vía correo').trim();
    const descripcion = String(body.text || body.plain || body.html || asunto).trim();

    if (!correo) return res.status(400).json({ error: 'Remitente vacío' });

    const cfg = await getConfig();
    const ahora = new Date().toISOString();
    const { data, error } = await supabase
      .from('tickets')
      .insert({
        solicitante_nombre: nombre,
        solicitante_correo: correo,
        asunto,
        descripcion,
        categoria: (cfg.categorias && cfg.categorias[0]) || 'General',
        prioridad: 'Media',
        estado: 'Abierto',
        origen: 'Correo Electrónico',
        creado_en: ahora,
        mensajes: [{ autor: nombre, rol: 'solicitante', texto: descripcion, fecha: ahora }]
      })
      .select()
      .single();

    if (error) throw error;
    res.json({ ok: true, numero: data.numero });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ==========================================================
// RUTAS PROTEGIDAS (AGENTES Y ADMINISTRADORES)
// ==========================================================
app.get('/api/estado', authMiddleware, async (req, res) => {
  try {
    const cfg = await getConfig();
    res.json(sanitizeConfigForClient(cfg));
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.put('/api/estado', authMiddleware, adminOnly, async (req, res) => {
  try {
    const cfg = await getConfig();
    const patch = req.body || {};
    if (patch.empresa !== undefined) cfg.empresa = patch.empresa;
    if (patch.logo !== undefined) cfg.logo = patch.logo;
    if (patch.loginBg !== undefined) cfg.loginBg = patch.loginBg;
    if (patch.categorias !== undefined) cfg.categorias = patch.categorias;
    if (patch.integraciones !== undefined) {
      const prevSecret = cfg.integraciones?.spClientSecret || '';
      cfg.integraciones = {
        ...cfg.integraciones,
        ...patch.integraciones,
        spClientSecret: patch.integraciones.spClientSecret || prevSecret
      };
    }
    await saveConfig(cfg);
    res.json({ estado: sanitizeConfigForClient(cfg) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios', authMiddleware, adminOnly, async (req, res) => {
  try {
    const { user, nombre, correo, pass, rol } = req.body || {};
    if (!user || !nombre || !pass || pass.length < 8) {
      return res.status(400).json({ error: 'Datos inválidos' });
    }
    const cfg = await getConfig();
    if ((cfg.usuarios || []).some(u => u.user.toLowerCase() === user.trim().toLowerCase())) {
      return res.status(400).json({ error: 'El usuario ya existe' });
    }
    cfg.usuarios.push({
      user: user.trim(),
      nombre: nombre.trim(),
      correo: (correo || '').trim(),
      pass: hashPass(pass),
      rol: rol === 'admin' ? 'admin' : 'agente'
    });
    await saveConfig(cfg);
    res.json({ usuarios: sanitizeConfigForClient(cfg).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/usuarios/:user', authMiddleware, adminOnly, async (req, res) => {
  try {
    const target = req.params.user;
    if (target === req.user.user) {
      return res.status(400).json({ error: 'No puedes eliminar tu propio usuario' });
    }
    const cfg = await getConfig();
    cfg.usuarios = (cfg.usuarios || []).filter(u => u.user !== target);
    await saveConfig(cfg);
    res.json({ usuarios: sanitizeConfigForClient(cfg).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios/cambiar-clave', authMiddleware, async (req, res) => {
  try {
    const { actual, nueva } = req.body || {};
    if (!nueva || nueva.length < 8) {
      return res.status(400).json({ error: 'La nueva contraseña debe tener al menos 8 caracteres' });
    }
    const cfg = await getConfig();
    const idx = (cfg.usuarios || []).findIndex(u => u.user === req.user.user);
    if (idx === -1 || !verifyPass(actual, cfg.usuarios[idx].pass)) {
      return res.status(400).json({ error: 'Contraseña actual incorrecta' });
    }
    cfg.usuarios[idx].pass = hashPass(nueva);
    await saveConfig(cfg);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// CRUD TICKETS
app.get('/api/tickets', authMiddleware, async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('tickets')
      .select('*')
      .order('numero', { ascending: false });
    if (error) throw error;
    res.json(data || []);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets', authMiddleware, async (req, res) => {
  try {
    const b = req.body || {};
    const cfg = await getConfig();
    const ag = (cfg.usuarios || []).find(u => u.user === b.agente_user);
    const ahora = new Date().toISOString();

    const nuevo = {
      solicitante_nombre: String(b.solicitante_nombre || '').trim(),
      solicitante_correo: String(b.solicitante_correo || '').trim().toLowerCase(),
      asunto: String(b.asunto || '').trim(),
      descripcion: String(b.descripcion || '').trim(),
      categoria: b.categoria || 'General',
      prioridad: b.prioridad || 'Media',
      estado: 'Abierto',
      agente_user: ag ? ag.user : null,
      agente_nombre: ag ? ag.nombre : null,
      origen: 'Manual TI',
      creado_en: ahora,
      mensajes: [
        { autor: b.solicitante_nombre || 'Solicitante', rol: 'solicitante', texto: b.descripcion || b.asunto, fecha: ahora }
      ]
    };

    const { data, error } = await supabase.from('tickets').insert(nuevo).select().single();
    if (error) throw error;

    await enviarCorreoNotificacion({
      para: nuevo.solicitante_correo,
      asunto: `[Ticket #TKT-${data.numero}] Registrado: ${nuevo.asunto}`,
      html: `<p>Hola <strong>${nuevo.solicitante_nombre}</strong>,</p>
             <p>Se ha registrado tu requerimiento con el número <strong>#TKT-${data.numero}</strong>.</p>`
    });

    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.patch('/api/tickets/:id', authMiddleware, async (req, res) => {
  try {
    const b = req.body || {};
    const cfg = await getConfig();
    const patch = {};
    if (b.estado !== undefined) {
      patch.estado = b.estado;
      if (b.estado === 'Resuelto' || b.estado === 'Cerrado') {
        patch.resuelto_en = new Date().toISOString();
      }
    }
    if (b.prioridad !== undefined) patch.prioridad = b.prioridad;
    if (b.categoria !== undefined) patch.categoria = b.categoria;
    if (b.agente_user !== undefined) {
      const ag = (cfg.usuarios || []).find(u => u.user === b.agente_user);
      patch.agente_user = ag ? ag.user : null;
      patch.agente_nombre = ag ? ag.nombre : null;
    }

    const { data, error } = await supabase
      .from('tickets')
      .update(patch)
      .eq('id', req.params.id)
      .select()
      .single();
    if (error) throw error;
    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets/:id/responder', authMiddleware, async (req, res) => {
  try {
    const { texto, nuevo_estado, enviar_email, nota_interna } = req.body || {};
    const { data: t, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('id', req.params.id)
      .single();
    if (error || !t) return res.status(404).json({ error: 'Ticket no encontrado' });

    const ahora = new Date().toISOString();
    let mailEnviado = false;
    let mailError = null;

    if (!nota_interna && enviar_email) {
      const resMail = await enviarCorreoNotificacion({
        para: t.solicitante_correo,
        asunto: `Re: [Ticket #TKT-${t.numero}] ${t.asunto}`,
        html: `<p>Hola <strong>${t.solicitante_nombre}</strong>,</p>
               <p>El equipo de Soporte TI ha respondido tu ticket <strong>#TKT-${t.numero}</strong>:</p>
               <blockquote style="border-left:3px solid #2f4a6d;padding-left:12px;color:#1f2937">${String(texto).replace(/\n/g, '<br>')}</blockquote>
               <p>Estado actual: <strong>${nuevo_estado || t.estado}</strong></p>`
      });
      mailEnviado = resMail.enviado;
      mailError = resMail.error || null;
    }

    const nuevoMsg = {
      autor: req.user.nombre || req.user.user,
      rol: nota_interna ? 'nota_interna' : 'agente',
      texto: String(texto).trim(),
      fecha: ahora,
      correo_enviado: mailEnviado
    };

    const mensajes = [...(Array.isArray(t.mensajes) ? t.mensajes : []), nuevoMsg];
    const patch = { mensajes };
    if (nuevo_estado) {
      patch.estado = nuevo_estado;
      if (nuevo_estado === 'Resuelto' || nuevo_estado === 'Cerrado') {
        patch.resuelto_en = ahora;
      }
    }

    const { data: updated, error: upErr } = await supabase
      .from('tickets')
      .update(patch)
      .eq('id', t.id)
      .select()
      .single();
    if (upErr) throw upErr;

    res.json({ ticket: updated, mailEnviado, mailError });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/tickets/:id', authMiddleware, adminOnly, async (req, res) => {
  try {
    const { error } = await supabase.from('tickets').delete().eq('id', req.params.id);
    if (error) throw error;
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// SINCRONIZACIÓN SHAREPOINT / GOOGLE DRIVE
app.post('/api/tickets/:id/sync-cloud', authMiddleware, async (req, res) => {
  try {
    const cfg = await getConfig();
    const integ = cfg.integraciones || {};
    if (!integ.tipo || integ.tipo === 'ninguna') {
      return res.status(400).json({ error: 'Configura primero SharePoint o Google Drive en Configuración.' });
    }

    const { data: t, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('id', req.params.id)
      .single();
    if (error || !t) return res.status(404).json({ error: 'Ticket no encontrado' });

    const archivo = `TKT-${t.numero}_${new Date().toISOString().split('T')[0]}.json`;
    const contenido = JSON.stringify(t, null, 2);
    let destino = '';

    if (integ.tipo === 'drive_webhook') {
      if (!integ.driveWebhookUrl) return res.status(400).json({ error: 'Falta URL Webhook de Google Drive' });
      const r = await fetch(integ.driveWebhookUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ archivo, ticket: t })
      });
      if (!r.ok) throw new Error('Error enviando a Google Drive Webhook');
      destino = 'Google Drive';
    } else if (integ.tipo === 'sharepoint') {
      const tokenResp = await fetch(`https://login.microsoftonline.com/${integ.spTenantId}/oauth2/v2.0/token`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          client_id: integ.spClientId,
          client_secret: integ.spClientSecret,
          scope: 'https://graph.microsoft.com/.default',
          grant_type: 'client_credentials'
        })
      });
      const tokenData = await tokenResp.json();
      if (!tokenData.access_token) throw new Error('No se pudo autenticar con Microsoft Graph');

      const folder = encodeURIComponent(integ.spFolder || 'Helpdesk_Tickets');
      const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${integ.spSiteId}/drive/root:/${folder}/${archivo}:/content`;
      const upResp = await fetch(uploadUrl, {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${tokenData.access_token}`,
          'Content-Type': 'application/json'
        },
        body: contenido
      });
      if (!upResp.ok) throw new Error('Error subiendo archivo a SharePoint');
      destino = 'SharePoint';
    }

    const syncInfo = { destino, archivo, fecha: new Date().toISOString() };
    await supabase.from('tickets').update({ cloud_sync: syncInfo }).eq('id', t.id);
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
