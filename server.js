const express = require('express');
const path = require('path');
const crypto = require('crypto');
const { createClient } = require('@supabase/supabase-js');

const app = express();
app.set('trust proxy', 1);
app.use(express.json({ limit: '15mb' }));
app.use(express.urlencoded({ extended: true, limit: '15mb' }));

// ---------- Cabeceras de seguridad HTTP ----------
app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'SAMEORIGIN');
  res.setHeader('Referrer-Policy', 'strict-origin-when-cross-origin');
  res.setHeader('Permissions-Policy', 'camera=(), microphone=(), geolocation=()');
  next();
});

// ---------- Variables de entorno (Render) ----------
const ADMIN_KEY            = (process.env.ADMIN_KEY || '').trim();
const SESSION_SECRET       = (process.env.SESSION_SECRET || ADMIN_KEY || crypto.randomBytes(32).toString('hex')).trim();
const INITIAL_ADMIN_PASS   = (process.env.INITIAL_ADMIN_PASS || 'Admin@2026!').trim();
const INBOUND_WEBHOOK_KEY  = (process.env.INBOUND_WEBHOOK_KEY || ADMIN_KEY).trim();

const BREVO_API_KEY        = (process.env.BREVO_API_KEY || '').trim();
const MAIL_FROM            = (process.env.MAIL_FROM || '').trim();
const MAIL_FROM_NAME       = (process.env.MAIL_FROM_NAME || 'Mesa de Servicio TI').trim();
const PUBLIC_URL           = (process.env.PUBLIC_URL || '').trim().replace(/\/$/, '');

const SUPABASE_URL         = (process.env.SUPABASE_URL || '').trim();
const SUPABASE_SERVICE_KEY = (process.env.SUPABASE_SERVICE_KEY || '').trim();

const supabase = createClient(SUPABASE_URL, SUPABASE_SERVICE_KEY, {
  auth: { persistSession: false }
});

const BUCKET_ADJUNTOS = 'helpdesk-adjuntos';

// ---------- Rate Limiter ----------
const intentosIP = new Map();
function rateLimit(maxIntentos = 12, ventanaMs = 15 * 60 * 1000) {
  return (req, res, next) => {
    const ip = req.ip || req.socket.remoteAddress || 'unknown';
    const ahora = Date.now();
    const reg = intentosIP.get(ip) || { count: 0, reset: ahora + ventanaMs };
    if (ahora > reg.reset) {
      reg.count = 0;
      reg.reset = ahora + ventanaMs;
    }
    reg.count++;
    intentosIP.set(ip, reg);
    if (reg.count > maxIntentos) {
      return res.status(429).json({ error: 'Demasiados intentos. Espera 15 minutos.' });
    }
    next();
  };
}

// ---------- Criptografía ----------
function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(String(password), salt, 64).toString('hex');
  return `scrypt:${salt}:${hash}`;
}

function verifyPassword(password, stored) {
  if (!stored) return false;
  if (!stored.startsWith('scrypt:')) {
    const a = Buffer.from(String(password));
    const b = Buffer.from(String(stored));
    return a.length === b.length && crypto.timingSafeEqual(a, b);
  }
  const [, salt, originalHash] = stored.split(':');
  const hashBuf = crypto.scryptSync(String(password), salt, 64);
  const origBuf = Buffer.from(originalHash, 'hex');
  return hashBuf.length === origBuf.length && crypto.timingSafeEqual(hashBuf, origBuf);
}

function firmarToken(payloadObj) {
  const payload = Buffer.from(JSON.stringify(payloadObj)).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(payload).digest('base64url');
  return `${payload}.${sig}`;
}

function verificarToken(token) {
  if (!token || typeof token !== 'string' || !token.includes('.')) return null;
  const [payload, sig] = token.split('.');
  const expected = crypto.createHmac('sha256', SESSION_SECRET).update(payload).digest('base64url');
  const a = Buffer.from(sig);
  const b = Buffer.from(expected);
  if (a.length !== b.length || !crypto.timingSafeEqual(a, b)) return null;
  try {
    const data = JSON.parse(Buffer.from(payload, 'base64url').toString('utf8'));
    if (data.exp && Date.now() > data.exp) return null;
    return data;
  } catch {
    return null;
  }
}

function requireAuth(req, res, next) {
  const auth = req.headers.authorization || '';
  const token = auth.startsWith('Bearer ') ? auth.slice(7) : '';
  const user = verificarToken(token);
  if (!user) return res.status(401).json({ error: 'Sesión expirada o no autorizada' });
  req.user = user;
  next();
}

function requireAdminRole(req, res, next) {
  if (!req.user || req.user.rol !== 'admin') {
    return res.status(403).json({ error: 'Acceso denegado: se requiere rol Administrador' });
  }
  next();
}

function esc(t) {
  return String(t == null ? '' : t).replace(/[&<>"']/g, (c) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  }[c]));
}

// ---------- Estado Global (Configuración, Categorías, Agentes, Integraciones) ----------
async function getEstadoDB() {
  const { data, error } = await supabase
    .from('helpdesk_estado')
    .select('datos')
    .eq('id', 'principal')
    .single();
  if (error && error.code !== 'PGRST116') throw error;

  let datos = (data && data.datos) ? data.datos : {};
  let dirty = false;

  if (!Array.isArray(datos.usuarios) || datos.usuarios.length === 0) {
    datos.usuarios = [{
      user: 'admin',
      passHash: hashPassword(INITIAL_ADMIN_PASS),
      nombre: 'Administrador TI',
      correo: MAIL_FROM || 'soporte@empresa.cl',
      rol: 'admin'
    }];
    dirty = true;
  }
  if (!Array.isArray(datos.categorias) || datos.categorias.length === 0) {
    datos.categorias = [
      'Soporte Hardware / PC',
      'Correo / Microsoft 365',
      'Red / VPN / Wi-Fi',
      'ERP / Sistemas Internos',
      'Accesos y Contraseñas',
      'Impresoras y Periféricos',
      'Solicitud de Equipamiento'
    ];
    dirty = true;
  }
  if (!datos.empresa) {
    datos.empresa = { nombre: '', rut: '', direccion: '', telefono: '', correo: '', web: '' };
    dirty = true;
  }
  if (!datos.integraciones) {
    datos.integraciones = {
      tipo: 'ninguna', // 'ninguna' | 'sharepoint' | 'drive_webhook'
      spTenantId: '',
      spClientId: '',
      spClientSecret: '',
      spSiteId: '',
      spFolder: 'Helpdesk_Tickets',
      driveWebhookUrl: ''
    };
    dirty = true;
  }

  if (dirty) await saveEstadoDB(datos);
  return datos;
}

async function saveEstadoDB(datos) {
  const { error } = await supabase
    .from('helpdesk_estado')
    .upsert({ id: 'principal', datos, actualizado_en: new Date().toISOString() });
  if (error) throw error;
}

function sanitizarEstadoCliente(datos, esAdmin) {
  const integ = { ...(datos.integraciones || {}) };
  if (!esAdmin) {
    delete integ.spClientSecret;
    delete integ.driveWebhookUrl;
  } else if (integ.spClientSecret) {
    integ.spClientSecretMask = '••••••••••••';
    delete integ.spClientSecret;
  }
  return {
    empresa: datos.empresa || {},
    logo: datos.logo || null,
    loginBg: datos.loginBg || null,
    categorias: datos.categorias || [],
    integraciones: integ,
    usuarios: (datos.usuarios || []).map(({ user, nombre, correo, rol }) => ({
      user, nombre, correo: correo || '', rol
    }))
  };
}

// ---------- Envío de correos vía Brevo ----------
async function enviarCorreo({ to, toName, subject, html, replyTo }) {
  if (!BREVO_API_KEY || !MAIL_FROM) {
    console.warn('Correo omitido: falta BREVO_API_KEY o MAIL_FROM');
    return false;
  }
  const body = {
    sender: { name: MAIL_FROM_NAME, email: MAIL_FROM },
    to: [{ email: to, name: toName || to }],
    subject,
    htmlContent: html
  };
  if (replyTo) body.replyTo = { email: replyTo };

  const r = await fetch('https://api.brevo.com/v3/smtp/email', {
    method: 'POST',
    headers: { 'api-key': BREVO_API_KEY, 'Content-Type': 'application/json', accept: 'application/json' },
    body: JSON.stringify(body)
  });
  if (!r.ok) {
    const txt = await r.text();
    throw new Error(`Error Brevo (${r.status}): ${txt}`);
  }
  return true;
}

// ---------- Clasificación automática de categoría por palabras clave ----------
function detectarCategoria(asunto, texto, categoriasDisponibles) {
  const full = `${asunto} ${texto}`.toLowerCase();
  const reglas = [
    { keys: ['correo', 'outlook', 'office', '365', 'teams', 'onedrive', 'sharepoint', 'licencia'], match: 'Correo / Microsoft 365' },
    { keys: ['vpn', 'red', 'wifi', 'wi-fi', 'internet', 'ip', 'carpeta compartida'], match: 'Red / VPN / Wi-Fi' },
    { keys: ['erp', 'softland', 'manager', 'sistema', 'base de datos', 'sql'], match: 'ERP / Sistemas Internos' },
    { keys: ['clave', 'contraseña', 'password', 'acceso', 'bloqueo', 'mfa', 'usuario'], match: 'Accesos y Contraseñas' },
    { keys: ['impresora', 'toner', 'escaner', 'escáner', 'mouse', 'teclado', 'monitor'], match: 'Impresoras y Periféricos' },
    { keys: ['notebook', 'pc', 'computador', 'lento', 'pantalla', 'bateria', 'disco', 'ram'], match: 'Soporte Hardware / PC' }
  ];
  for (const r of reglas) {
    if (r.keys.some((k) => full.includes(k))) {
      const encontrada = categoriasDisponibles.find((c) => c.toLowerCase() === r.match.toLowerCase());
      if (encontrada) return encontrada;
    }
  }
  return categoriasDisponibles[0] || 'Soporte General';
}

// ---------- Sincronización con SharePoint (Sites.Selected) o Google Drive ----------
async function sincronizarTicketCloud(ticket, datos) {
  const cfg = datos.integraciones || {};
  if (!cfg.tipo || cfg.tipo === 'ninguna') {
    throw new Error('No hay integración externa configurada en Configuración.');
  }

  const resumenJson = JSON.stringify({
    ticket_numero: ticket.numero,
    id: ticket.id,
    asunto: ticket.asunto,
    categoria: ticket.categoria,
    prioridad: ticket.prioridad,
    estado: ticket.estado,
    solicitante: { nombre: ticket.solicitante_nombre, correo: ticket.solicitante_correo },
    agente: ticket.agente_nombre || 'Sin asignar',
    creado_en: ticket.creado_en,
    resuelto_en: ticket.resuelto_en,
    historial_mensajes: ticket.mensajes
  }, null, 2);

  if (cfg.tipo === 'sharepoint') {
    if (!cfg.spTenantId || !cfg.spClientId || !cfg.spClientSecret || !cfg.spSiteId) {
      throw new Error('Faltan credenciales de Microsoft Entra ID / SharePoint en Configuración.');
    }
    // 1. Obtener Token OAuth2 Client Credentials
    const tokenRes = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(cfg.spTenantId)}/oauth2/v2.0/token`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        client_id: cfg.spClientId,
        client_secret: cfg.spClientSecret,
        scope: 'https://graph.microsoft.com/.default',
        grant_type: 'client_credentials'
      })
    });
    const tokenData = await tokenRes.json();
    if (!tokenRes.ok || !tokenData.access_token) {
      throw new Error(`Error autenticando con Microsoft Entra ID: ${tokenData.error_description || tokenRes.status}`);
    }

    // 2. Subir archivo JSON del ticket al sitio aislado de SharePoint
    const carpeta = (cfg.spFolder || 'Helpdesk_Tickets').replace(/^\/+|\/+$/g, '');
    const nombreArchivo = `Ticket_${String(ticket.numero).padStart(4, '0')}_${ticket.id.slice(0, 8)}.json`;
    const graphUrl = `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(cfg.spSiteId)}/drive/root:/${encodeURI(carpeta)}/${encodeURI(nombreArchivo)}:/content`;

    const upRes = await fetch(graphUrl, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${tokenData.access_token}`,
        'Content-Type': 'application/json'
      },
      body: resumenJson
    });
    const upData = await upRes.json();
    if (!upRes.ok) {
      throw new Error(`Error subiendo a SharePoint: ${upData.error?.message || upRes.status}`);
    }
    return {
      destino: 'SharePoint',
      archivo: nombreArchivo,
      webUrl: upData.webUrl || '',
      fecha: new Date().toISOString()
    };
  }

  if (cfg.tipo === 'drive_webhook') {
    if (!cfg.driveWebhookUrl) {
      throw new Error('Falta configurar la URL del Webhook de Google Drive / Apps Script.');
    }
    const r = await fetch(cfg.driveWebhookUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: resumenJson
    });
    if (!r.ok) throw new Error(`Webhook Drive respondió ${r.status}`);
    const resp = await r.json().catch(() => ({}));
    return {
      destino: 'Google Drive',
      archivo: `Ticket_${String(ticket.numero).padStart(4, '0')}.json`,
      webUrl: resp.url || '',
      fecha: new Date().toISOString()
    };
  }

  throw new Error('Tipo de integración no soportado.');
}

// ---------- Rutas HTML y Health ----------
app.get('/', (req, res) => res.sendFile(path.join(__dirname, 'index.html')));
app.get('/health', (req, res) => res.json({ ok: true }));

// ---------- API Pública de Branding ----------
app.get('/api/branding', async (req, res) => {
  try {
    const datos = await getEstadoDB();
    res.json({
      nombre: (datos.empresa && datos.empresa.nombre) || '',
      logo: datos.logo || null,
      loginBg: datos.loginBg || null
    });
  } catch {
    res.json({ nombre: '', logo: null, loginBg: null });
  }
});

// ---------- API Portal Público Rápido (Crear ticket web sin login si se habilita o consulta) ----------
app.post('/api/portal/tickets', rateLimit(15, 15 * 60 * 1000), async (req, res) => {
  try {
    const { nombre, correo, asunto, descripcion, categoria, prioridad } = req.body || {};
    if (!nombre || !correo || !asunto || !descripcion) {
      return res.status(400).json({ error: 'Completa nombre, correo, asunto y descripción.' });
    }
    const datos = await getEstadoDB();
    const id = crypto.randomBytes(16).toString('hex');
    const catFinal = categoria || detectarCategoria(asunto, descripcion, datos.categorias);

    const nuevo = {
      id,
      asunto: String(asunto).trim(),
      descripcion: String(descripcion).trim(),
      categoria: catFinal,
      prioridad: ['Baja', 'Media', 'Alta', 'Crítica'].includes(prioridad) ? prioridad : 'Media',
      estado: 'Abierto',
      solicitante_nombre: String(nombre).trim(),
      solicitante_correo: String(correo).trim().toLowerCase(),
      origen: 'Portal Web',
      creado_en: new Date().toISOString(),
      actualizado_en: new Date().toISOString(),
      mensajes: [{
        autor: String(nombre).trim(),
        rol: 'solicitante',
        texto: String(descripcion).trim(),
        fecha: new Date().toISOString()
      }]
    };

    const { data, error } = await supabase.from('helpdesk_tickets').insert(nuevo).select().single();
    if (error) throw error;

    await enviarCorreo({
      to: data.solicitante_correo,
      toName: data.solicitante_nombre,
      subject: `[#TKT-${data.numero}] Ticket recibido: ${data.asunto}`,
      html: `
        <p>Hola <strong>${esc(data.solicitante_nombre)}</strong>,</p>
        <p>Tu requerimiento ha sido registrado en la Mesa de Servicio TI con el número <strong>#TKT-${data.numero}</strong>.</p>
        <p><strong>Asunto:</strong> ${esc(data.asunto)}<br><strong>Categoría:</strong> ${esc(data.categoria)}<br><strong>Prioridad:</strong> ${esc(data.prioridad)}</p>
        <p style="color:#6b7280;font-size:13px">Para agregar comentarios, responde directamente a este correo manteniendo <strong>[#TKT-${data.numero}]</strong> en el asunto.</p>
      `
    }).catch(() => {});

    res.json({ ok: true, numero: data.numero, id: data.id });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ---------- WEBHOOK CORREO ENTRANTE -> TICKET AUTOMÁTICO ----------
// Compatible con Brevo Inbound Parse, Mailgun, Postmark o Cloudflare Email Worker
app.post('/api/webhooks/email', async (req, res) => {
  try {
    const keyHeader = req.headers['x-webhook-key'] || req.query.key || '';
    if (INBOUND_WEBHOOK_KEY && keyHeader !== INBOUND_WEBHOOK_KEY) {
      return res.status(401).json({ error: 'Webhook key inválida' });
    }

    const body = req.body || {};
    // Soporta formato Brevo Inbound (`items[0]`) y formatos planos (`from`, `subject`, `text`)
    const item = Array.isArray(body.items) && body.items[0] ? body.items[0] : body;

    const fromObj = item.From || item.from || {};
    const remitenteCorreo = (
      typeof fromObj === 'string'
        ? (fromObj.match(/<([^>]+)>/)?.[1] || fromObj)
        : (fromObj.Address || fromObj.address || item.sender || '')
    ).trim().toLowerCase();

    const remitenteNombre = (
      typeof fromObj === 'string'
        ? (fromObj.split('<')[0].replace(/"/g, '').trim() || remitenteCorreo)
        : (fromObj.Name || fromObj.name || remitenteCorreo)
    ).trim();

    const asuntoRaw = String(item.Subject || item.subject || 'Solicitud sin asunto').trim();
    const textoRaw = String(
      item.RawTextBody || item.TextBody || item.text || item['body-plain'] || item.html || ''
    ).trim();

    if (!remitenteCorreo || !remitenteCorreo.includes('@')) {
      return res.status(400).json({ error: 'Remitente no detectado en el payload' });
    }

    // Evitar bucles con correos enviados por el propio sistema
    if (MAIL_FROM && remitenteCorreo === MAIL_FROM.toLowerCase()) {
      return res.json({ ok: true, ignorado: 'Correo propio del sistema' });
    }

    // Verificar si es respuesta a un ticket existente [#TKT-123]
    const matchTicket = asuntoRaw.match(/\[#TKT-(\d+)\]/i);
    if (matchTicket) {
      const num = Number(matchTicket[1]);
      const { data: existente } = await supabase
        .from('helpdesk_tickets')
        .select('*')
        .eq('numero', num)
        .single();

      if (existente) {
        const mensajes = Array.isArray(existente.mensajes) ? existente.mensajes : [];
        mensajes.push({
          autor: remitenteNombre,
          rol: 'solicitante',
          texto: textoRaw || '(Respuesta vacía por correo)',
          fecha: new Date().toISOString(),
          via: 'Correo'
        });

        await supabase.from('helpdesk_tickets').update({
          mensajes,
          estado: existente.estado === 'Cerrado' ? 'Abierto' : existente.estado,
          actualizado_en: new Date().toISOString()
        }).eq('id', existente.id);

        return res.json({ ok: true, accion: 'respuesta_agregada', ticket: num });
      }
    }

    // Crear nuevo ticket a partir del correo
    const datos = await getEstadoDB();
    const categoria = detectarCategoria(asuntoRaw, textoRaw, datos.categorias);
    const id = crypto.randomBytes(16).toString('hex');

    const nuevoTicket = {
      id,
      asunto: asuntoRaw,
      descripcion: textoRaw || '(Sin contenido de texto)',
      categoria,
      prioridad: /urgente|ca[ií]do|cr[ií]tico|bloqueado/i.test(`${asuntoRaw} ${textoRaw}`) ? 'Alta' : 'Media',
      estado: 'Abierto',
      solicitante_nombre: remitenteNombre,
      solicitante_correo: remitenteCorreo,
      origen: 'Correo Electrónico',
      creado_en: new Date().toISOString(),
      actualizado_en: new Date().toISOString(),
      mensajes: [{
        autor: remitenteNombre,
        rol: 'solicitante',
        texto: textoRaw || '(Sin contenido de texto)',
        fecha: new Date().toISOString(),
        via: 'Correo'
      }]
    };

    const { data: creado, error } = await supabase
      .from('helpdesk_tickets')
      .insert(nuevoTicket)
      .select()
      .single();

    if (error) throw error;

    // Auto-confirmación al usuario
    await enviarCorreo({
      to: creado.solicitante_correo,
      toName: creado.solicitante_nombre,
      subject: `Re: ${creado.asunto} [#TKT-${creado.numero}]`,
      html: `
        <p>Hola <strong>${esc(creado.solicitante_nombre)}</strong>,</p>
        <p>Hemos recibido tu correo y se generó automáticamente el ticket <strong>#TKT-${creado.numero}</strong>.</p>
        <p><strong>Categoría detectada:</strong> ${esc(creado.categoria)}<br><strong>Prioridad:</strong> ${esc(creado.prioridad)}</p>
        <p>Un especialista de TI te responderá a la brevedad. Si deseas añadir más detalles, responde a este correo conservando <strong>[#TKT-${creado.numero}]</strong> en el asunto.</p>
      `
    }).catch(() => {});

    res.json({ ok: true, accion: 'ticket_creado', numero: creado.numero, id: creado.id });
  } catch (e) {
    console.error('Error webhook email:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ---------- Autenticación y Usuarios / Agentes ----------
app.post('/api/login', rateLimit(12, 15 * 60 * 1000), async (req, res) => {
  try {
    const { user, pass } = req.body || {};
    if (!user || !pass) return res.status(400).json({ error: 'Ingresa usuario y contraseña' });

    const datos = await getEstadoDB();
    const encontrado = (datos.usuarios || []).find((u) => u.user === String(user).trim());

    if (!encontrado || !verifyPassword(pass, encontrado.passHash || encontrado.pass)) {
      return res.status(401).json({ error: 'Usuario o contraseña incorrectos' });
    }

    const token = firmarToken({
      user: encontrado.user,
      nombre: encontrado.nombre,
      correo: encontrado.correo || '',
      rol: encontrado.rol,
      exp: Date.now() + 12 * 60 * 60 * 1000
    });

    res.json({
      token,
      user: { user: encontrado.user, nombre: encontrado.nombre, correo: encontrado.correo || '', rol: encontrado.rol }
    });
  } catch (e) {
    res.status(500).json({ error: 'Error al iniciar sesión' });
  }
});

app.get('/api/estado', requireAuth, async (req, res) => {
  try {
    const datos = await getEstadoDB();
    res.json(sanitizarEstadoCliente(datos, req.user.rol === 'admin'));
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.put('/api/estado', requireAuth, requireAdminRole, async (req, res) => {
  try {
    const incoming = req.body || {};
    const actual = await getEstadoDB();

    if (incoming.empresa) actual.empresa = incoming.empresa;
    if ('logo' in incoming) actual.logo = incoming.logo;
    if ('loginBg' in incoming) actual.loginBg = incoming.loginBg;
    if (Array.isArray(incoming.categorias)) actual.categorias = incoming.categorias;

    if (incoming.integraciones) {
      const prevSecret = actual.integraciones?.spClientSecret || '';
      actual.integraciones = {
        ...actual.integraciones,
        ...incoming.integraciones,
        spClientSecret: incoming.integraciones.spClientSecret
          ? incoming.integraciones.spClientSecret
          : prevSecret
      };
      delete actual.integraciones.spClientSecretMask;
    }

    await saveEstadoDB(actual);
    res.json({ ok: true, estado: sanitizarEstadoCliente(actual, true) });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios', requireAuth, requireAdminRole, async (req, res) => {
  try {
    const { user, nombre, correo, pass, rol } = req.body || {};
    const cleanUser = String(user || '').trim();
    if (!cleanUser || !nombre || !pass || String(pass).length < 8) {
      return res.status(400).json({ error: 'Completa usuario, nombre y contraseña (mín. 8 caracteres)' });
    }
    const datos = await getEstadoDB();
    if (datos.usuarios.some((x) => x.user === cleanUser)) {
      return res.status(400).json({ error: 'El usuario ya existe' });
    }
    datos.usuarios.push({
      user: cleanUser,
      nombre: String(nombre).trim(),
      correo: String(correo || '').trim(),
      rol: ['admin', 'agente', 'usuario'].includes(rol) ? rol : 'agente',
      passHash: hashPassword(pass)
    });
    await saveEstadoDB(datos);
    res.json({ ok: true, usuarios: sanitizarEstadoCliente(datos, true).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios/cambiar-clave', requireAuth, async (req, res) => {
  try {
    const { actual, nueva } = req.body || {};
    if (!actual || !nueva || String(nueva).length < 8) {
      return res.status(400).json({ error: 'La nueva contraseña debe tener al menos 8 caracteres' });
    }
    const datos = await getEstadoDB();
    const u = datos.usuarios.find((x) => x.user === req.user.user);
    if (!u || !verifyPassword(actual, u.passHash || u.pass)) {
      return res.status(401).json({ error: 'Contraseña actual incorrecta' });
    }
    u.passHash = hashPassword(nueva);
    await saveEstadoDB(datos);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/usuarios/:target/reset', requireAuth, requireAdminRole, async (req, res) => {
  try {
    const { nueva } = req.body || {};
    if (!nueva || String(nueva).length < 8) {
      return res.status(400).json({ error: 'Mínimo 8 caracteres' });
    }
    const datos = await getEstadoDB();
    const u = datos.usuarios.find((x) => x.user === req.params.target);
    if (!u) return res.status(404).json({ error: 'Usuario no encontrado' });
    u.passHash = hashPassword(nueva);
    await saveEstadoDB(datos);
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/usuarios/:target', requireAuth, requireAdminRole, async (req, res) => {
  try {
    if (req.params.target === req.user.user) {
      return res.status(400).json({ error: 'No puedes eliminar tu propio usuario' });
    }
    const datos = await getEstadoDB();
    datos.usuarios = datos.usuarios.filter((x) => x.user !== req.params.target);
    await saveEstadoDB(datos);
    res.json({ ok: true, usuarios: sanitizarEstadoCliente(datos, true).usuarios });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ---------- API TICKETS ----------
app.get('/api/tickets', requireAuth, async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('helpdesk_tickets')
      .select('*')
      .order('creado_en', { ascending: false });
    if (error) throw error;
    res.json(data || []);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/tickets', requireAuth, async (req, res) => {
  try {
    const { solicitante_nombre, solicitante_correo, asunto, descripcion, categoria, prioridad, agente_user } = req.body || {};
    if (!solicitante_nombre || !solicitante_correo || !asunto) {
      return res.status(400).json({ error: 'Completa solicitante, correo y asunto' });
    }
    const datos = await getEstadoDB();
    const agenteObj = (datos.usuarios || []).find((u) => u.user === agente_user);
    const id = crypto.randomBytes(16).toString('hex');

    const nuevo = {
      id,
      asunto: String(asunto).trim(),
      descripcion: String(descripcion || '').trim(),
      categoria: categoria || datos.categorias[0] || 'Soporte General',
      prioridad: prioridad || 'Media',
      estado: 'Abierto',
      solicitante_nombre: String(solicitante_nombre).trim(),
      solicitante_correo: String(solicitante_correo).trim().toLowerCase(),
      agente_user: agenteObj ? agenteObj.user : null,
      agente_nombre: agenteObj ? agenteObj.nombre : null,
      origen: 'Manual TI',
      creado_en: new Date().toISOString(),
      actualizado_en: new Date().toISOString(),
      mensajes: [{
        autor: String(solicitante_nombre).trim(),
        rol: 'solicitante',
        texto: String(descripcion || asunto).trim(),
        fecha: new Date().toISOString()
      }]
    };

    const { data, error } = await supabase.from('helpdesk_tickets').insert(nuevo).select().single();
    if (error) throw error;

    await enviarCorreo({
      to: data.solicitante_correo,
      toName: data.solicitante_nombre,
      subject: `[#TKT-${data.numero}] Ticket creado: ${data.asunto}`,
      html: `
        <p>Hola <strong>${esc(data.solicitante_nombre)}</strong>,</p>
        <p>Se ha creado el ticket <strong>#TKT-${data.numero}</strong> en la Mesa de Servicio TI.</p>
        <p><strong>Asunto:</strong> ${esc(data.asunto)}<br><strong>Categoría:</strong> ${esc(data.categoria)}<br><strong>Agente asignado:</strong> ${esc(data.agente_nombre || 'Por asignar')}</p>
      `
    }).catch(() => {});

    res.json(data);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Responder ticket directo desde la mesa y enviar correo al usuario
app.post('/api/tickets/:id/responder', requireAuth, async (req, res) => {
  try {
    const { texto, nuevo_estado, enviar_email, nota_interna } = req.body || {};
    if (!texto || !String(texto).trim()) {
      return res.status(400).json({ error: 'Escribe una respuesta' });
    }

    const { data: ticket, error } = await supabase
      .from('helpdesk_tickets')
      .select('*')
      .eq('id', req.params.id)
      .single();

    if (error || !ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const mensajes = Array.isArray(ticket.mensajes) ? ticket.mensajes : [];
    mensajes.push({
      autor: req.user.nombre || req.user.user,
      rol: nota_interna ? 'nota_interna' : 'agente',
      texto: String(texto).trim(),
      fecha: new Date().toISOString(),
      correo_enviado: Boolean(enviar_email && !nota_interna)
    });

    const estadoFinal = nuevo_estado || ticket.estado;
    const resueltoEn = (estadoFinal === 'Resuelto' || estadoFinal === 'Cerrado')
      ? (ticket.resuelto_en || new Date().toISOString())
      : null;

    const updates = {
      mensajes,
      estado: estadoFinal,
      resuelto_en: resueltoEn,
      actualizado_en: new Date().toISOString(),
      agente_user: ticket.agente_user || req.user.user,
      agente_nombre: ticket.agente_nombre || req.user.nombre
    };

    const { data: actualizado, error: updErr } = await supabase
      .from('helpdesk_tickets')
      .update(updates)
      .eq('id', ticket.id)
      .select()
      .single();

    if (updErr) throw updErr;

    let mailEnviado = false;
    let mailError = null;
    if (enviar_email && !nota_interna) {
      try {
        mailEnviado = await enviarCorreo({
          to: ticket.solicitante_correo,
          toName: ticket.solicitante_nombre,
          subject: `Re: ${ticket.asunto} [#TKT-${ticket.numero}]`,
          html: `
            <p>Hola <strong>${esc(ticket.solicitante_nombre)}</strong>,</p>
            <p>El especialista <strong>${esc(req.user.nombre || req.user.user)}</strong> ha respondido a tu ticket <strong>#TKT-${ticket.numero}</strong>:</p>
            <blockquote style="border-left:4px solid #2f4a6d;padding:10px 14px;background:#f4f5f7;margin:14px 0;white-space:pre-line">${esc(texto)}</blockquote>
            <p><strong>Estado actual del ticket:</strong> ${esc(estadoFinal)}</p>
            <p style="color:#6b7280;font-size:12px">Responde a este correo manteniendo [#TKT-${ticket.numero}] en el asunto si necesitas continuar la conversación.</p>
          `
        });
      } catch (err) {
        mailError = err.message;
      }
    }

    res.json({ ok: true, ticket: actualizado, mailEnviado, mailError });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Actualizar asignación, estado, prioridad o categoría
app.patch('/api/tickets/:id', requireAuth, async (req, res) => {
  try {
    const { estado, prioridad, categoria, agente_user } = req.body || {};
    const { data: ticket, error } = await supabase
      .from('helpdesk_tickets')
      .select('*')
      .eq('id', req.params.id)
      .single();
    if (error || !ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const updates = { actualizado_en: new Date().toISOString() };
    if (estado) {
      updates.estado = estado;
      updates.resuelto_en = (estado === 'Resuelto' || estado === 'Cerrado')
        ? (ticket.resuelto_en || new Date().toISOString())
        : null;
    }
    if (prioridad) updates.prioridad = prioridad;
    if (categoria) updates.categoria = categoria;
    if (agente_user !== undefined) {
      if (!agente_user) {
        updates.agente_user = null;
        updates.agente_nombre = null;
      } else {
        const datos = await getEstadoDB();
        const ag = datos.usuarios.find((u) => u.user === agente_user);
        updates.agente_user = ag ? ag.user : agente_user;
        updates.agente_nombre = ag ? ag.nombre : agente_user;
      }
    }

    const { data: actualizado, error: updErr } = await supabase
      .from('helpdesk_tickets')
      .update(updates)
      .eq('id', ticket.id)
      .select()
      .single();
    if (updErr) throw updErr;

    res.json(actualizado);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// Sincronizar ticket individual o todos con SharePoint / Drive
app.post('/api/tickets/:id/sync-cloud', requireAuth, async (req, res) => {
  try {
    const { data: ticket, error } = await supabase
      .from('helpdesk_tickets')
      .select('*')
      .eq('id', req.params.id)
      .single();
    if (error || !ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

    const datos = await getEstadoDB();
    const syncInfo = await sincronizarTicketCloud(ticket, datos);

    const { data: actualizado } = await supabase
      .from('helpdesk_tickets')
      .update({ cloud_sync: syncInfo })
      .eq('id', ticket.id)
      .select()
      .single();

    res.json({ ok: true, syncInfo, ticket: actualizado });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.delete('/api/tickets/:id', requireAuth, requireAdminRole, async (req, res) => {
  try {
    const { error } = await supabase.from('helpdesk_tickets').delete().eq('id', req.params.id);
    if (error) throw error;
    res.json({ ok: true });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Mesa de Servicio TI corriendo en el puerto ${PORT}`));