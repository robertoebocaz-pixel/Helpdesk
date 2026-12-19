const express = require('express');
const path = require('path');
const fs = require('fs');
const nodemailer = require('nodemailer');
const { createClient } = require('@supabase/supabase-js');

// Cargar cors si está instalado; si no, usar encabezados CORS nativos
let cors;
try {
  cors = require('cors');
} catch {
  cors = () => (req, res, next) => {
    res.header('Access-Control-Allow-Origin', '*');
    res.header('Access-Control-Allow-Methods', 'GET,POST,PUT,PATCH,DELETE,OPTIONS');
    res.header('Access-Control-Allow-Headers', 'Content-Type,Authorization');
    if (req.method === 'OPTIONS') return res.sendStatus(204);
    next();
  };
}

// 1. Inicializar Express
const app = express();
const PORT = process.env.PORT || 3000;

// 2. Middlewares
app.use(cors());
app.use(express.json({ limit: '5mb' }));
app.use(express.urlencoded({ extended: true }));

// Servir archivos estáticos desde public/ y raíz
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.static(__dirname));

// 3. Conexión a Supabase (variables de entorno en Render)
const supabaseUrl = process.env.SUPABASE_URL;
const supabaseKey = process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_KEY;

if (!supabaseUrl || !supabaseKey) {
  console.warn('Faltan SUPABASE_URL o SUPABASE_SERVICE_ROLE_KEY en las variables de entorno.');
}

const supabase = createClient(supabaseUrl || '', supabaseKey || '');

// ==========================================
// RUTA DE SALUD / ESTADO DEL SERVIDOR
// ==========================================
app.get('/api/health', async (req, res) => {
  try {
    const { error } = await supabase.from('areas').select('id').limit(1);
    if (error) throw error;
    res.json({ ok: true, status: 'Conectado a Supabase' });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ==========================================
// RUTAS DE ÁREAS Y CONFIGURACIÓN DE CORREO
// ==========================================

// Listar todas las áreas (sin exponer contraseñas)
app.get('/api/areas', async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('areas')
      .select('id, nombre, email_activo, email_proveedor, from_name, smtp_host, smtp_port, smtp_user, imap_host, imap_port, imap_user')
      .order('id', { ascending: true });

    if (error) throw error;
    res.json(data || []);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Crear una nueva área
app.post('/api/areas', async (req, res) => {
  try {
    const { nombre } = req.body;
    if (!nombre || !nombre.trim()) {
      return res.status(400).json({ error: 'El nombre del área es obligatorio' });
    }

    const { data, error } = await supabase
      .from('areas')
      .insert([{ nombre: nombre.trim() }])
      .select()
      .single();

    if (error) throw error;
    res.status(201).json(data);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Obtener configuración de correo de un área específica (sin devolver contraseñas)
app.get('/api/areas/:id/email-config', async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('areas')
      .select('id, nombre, email_activo, email_proveedor, from_name, smtp_host, smtp_port, smtp_user, imap_host, imap_port, imap_user')
      .eq('id', req.params.id)
      .single();

    if (error) throw error;
    res.json(data);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Guardar/actualizar configuración de correo de un área específica
app.put('/api/areas/:id/email-config', async (req, res) => {
  try {
    const {
      email_activo,
      email_proveedor,
      from_name,
      smtp_host,
      smtp_port,
      smtp_user,
      smtp_pass,
      imap_host,
      imap_port,
      imap_user,
      imap_pass,
    } = req.body;

    const updates = {
      email_activo: Boolean(email_activo),
      email_proveedor: email_proveedor || 'gmail',
      from_name: from_name || null,
      smtp_host: smtp_host || null,
      smtp_port: smtp_port ? Number(smtp_port) : 587,
      smtp_user: smtp_user || null,
      imap_host: imap_host || null,
      imap_port: imap_port ? Number(imap_port) : 993,
      imap_user: imap_user || null,
    };

    // Solo sobrescribir contraseñas si el usuario escribió una nueva
    if (smtp_pass && smtp_pass.trim() !== '') {
      updates.smtp_pass = smtp_pass.trim();
    }
    if (imap_pass && imap_pass.trim() !== '') {
      updates.imap_pass = imap_pass.trim();
    }

    const { error } = await supabase
      .from('areas')
      .update(updates)
      .eq('id', req.params.id);

    if (error) throw error;
    res.json({ ok: true, message: 'Configuración de correo guardada correctamente.' });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// ==========================================
// RESPONDER TICKET POR CORREO DEL ÁREA
// ==========================================
app.post('/api/tickets/:ticketId/responder-correo', async (req, res) => {
  try {
    const { mensaje, agenteNombre, destinoEmail, asunto, areaId } = req.body;

    if (!mensaje || !destinoEmail) {
      return res.status(400).json({ error: 'Faltan mensaje o correo de destino.' });
    }

    let resolvedAreaId = areaId;
    if (!resolvedAreaId) {
      const { data: ticket, error: tErr } = await supabase
        .from('tickets')
        .select('id, area_id')
        .eq('id', req.params.ticketId)
        .single();

      if (tErr || !ticket) {
        return res.status(404).json({ error: 'Ticket no encontrado.' });
      }
      resolvedAreaId = ticket.area_id;
    }

    const { data: area, error: aErr } = await supabase
      .from('areas')
      .select('email_activo, from_name, smtp_host, smtp_port, smtp_user, smtp_pass')
      .eq('id', resolvedAreaId)
      .single();

    if (aErr || !area || !area.email_activo) {
      return res.status(400).json({ error: 'El área seleccionada no tiene el correo saliente activado.' });
    }

    if (!area.smtp_host || !area.smtp_user || !area.smtp_pass) {
      return res.status(400).json({ error: 'Faltan datos SMTP (host, usuario o contraseña de aplicación) en esta área.' });
    }

    const port = Number(area.smtp_port) || 587;
    const transporter = nodemailer.createTransport({
      host: area.smtp_host,
      port,
      secure: port === 465,
      auth: {
        user: area.smtp_user,
        pass: area.smtp_pass,
      },
    });

    const displayName = agenteNombre
      ? `${agenteNombre} - ${area.from_name || 'Soporte'}`
      : (area.from_name || 'Soporte');

    const info = await transporter.sendMail({
      from: `"${displayName}" <${area.smtp_user}>`,
      to: destinoEmail,
      subject: `[Ticket #${req.params.ticketId}] ${asunto || 'Respuesta a tu solicitud'}`,
      text: mensaje,
    });

    res.json({ ok: true, messageId: info.messageId });
  } catch (err) {
    console.error('Error al enviar correo:', err);
    res.status(500).json({ error: err.message });
  }
});

// ==========================================
// RUTA PRINCIPAL (FRONTEND)
// ==========================================
app.get('/', (req, res) => {
  const publicIndex = path.join(__dirname, 'public', 'index.html');
  const rootIndex = path.join(__dirname, 'index.html');
  if (fs.existsSync(publicIndex)) return res.sendFile(publicIndex);
  return res.sendFile(rootIndex);
});

// 4. Iniciar servidor
app.listen(PORT, () => {
  console.log(`Servidor ejecutándose en el puerto ${PORT}`);
});
