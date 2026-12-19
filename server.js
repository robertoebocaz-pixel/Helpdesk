const nodemailer = require('nodemailer');

// Obtener configuración (sin exponer contraseñas)
app.get('/api/areas/:id/email-config', async (req, res) => {
  const { data, error } = await supabase
    .from('areas')
    .select('id, nombre, email_activo, email_proveedor, from_name, smtp_host, smtp_port, smtp_user, imap_host, imap_port, imap_user')
    .eq('id', req.params.id)
    .single();

  if (error) return res.status(500).json({ error: error.message });
  res.json(data);
});

// Guardar configuración por área
app.put('/api/areas/:id/email-config', async (req, res) => {
  const updates = { ...req.body };
  if (!updates.smtp_pass) delete updates.smtp_pass;
  if (!updates.imap_pass) delete updates.imap_pass;

  const { error } = await supabase
    .from('areas')
    .update(updates)
    .eq('id', req.params.id);

  if (error) return res.status(500).json({ error: error.message });
  res.json({ ok: true });
});

// Responder un ticket usando el correo del área correspondiente
app.post('/api/tickets/:ticketId/responder-correo', async (req, res) => {
  const { mensaje, agenteNombre, destinoEmail, asunto } = req.body;

  // 1. Obtener el area_id del ticket
  const { data: ticket, error: tErr } = await supabase
    .from('tickets')
    .select('id, area_id')
    .eq('id', req.params.ticketId)
    .single();

  if (tErr || !ticket) return res.status(404).json({ error: 'Ticket no encontrado' });

  // 2. Obtener las credenciales SMTP de esa área
  const { data: area, error: aErr } = await supabase
    .from('areas')
    .select('email_activo, from_name, smtp_host, smtp_port, smtp_user, smtp_pass')
    .eq('id', ticket.area_id)
    .single();

  if (aErr || !area || !area.email_activo) {
    return res.status(400).json({ error: 'El área no tiene correo saliente activo' });
  }

  // 3. Crear el transporter dinámico para esa área
  const transporter = nodemailer.createTransport({
    host: area.smtp_host,
    port: area.smtp_port,
    secure: area.smtp_port === 465,
    auth: {
      user: area.smtp_user,
      pass: area.smtp_pass,
    },
  });

  // 4. Enviar el correo
  await transporter.sendMail({
    from: `"${agenteNombre || area.from_name || 'Soporte'}" <${area.smtp_user}>`,
    to: destinoEmail,
    subject: `[Ticket #${ticket.id}] ${asunto || 'Respuesta a tu solicitud'}`,
    text: mensaje,
  });

  res.json({ ok: true });
});

