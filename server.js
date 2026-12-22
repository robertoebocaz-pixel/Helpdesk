app.post('/api/portal/tickets', async (req, res) => {
  try {
    const { nombre, correo, area, asunto, descripcion } = req.body || {};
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
      categoria: (estado.categorias && estado.categorias[0]) || 'Soporte General',
      prioridad: 'Media',
      origen: 'Portal Web'
    });

    // Enviar correo de confirmación al solicitante (si el correo está configurado)
    let mailError = null;
    try {
      const fromEmail = areaObj?.mailOut || areaObj?.correo || runtimeConfig.mailFrom || undefined;
      await sendMail({
        to: correo,
        subject: `[#TKT-${ticket.numero}] Solicitud recibida: ${asunto}`,
        text: `Hola ${nombre},\n\nHemos recibido tu solicitud en ${areaNombre}.\nN° de Ticket: #TKT-${ticket.numero}\nAsunto: ${asunto}\n\nPuedes hacer seguimiento en el portal con tu número de ticket y correo.`,
        html: `<p>Hola <strong>${nombre}</strong>,</p><p>Hemos recibido tu solicitud en <strong>${areaNombre}</strong>.</p><p><strong>N° de Ticket:</strong> #TKT-${ticket.numero}<br><strong>Asunto:</strong> ${asunto}</p><p>Puedes revisar el estado y chatear con un agente desde el portal web.</p>`,
        fromEmail
      });

      // Opcional: notificar también al correo del área si está configurado
      const correoArea = areaObj?.mailIn || areaObj?.correo || runtimeConfig.mailFrom;
      if (correoArea && correoArea.toLowerCase() !== correo.toLowerCase()) {
        await sendMail({
          to: correoArea,
          subject: `[#TKT-${ticket.numero}] Nuevo ticket web: ${asunto}`,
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

