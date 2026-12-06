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
