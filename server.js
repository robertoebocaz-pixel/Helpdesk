require('dotenv').config();
const express = require('express');
const cors = require('cors');
const path = require('path');
const cron = require('node-cron');
const nodemailer = require('nodemailer');
const { createClient } = require('@supabase/supabase-js');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname)));

// ==========================================
// CONEXIÓN A SUPABASE
// ==========================================
const supabaseUrl = process.env.SUPABASE_URL;
const supabaseKey = process.env.SUPABASE_SERVICE_ROLE_KEY || process.env.SUPABASE_ANON_KEY;
const supabase = createClient(supabaseUrl, supabaseKey);

// ==========================================
// CONFIGURACIÓN DE CORREO (Gmail / Outlook)
// ==========================================
const transporter = nodemailer.createTransport({
  host: process.env.SMTP_HOST || 'smtp.office365.com',
  port: Number(process.env.SMTP_PORT || 587),
  secure: process.env.SMTP_SECURE === 'true',
  auth: {
    user: process.env.SMTP_USER,
    pass: process.env.SMTP_PASS
  }
});

// ==========================================
// MÓDULO: SUPPORT WRAPPED
// ==========================================
function calculateWrappedStats(tickets, periodLabel) {
  const totalTickets = tickets.length;
  const closedTickets = tickets.filter(t =>
    ['cerrado', 'resuelto', 'closed', 'resolved'].includes((t.status || '').toLowerCase())
  );

  const byArea = {};
  const byAgent = {};
  const byRequester = {};
  const byDay = {};
  const byHour = {};

  tickets.forEach(t => {
    const area = t.area || 'Soporte General';
    byArea[area] = (byArea[area] || 0) + 1;

    if (t.assigned_agent) {
      byAgent[t.assigned_agent] = (byAgent[t.assigned_agent] || 0) + 1;
    }

    const req = t.requester_name || t.requester_email || 'Anónimo';
    byRequester[req] = (byRequester[req] || 0) + 1;

    const d = new Date(t.created_at);
    const dayName = d.toLocaleDateString('es-CL', { weekday: 'long' });
    byDay[dayName] = (byDay[dayName] || 0) + 1;

    const hour = d.getHours();
    byHour[hour] = (byHour[hour] || 0) + 1;
  });

  const getTop = (obj) => {
    const entries = Object.entries(obj).sort((a, b) => b[1] - a[1]);
    return entries.length ? { name: entries[0][0], count: entries[0][1] } : { name: 'N/A', count: 0 };
  };

  const topArea = getTop(byArea);
  const mvpAgent = getTop(byAgent);
  const vipUser = getTop(byRequester);
  const peakDay = getTop(byDay);
  const peakHour = getTop(byHour);

  let personality = 'Equipo Todo Terreno';
  if (peakDay.name !== 'N/A' && peakDay.name.toLowerCase().includes('lunes')) {
    personality = 'Apagafuegos de Lunes';
  } else if (Number(peakHour.name) >= 14) {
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
    mvpAgent,
    vipUser,
    peakDay: peakDay.name === 'N/A' ? 'N/A' : peakDay.name.charAt(0).toUpperCase() + peakDay.name.slice(1),
    peakHour: peakHour.name === 'N/A' ? 'N/A' : `${String(peakHour.name).padStart(2, '0')}:00 hrs`,
    personality
  };
}

function buildWrappedEmailHtml(stats, companyName, companyLogoUrl, portalUrl) {
  return `
  <div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; background:#0f172a; padding:32px 16px; color:#f8fafc;">
    <div style="max-width:560px; margin:0 auto; background:#1e293b; border-radius:20px; overflow:hidden; border:1px solid #334155;">
      <div style="padding:28px 24px; text-align:center; background:linear-gradient(135deg, #2563eb 0%, #4f46e5 100%);">
        ${companyLogoUrl ? `<img src="${companyLogoUrl}" alt="Logo" style="max-height:42px; margin-bottom:12px;">` : ''}
        <div style="font-size:12px; letter-spacing:2px; text-transform:uppercase; opacity:0.85;">Support Wrapped</div>
        <h1 style="margin:6px 0 4px; font-size:26px; font-weight:800;">${stats.periodLabel}</h1>
        <p style="margin:0; font-size:14px; opacity:0.9;">Resumen de rendimiento de ${companyName}</p>
      </div>
      <div style="padding:24px;">
        <div style="display:flex; gap:12px; margin-bottom:16px;">
          <div style="flex:1; background:#0f172a; border-radius:14px; padding:16px; text-align:center;">
            <div style="font-size:32px; font-weight:800; color:#60a5fa;">${stats.totalTickets}</div>
            <div style="font-size:12px; color:#94a3b8;">Tickets recibidos</div>
          </div>
          <div style="flex:1; background:#0f172a; border-radius:14px; padding:16px; text-align:center;">
            <div style="font-size:32px; font-weight:800; color:#34d399;">${stats.resolutionRate}%</div>
            <div style="font-size:12px; color:#94a3b8;">Tasa de resolución</div>
          </div>
        </div>
        <div style="background:#0f172a; border-radius:14px; padding:16px; margin-bottom:12px;">
          <div style="font-size:12px; color:#94a3b8; text-transform:uppercase;">Personalidad del equipo</div>
          <div style="font-size:18px; font-weight:700; color:#f8fafc; margin-top:4px;">${stats.personality}</div>
          <div style="font-size:13px; color:#cbd5e1; margin-top:4px;">Día más movido: <b>${stats.peakDay}</b> · Hora peak: <b>${stats.peakHour}</b></div>
        </div>
        <table style="width:100%; border-collapse:collapse; font-size:13px; color:#e2e8f0; margin-bottom:22px;">
          <tr>
            <td style="padding:10px 0; border-bottom:1px solid #334155; color:#94a3b8;">Área más demandada</td>
            <td style="padding:10px 0; border-bottom:1px solid #334155; text-align:right; font-weight:600;">${stats.topArea.name} (${stats.topArea.count})</td>
          </tr>
          <tr>
            <td style="padding:10px 0; border-bottom:1px solid #334155; color:#94a3b8;">MVP del equipo</td>
            <td style="padding:10px 0; border-bottom:1px solid #334155; text-align:right; font-weight:600;">${stats.mvpAgent.name} (${stats.mvpAgent.count})</td>
          </tr>
          <tr>
            <td style="padding:10px 0; color:#94a3b8;">Usuario VIP</td>
            <td style="padding:10px 0; text-align:right; font-weight:600;">${stats.vipUser.name} (${stats.vipUser.count})</td>
          </tr>
        </table>
        <div style="text-align:center;">
          <a href="${portalUrl}?wrapped=1" style="display:inline-block; background:#3b82f6; color:#ffffff; text-decoration:none; padding:12px 26px; border-radius:10px; font-weight:600; font-size:14px;">
            Ver Wrapped Interactivo
          </a>
        </div>
      </div>
      <div style="padding:14px; text-align:center; font-size:11px; color:#64748b; background:#0f172a;">
        Generado automáticamente por ${companyName} · Version 1.0.2
      </div>
    </div>
  </div>`;
}

async function generateAndSendWrapped({ targetEmail, period = 'semestral', companyName, companyLogoUrl, portalUrl }) {
  const months = period === 'anual' ? 12 : 6;
  const since = new Date();
  since.setMonth(since.getMonth() - months);

  const { data: tickets, error } = await supabase
    .from('tickets')
    .select('*')
    .gte('created_at', since.toISOString());

  if (error) throw error;

  const year = new Date().getFullYear();
  const label = months === 12
    ? `Resumen Anual ${year}`
    : `Semestre ${new Date().getMonth() < 6 ? '1' : '2'} · ${year}`;

  const stats = calculateWrappedStats(tickets || [], label);
  const html = buildWrappedEmailHtml(stats, companyName || 'Mesa de Ayuda', companyLogoUrl || '', portalUrl);

  if (process.env.SMTP_USER && process.env.SMTP_PASS && targetEmail) {
    await transporter.sendMail({
      from: process.env.SMTP_USER,
      to: targetEmail,
      subject: `Tu Support Wrapped: ${label}`,
      html
    });
  }

  return stats;
}

// ==========================================
// ENDPOINTS DE TICKETS
// ==========================================
app.post('/api/portal/tickets', async (req, res) => {
  try {
    const { subject, description, requester_name, requester_email, area = 'Soporte TI' } = req.body;
    const { data, error } = await supabase
      .from('tickets')
      .insert([{ subject, description, requester_name, requester_email, area, status: 'Abierto' }])
      .select()
      .single();

    if (error) throw error;
    res.json({ ok: true, ticket: data });
  } catch (err) {
    console.error('Error al crear ticket:', err);
    res.status(500).json({ ok: false, error: err.message });
  }
});

app.get('/api/tickets/:id', async (req, res) => {
  try {
    const { data, error } = await supabase
      .from('tickets')
      .select('*')
      .eq('ticket_number', req.params.id)
      .single();

    if (error) throw error;
    res.json({ ok: true, ticket: data });
  } catch (err) {
    res.status(404).json({ ok: false, error: 'Ticket no encontrado' });
  }
});

// ==========================================
// ENDPOINTS DE CONFIGURACIÓN Y WRAPPED
// ==========================================
app.get('/api/settings', async (req, res) => {
  try {
    const { data, error } = await supabase.from('settings').select('*').eq('id', 1).single();
    if (error) throw error;
    res.json({ ok: true, settings: data });
  } catch (err) {
    res.json({ ok: true, settings: { company_name: 'Mesa de Ayuda', wrapped_enabled: true, wrapped_frequency: 'semestral', wrapped_email: '' } });
  }
});

app.post('/api/settings/wrapped', async (req, res) => {
  try {
    const { wrapped_enabled, wrapped_frequency, wrapped_email, company_name, company_logo_url } = req.body;
    const { data, error } = await supabase
      .from('settings')
      .upsert({
        id: 1,
        wrapped_enabled: Boolean(wrapped_enabled),
        wrapped_frequency: wrapped_frequency || 'semestral',
        wrapped_email: wrapped_email || '',
        company_name: company_name || 'Mesa de Ayuda',
        company_logo_url: company_logo_url || '',
        updated_at: new Date().toISOString()
      })
      .select()
      .single();

    if (error) throw error;
    res.json({ ok: true, settings: data });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

app.get('/api/wrapped', async (req, res) => {
  try {
    const months = req.query.period === 'anual' ? 12 : 6;
    const since = new Date();
    since.setMonth(since.getMonth() - months);

    const { data: tickets, error } = await supabase
      .from('tickets')
      .select('*')
      .gte('created_at', since.toISOString());

    if (error) throw error;

    const year = new Date().getFullYear();
    const label = months === 12 ? `Resumen Anual ${year}` : `Últimos 6 meses (${year})`;
    const stats = calculateWrappedStats(tickets || [], label);
    res.json({ ok: true, stats });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

app.post('/api/wrapped/send', async (req, res) => {
  try {
    const { data: settings } = await supabase.from('settings').select('*').eq('id', 1).single();
    const targetEmail = req.body.targetEmail || settings?.wrapped_email;
    const period = req.body.period || settings?.wrapped_frequency || 'semestral';
    const companyName = req.body.companyName || settings?.company_name || 'Mesa de Ayuda';
    const companyLogoUrl = req.body.companyLogoUrl || settings?.company_logo_url || '';

    if (!targetEmail) {
      return res.status(400).json({ ok: false, error: 'Debes indicar un correo de destino' });
    }

    const portalUrl = process.env.PUBLIC_URL || `${req.protocol}://${req.get('host')}`;
    const stats = await generateAndSendWrapped({ targetEmail, period, companyName, companyLogoUrl, portalUrl });

    res.json({ ok: true, message: `Wrapped enviado a ${targetEmail}`, stats });
  } catch (err) {
    console.error('Error enviando Wrapped:', err);
    res.status(500).json({ ok: false, error: err.message });
  }
});

// ==========================================
// AUTOMATIZACIÓN (CRON INTERNO)
// Se ejecuta el día 1 de Enero y 1 de Julio a las 09:00 hrs
// ==========================================
cron.schedule('0 9 1 1,7 *', async () => {
  try {
    console.log('[Wrapped Cron] Verificando envío automático...');
    const { data: settings } = await supabase.from('settings').select('*').eq('id', 1).single();
    if (!settings || !settings.wrapped_enabled || !settings.wrapped_email) return;

    const currentMonth = new Date().getMonth() + 1; // 1 = Enero, 7 = Julio
    if (settings.wrapped_frequency === 'anual' && currentMonth !== 1) return;

    const portalUrl = process.env.PUBLIC_URL || `http://localhost:${PORT}`;
    await generateAndSendWrapped({
      targetEmail: settings.wrapped_email,
      period: settings.wrapped_frequency,
      companyName: settings.company_name,
      companyLogoUrl: settings.company_logo_url,
      portalUrl
    });
    console.log(`[Wrapped Cron] Enviado exitosamente a ${settings.wrapped_email}`);
  } catch (err) {
    console.error('[Wrapped Cron] Error:', err);
  }
}, {
  timezone: 'America/Santiago'
});

app.listen(PORT, () => {
  console.log(`Mesa de Ayuda v1.0.2 corriendo en puerto ${PORT}`);
});
