/**
 * Google Apps Script — Base de Datos y Respaldo en Google Drive para Mesa de Servicio TI
 * 1. Crea una Hoja de Cálculo de Google (Google Sheets).
 * 2. Ve a Extensiones -> Apps Script, pega este código y guarda.
 * 3. Haz clic en Implementar -> Nueva implementación -> Tipo: Aplicación web.
 *    - Ejecutar como: Yo
 *    - Quién tiene acceso: Cualquier usuario
 * 4. Copia la URL /exec generada y pégala en Configuración -> Motor de Base de Datos -> Google Drive.
 */

const SECRET_KEY = ''; // Opcional: debe coincidir con DRIVE_DB_SECRET si lo configuras

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (SECRET_KEY && req.secret !== SECRET_KEY) {
      return jsonOut({ error: 'Clave secreta inválida en Apps Script' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = req.action;

    if (action === 'ping') {
      ensureSheets(ss);
      return jsonOut({ ok: true, message: 'Conexión exitosa con Google Sheets (' + ss.getName() + ')' });
    }

    if (action === 'getConfig') {
      const { cfgSheet } = ensureSheets(ss);
      const val = cfgSheet.getRange('B2').getValue();
      return jsonOut({ data: val ? JSON.parse(val) : null });
    }

    if (action === 'saveConfig') {
      const { cfgSheet } = ensureSheets(ss);
      cfgSheet.getRange('A2:C2').setValues([[1, JSON.stringify(req.data || {}), new Date().toISOString()]]);
      return jsonOut({ ok: true });
    }

    if (action === 'listTickets') {
      const { tktSheet } = ensureSheets(ss);
      return jsonOut({ tickets: readAllTickets(tktSheet) });
    }

    if (action === 'createTicket') {
      const { tktSheet } = ensureSheets(ss);
      const p = req.payload || {};
      const existing = readAllTickets(tktSheet);
      const maxNum = existing.reduce((m, t) => Math.max(m, Number(t.numero) || 0), 100);
      const nextNum = maxNum + 1;
      const id = Utilities.getUuid();

      const row = [
        id,
        nextNum,
        p.asunto || '',
        p.descripcion || '',
        p.categoria || 'Soporte General',
        p.prioridad || 'Media',
        p.estado || 'Abierto',
        p.solicitante_nombre || '',
        p.solicitante_correo || '',
        p.agente_user || '',
        p.agente_nombre || '',
        p.origen || 'Web',
        JSON.stringify(p.mensajes || []),
        p.cloud_sync ? JSON.stringify(p.cloud_sync) : '',
        p.creado_en || new Date().toISOString(),
        p.resuelto_en || ''
      ];
      tktSheet.appendRow(row);
      return jsonOut({ ticket: rowToTicket(row) });
    }

    if (action === 'updateTicket') {
      const { tktSheet } = ensureSheets(ss);
      const id = String(req.id);
      const u = req.updates || {};
      const lastRow = tktSheet.getLastRow();
      if (lastRow < 2) return jsonOut({ error: 'Ticket no encontrado' });

      const data = tktSheet.getRange(2, 1, lastRow - 1, 16).getValues();
      for (let i = 0; i < data.length; i++) {
        if (String(data[i][0]) === id) {
          const r = data[i];
          if (u.estado !== undefined) r[6] = u.estado;
          if (u.prioridad !== undefined) r[5] = u.prioridad;
          if (u.categoria !== undefined) r[4] = u.categoria;
          if (u.agente_user !== undefined) r[9] = u.agente_user || '';
          if (u.agente_nombre !== undefined) r[10] = u.agente_nombre || '';
          if (u.mensajes !== undefined) r[12] = JSON.stringify(u.mensajes);
          if (u.cloud_sync !== undefined) r[13] = JSON.stringify(u.cloud_sync);
          if (u.resuelto_en !== undefined) r[15] = u.resuelto_en || '';
          tktSheet.getRange(i + 2, 1, 1, 16).setValues([r]);
          return jsonOut({ ticket: rowToTicket(r) });
        }
      }
      return jsonOut({ error: 'Ticket no encontrado' });
    }

    if (action === 'deleteTicket') {
      const { tktSheet } = ensureSheets(ss);
      const id = String(req.id);
      const lastRow = tktSheet.getLastRow();
      if (lastRow >= 2) {
        const ids = tktSheet.getRange(2, 1, lastRow - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]) === id) {
            tktSheet.deleteRow(i + 2);
            break;
          }
        }
      }
      return jsonOut({ ok: true });
    }

    if (action === 'backupJson') {
      const folderName = 'Helpdesk_Tickets_Respaldo';
      const folders = DriveApp.getFoldersByName(folderName);
      const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
      folder.createFile(req.fileName || 'ticket.json', JSON.stringify(req.ticket || {}, null, 2), MimeType.PLAIN_TEXT);
      return jsonOut({ ok: true });
    }

    return jsonOut({ error: 'Acción no reconocida: ' + action });
  } catch (err) {
    return jsonOut({ error: err.message });
  }
}

function ensureSheets(ss) {
  let cfgSheet = ss.getSheetByName('helpdesk_config');
  if (!cfgSheet) {
    cfgSheet = ss.insertSheet('helpdesk_config');
    cfgSheet.getRange('A1:C1').setValues([['id', 'data_json', 'updated_at']]);
  }
  let tktSheet = ss.getSheetByName('tickets');
  if (!tktSheet) {
    tktSheet = ss.insertSheet('tickets');
    tktSheet.getRange('A1:P1').setValues([[
      'id', 'numero', 'asunto', 'descripcion', 'categoria', 'prioridad',
      'estado', 'solicitante_nombre', 'solicitante_correo', 'agente_user',
      'agente_nombre', 'origen', 'mensajes_json', 'cloud_sync_json', 'creado_en', 'resuelto_en'
    ]]);
  }
  return { cfgSheet, tktSheet };
}

function readAllTickets(tktSheet) {
  const lastRow = tktSheet.getLastRow();
  if (lastRow < 2) return [];
  const rows = tktSheet.getRange(2, 1, lastRow - 1, 16).getValues();
  return rows.map(rowToTicket);
}

function rowToTicket(r) {
  let mensajes = [];
  let cloud_sync = null;
  try { mensajes = r[12] ? JSON.parse(r[12]) : []; } catch (_) {}
  try { cloud_sync = r[13] ? JSON.parse(r[13]) : null; } catch (_) {}
  return {
    id: String(r[0]),
    numero: Number(r[1]),
    asunto: String(r[2] || ''),
    descripcion: String(r[3] || ''),
    categoria: String(r[4] || 'Soporte General'),
    prioridad: String(r[5] || 'Media'),
    estado: String(r[6] || 'Abierto'),
    solicitante_nombre: String(r[7] || ''),
    solicitante_correo: String(r[8] || ''),
    agente_user: r[9] ? String(r[9]) : null,
    agente_nombre: r[10] ? String(r[10]) : null,
    origen: String(r[11] || 'Web'),
    mensajes,
    cloud_sync,
    creado_en: r[14] ? String(r[14]) : new Date().toISOString(),
    resuelto_en: r[15] ? String(r[15]) : null
  };
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
