/*******************************************************
 * Green Móvil - Integración NPS Nómina
 *******************************************************/

const CONFIG = {
  SPREADSHEET_NAME: 'Automatizacion_Nomina',
  SHEET_NAME: 'NPS Nomina',
  TIMEZONE: 'America/Bogota',
  ALERT_TO: 'ugreenmovil@greenmovil.com.co',
  ALERT_CC: 'brayansty.rueda@greenmovil.com.co',
  LOW_SCORE_MIN: 1,
  LOW_SCORE_MAX: 5  // ← Alerta correos si calificación es del 1 al 5
};

/**
 * ¡IMPORTANTE! 
 * Ejecuta esta función manualmente desde el menú superior del editor de Apps Script (Run / Ejecutar).
 * Te pedirá aceptar los permisos de Drive, Hoja de Cálculo y Correo.
 */
function autorizarPermisos() {
  const user = Session.getActiveUser().getEmail();
  Logger.log("Permisos autorizados correctamente para el usuario: " + user);
  try {
    const ss = getSpreadsheetByName_(CONFIG.SPREADSHEET_NAME);
    Logger.log("Se encontró la hoja: " + ss.getName());
  } catch (e) {
    Logger.log("Advertencia de Hoja: " + e.message);
  }
}

function doGet() {
  try {
    const htmlTemplate = HtmlService.createTemplateFromFile('index');
    return htmlTemplate.evaluate()
      .setTitle('Green Móvil | Sistema de Reporte')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (error) {
    return HtmlService
      .createHtmlOutput(`<h2>Error al cargar la aplicación</h2><pre>${error.message}</pre>`);
  }
}

function saveNpsResponse(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); 
    
    if (!payload.cedula || !payload.member || !payload.request || !payload.score) {
      throw new Error("Datos incompletos desde el formulario.");
    }

    const ss = getSpreadsheetByName_(CONFIG.SPREADSHEET_NAME);
    const sheet = getOrCreateSheet_(ss, CONFIG.SHEET_NAME);
    ensureHeaders_(sheet);

    const timestamp = new Date();
    const formattedDate = Utilities.formatDate(timestamp, CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    const row = [
      formattedDate,
      payload.cedula,
      payload.member,
      payload.request,
      payload.otherDetail || '',
      payload.score,
      payload.comment || ''
    ];

    sheet.appendRow(row);
    let emailSent = false;

    if (Number(payload.score) >= CONFIG.LOW_SCORE_MIN && Number(payload.score) <= CONFIG.LOW_SCORE_MAX) {
      sendLowScoreAlertEmail_({
        fecha: formattedDate,
        cedula: payload.cedula,
        integrante: payload.member,
        tramite: payload.request,
        otroTramite: payload.otherDetail || '',
        puntaje: payload.score,
        comentario: payload.comment || 'Sin comentario'
      });
      emailSent = true;
    }

    return {
      success: true,
      message: 'Respuesta registrada correctamente.',
      emailSent: emailSent
    };

  } catch (error) {
    console.error('saveNpsResponse ERROR:', error);
    throw new Error(error.message || String(error));
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

// ---------------- FUNCIONES DE APOYO ---------------- //

function getSpreadsheetByName_(fileName) {
  try {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active && active.getName() === fileName) return active;
  } catch (e) {}

  const files = DriveApp.getFilesByName(fileName);
  while (files.hasNext()) {
    const file = files.next();
    if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
      return SpreadsheetApp.open(file);
    }
  }
  throw new Error(`No se encontró el archivo de Google Sheets llamado: "${fileName}"`);
}

function getOrCreateSheet_(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  return sheet;
}

function ensureHeaders_(sheet) {
  const expectedHeaders = ['Fecha', 'Cédula', 'Integrante', 'Trámite', 'Otro Trámite', 'Puntaje', 'Comentario'];
  const lastColumn = Math.max(sheet.getLastColumn(), expectedHeaders.length);
  const currentHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0] || [];
  const needsHeaders = expectedHeaders.some((header, idx) => currentHeaders[idx] !== header);

  if (sheet.getLastRow() === 0 || needsHeaders) {
    sheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
    sheet.getRange(1, 1, 1, expectedHeaders.length)
      .setFontWeight('bold')
      .setBackground('#005f54')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, expectedHeaders.length);
  }
}

function sendLowScoreAlertEmail_(data) {
  const subject = `Alerta NPS Nómina | Calificación baja (${data.puntaje}/10) | ${data.tramite}`;
  const tramiteFinal = data.tramite === 'Otro' && data.otroTramite ? `Otro - ${data.otroTramite}` : data.tramite;

  const htmlBody = `
  <div style="background:#f4f7fb; padding:24px; font-family:Arial, Helvetica, sans-serif; color:#1f2937;">
    <h2 style="color:#1f2937; margin:0; font-size:24px;">Reporte de baja calificación</h2>
    <p>Trámite: ${tramiteFinal}</p>
    <p>Puntaje: ${data.puntaje}/10</p>
    <p>Colaborador evaluado: ${data.integrante}</p>
    <p>Cédula usuario: ${data.cedula}</p>
    <p>Comentario: "${data.comentario}"</p>
  </div>`;

  MailApp.sendEmail({
    to: CONFIG.ALERT_TO,
    cc: CONFIG.ALERT_CC,
    subject: subject,
    htmlBody: htmlBody,
    name: 'Alerta Green Móvil'
  });
}
