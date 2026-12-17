/**
 * AGILIZADOR CIERRES CAFAM – Aplicación web de Google Apps Script
 * Edduar Herrera · Operación Cafam (Quick)
 *
 * Sirve el tablero (archivo Index.html) y hace por él lo que antes hacía Claude:
 *  - Guarda marcas y pendientes en un archivo de tu Google Drive.
 *  - Lee las hojas de Google Sheets para los exportables.
 *  - Crea, mueve y borra los recordatorios en tu Google Calendar.
 *  - Guarda una copia de cada Excel exportado en una carpeta de tu Drive.
 *
 * Implementar como: Aplicación web · Ejecutar como: Yo · Acceso: Solo yo.
 */

var NOMBRE_ESTADO = 'Agilizador Cierres Cafam - estado (no borrar).json';
var NOMBRE_CARPETA = 'Agilizador Cierres Cafam - Exportes';
var OFFSET = '-05:00'; // Hora de Colombia

/* ---------- Página ---------- */
/* El tablero se trae de GitHub: así Claude puede subir los cambios sin que pegues nada.
   Si GitHub falla, se usa la copia de Index.html guardada aquí. */
var URL_INDEX = 'https://raw.githubusercontent.com/LiderAcc/AGILIZADOR-CIERRES-CAFAM/main/google-apps-script/Index.html';

function indexHtml_() {
  try {
    var r = UrlFetchApp.fetch(URL_INDEX + '?v=' + Date.now(), { muteHttpExceptions: true });
    if (r.getResponseCode() === 200) {
      var t = r.getContentText('UTF-8');
      if (t.indexOf('id="st"') > -1 && t.indexOf('google.script.run') > -1) return t;
    }
  } catch (e) {}
  return HtmlService.createHtmlOutputFromFile('Index').getContent();
}

function doGet() {
  var html = indexHtml_();
  var estado = leerEstado_();
  if (estado) {
    var seguro = estado.replace(/</g, '\\u003c');
    html = html.replace(/(<script type="application\/json" id="st">)[\s\S]*?(<\/script>)/, function (_, a, b) { return a + seguro + b; });
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Agilizador Cierres Cafam')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* ---------- Estado (marcas y pendientes) ---------- */
function archivoEstado_() {
  var props = PropertiesService.getUserProperties();
  var id = props.getProperty('ESTADO_ID');
  if (id) { try { return DriveApp.getFileById(id); } catch (e) {} }
  var it = DriveApp.getFilesByName(NOMBRE_ESTADO);
  if (it.hasNext()) { var f = it.next(); props.setProperty('ESTADO_ID', f.getId()); return f; }
  return null;
}
function leerEstado_() {
  var f = archivoEstado_();
  return f ? f.getBlob().getDataAsString('UTF-8') : null;
}
function guardarEstado(json) {
  JSON.parse(json); // valida antes de guardar
  var lock = LockService.getUserLock(); lock.waitLock(20000);
  try {
    var f = archivoEstado_();
    if (f) f.setContent(json);
    else {
      f = DriveApp.createFile(NOMBRE_ESTADO, json, MimeType.PLAIN_TEXT);
      PropertiesService.getUserProperties().setProperty('ESTADO_ID', f.getId());
    }
    return new Date().toISOString();
  } finally { lock.releaseLock(); }
}

/* ---------- Leer hojas (como el conector de Google Sheets) ---------- */
function leerRango(spreadsheetId, a1) {
  var m = String(a1).match(/^'?(.*?)'?!([A-Z]+)(\d+):([A-Z]+)(\d*)$/);
  if (!m) throw new Error('Rango no válido: ' + a1);
  var hoja = SpreadsheetApp.openById(spreadsheetId).getSheetByName(m[1]);
  if (!hoja) throw new Error('No existe la hoja ' + m[1]);
  var ini = Number(m[3]), fin = m[5] ? Number(m[5]) : hoja.getLastRow();
  if (fin < ini) return [];
  var vals = hoja.getRange(m[2] + ini + ':' + m[4] + fin).getDisplayValues();
  while (vals.length && vals[vals.length - 1].join('') === '') vals.pop();
  return vals;
}

/* ---------- Google Calendar ---------- */
function evento_(id) {
  var cal = CalendarApp.getDefaultCalendar();
  return cal.getEventById(id) || (id.indexOf('@') < 0 ? cal.getEventById(id + '@google.com') : null);
}
function aplicar_(ev, b) {
  if (b.summary) ev.setTitle(b.summary);
  if (b.description != null) ev.setDescription(b.description);
  if (b.startTime && b.endTime) ev.setTime(new Date(b.startTime + OFFSET), new Date(b.endTime + OFFSET));
  if (b.overrideReminders) {
    ev.removeAllReminders();
    b.overrideReminders.forEach(function (r) { ev.addPopupReminder(Number(r.minutes)); });
  }
  try { ev.setColor(CalendarApp.EventColor.RED); } catch (e) {}
}
function crearEvento(b) {
  var ev = CalendarApp.getDefaultCalendar().createEvent(b.summary, new Date(b.startTime + OFFSET), new Date(b.endTime + OFFSET), { description: b.description || '' });
  aplicar_(ev, { overrideReminders: b.overrideReminders });
  return ev.getId();
}
function actualizarEvento(id, b) {
  var ev = evento_(id);
  if (!ev) return crearEvento(b);
  aplicar_(ev, b);
  return ev.getId();
}
function borrarEvento(id) {
  var ev = evento_(id);
  if (ev) ev.deleteEvent();
  return true;
}

/* ---------- Copia de cada exportable en Drive ---------- */
function guardarExporte(nombre, base64) {
  var it = DriveApp.getFoldersByName(NOMBRE_CARPETA);
  var carpeta = it.hasNext() ? it.next() : DriveApp.createFolder(NOMBRE_CARPETA);
  var blob = Utilities.newBlob(Utilities.base64Decode(base64), MimeType.MICROSOFT_EXCEL, nombre);
  return carpeta.createFile(blob).getUrl();
}
