/**
 * API de Control de aspersiones - Agrícola Vicente Suazo (cerezos, Huerto 1 y 2)
 * Implementar: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo  |  Quién tiene acceso: Cualquier persona
 * Copia la URL que termina en /exec y pégala en la pestaña "Ajustes" del sitio.
 */
const HOJA = 'Aplicaciones';
// ID de tu hoja de cálculo (entre /d/ y /edit en su URL). Déjalo vacío si el script se creó desde la hoja.
const SPREADSHEET_ID = '1utpoKMa-6R0wilJo-ZKYstTMAxNIgDCwpQnwS2Ssvik';
// PIN opcional: si lo defines, el sitio lo pedirá en "Ajustes" y nadie sin PIN podrá leer ni escribir.
const CLAVE = '';
const COLS = ['ID','Fecha','Huerto','Sector','Hectáreas','Tipo','Objetivo','Fenología','L/ha objetivo','L/ha real',
  'Presión (bar)','Marcha','Km/h','Litros caldo','Estanques','Productos','Carencia (días)','Cosecha segura desde',
  'Operador','Temp (°C)','Viento (km/h)','Observaciones','Registrado','Hileras'];

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Sin parámetro "action" entrega la página (archivo HTML llamado "index"); con "action" responde JSON.
function doGet(e) {
  if (e && e.parameter && e.parameter.action) return manejar_(Object.assign({}, e.parameter));
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Aspersiones - Agrícola Vicente Suazo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (_) {}
  return manejar_(b);
}
function manejar_(b) { return out_(proceso_(b)); }
// La página servida por Apps Script llama aquí con google.script.run (usa el ID de hoja de arriba, sin URL).
function llamar(b) { b = Object.assign({}, b); b.clave = CLAVE; return proceso_(b); }

function proceso_(b) {
  try {
    if (CLAVE && b.clave !== CLAVE) return { ok: false, error: 'Clave incorrecta' };
    switch (b.action) {
      case 'listar': return { ok: true, data: listar_() };
      case 'config': return { ok: true, data: JSON.parse(PropertiesService.getScriptProperties().getProperty('CONFIG') || 'null') };
      case 'guardar': return { ok: true, data: guardar_(b.datos) };
      case 'eliminar': return { ok: true, data: eliminar_(b.id) };
      case 'guardarConfig':
        PropertiesService.getScriptProperties().setProperty('CONFIG', JSON.stringify(b.config));
        return { ok: true };
      default: return { ok: true, data: 'API de aspersiones activa' };
    }
  } catch (err) { return { ok: false, error: String(err.message || err) }; }
}

function hoja_() {
  const props = PropertiesService.getScriptProperties();
  let ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const id = props.getProperty('SSID');
    ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('Aspersiones - Agrícola Vicente Suazo');
    props.setProperty('SSID', ss.getId());
  }
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.appendRow(COLS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, COLS.length).setFontWeight('bold').setBackground('#9b1c31').setFontColor('#ffffff');
  } else if (sh.getLastColumn() < COLS.length) {
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#9b1c31').setFontColor('#ffffff');
  }
  return sh;
}

function guardar_(a) {
  if (!a || !a.fecha || !a.huerto || !a.operador || !a.productos || !a.productos.length) throw new Error('Faltan datos obligatorios');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const id = Utilities.getUuid().slice(0, 8);
    const prods = a.productos.map(p =>
      p.nombre + ' ' + p.dosis + ' ' + p.unidad + (p.base === '100L' ? '/100L' : '/ha') +
      ' (total ' + p.total + ')' + (p.carencia ? ' carencia ' + p.carencia + 'd' : '')).join(' | ');
    hoja_().appendRow([id, a.fecha, 'Huerto ' + a.huerto, a.sector || '', a.ha, a.tipo, a.objetivo || '', a.fenologia || '',
      a.lhaObj, a.lhaReal, a.bar, a.marcha, a.kmh, a.litros, a.estanques, prods, a.carencia || 0, a.seguro || '',
      a.operador, a.temp || '', a.viento || '', a.obs || '', new Date(), a.hileras || '']);
    return id;
  } finally { lock.releaseLock(); }
}

function listar_() {
  const v = hoja_().getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const f = x => (x instanceof Date) ? Utilities.formatDate(x, tz, 'yyyy-MM-dd') : String(x);
  return v.slice(1).map(r => ({
    id: r[0], fecha: f(r[1]), huerto: r[2], sector: r[3], ha: r[4], tipo: r[5], objetivo: r[6], fenologia: r[7],
    lhaReal: r[9], bar: r[10], marcha: r[11], kmh: r[12], litros: r[13], estanques: r[14], productos: r[15],
    carencia: r[16], seguro: r[17] ? f(r[17]) : '', operador: r[18], obs: r[21], hileras: r[23] || ''
  })).reverse();
}

function eliminar_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = hoja_();
    const i = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().flat().indexOf(id);
    if (i < 1) return false;
    sh.deleteRow(i + 1);
    return true;
  } finally { lock.releaseLock(); }
}

// Ejecuta esta función una vez desde el editor (Ejecutar > verHoja) para ver en el registro la URL de la hoja donde se guardan los datos.
function verHoja() { Logger.log(hoja_().getParent().getUrl()); }
