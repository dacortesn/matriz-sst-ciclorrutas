/**
 * API de la Matriz SST · Ciclorrutas
 * Guarda los registros de la encuesta en este Google Sheet y se los entrega al aplicativo web.
 *
 * Instalación (una sola vez):
 *   1. En el Google Sheet: Extensiones > Apps Script. Borra lo que haya y pega este archivo.
 *   2. Cambia las dos claves de la función configurar() y ejecútala (botón ▶ Ejecutar). Acepta los permisos.
 *   3. Implementar > Nueva implementación > tipo "Aplicación web":
 *        Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *      Copia la URL que termina en /exec y pégala en config.js del aplicativo.
 * Si cambias este código: Implementar > Gestionar implementaciones > editar (lápiz) > Versión: nueva.
 */

const HOJAS = { campo: 'Campo SST', reuniones: 'Reuniones y recorridos', pmt: 'PMT' };
const HOJA_CONFIG = '_config';
const ZONA = 'America/Bogota';

/** Ejecuta esta función una vez después de cambiar las claves. */
function configurar() {
  PropertiesService.getScriptProperties().setProperties({
    CLAVE_EQUIPO: 'cambia-esta-clave',        // la usa el personal de campo
    CLAVE_ADMIN: 'cambia-esta-clave-admin'    // la usa coordinación (puede cambiar la estructura)
  });
  Object.keys(HOJAS).forEach(function (k) { hoja_(HOJAS[k]); });
  hoja_(HOJA_CONFIG);
}

function doGet() {
  return ContentService.createTextOutput('API Matriz SST activa. Usa el aplicativo web para registrar.');
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const rol = rol_(req.key);
    if (!rol) return salida_({ ok: false, code: 'auth', error: 'Clave incorrecta' });
    switch (req.action) {
      case 'whoami':
        return salida_({ ok: true, role: rol });
      case 'all':
        return salida_({ ok: true, role: rol, data: leerTodo_(), config: leerConfig_() });
      case 'save':
        conBloqueo_(function () { guardar_(req.sheet, req.id, req.data); });
        return salida_({ ok: true });
      case 'saveMany':
        conBloqueo_(function () { (req.items || []).forEach(function (it) { guardar_(it.sheet, it.id, it.data); }); });
        return salida_({ ok: true, n: (req.items || []).length });
      case 'delete':
        conBloqueo_(function () { borrar_(req.sheet, req.id); });
        return salida_({ ok: true });
      case 'config':
        if (rol !== 'admin') return salida_({ ok: false, code: 'forbidden', error: 'Solo coordinación' });
        conBloqueo_(function () { escribirConfig_(req.data); });
        return salida_({ ok: true });
      default:
        return salida_({ ok: false, code: 'server', error: 'Acción desconocida' });
    }
  } catch (err) {
    return salida_({ ok: false, code: 'server', error: String(err && err.message || err) });
  }
}

/* ---------- utilidades ---------- */
function salida_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function rol_(k) {
  const p = PropertiesService.getScriptProperties();
  if (!k) return null;
  if (k === p.getProperty('CLAVE_ADMIN')) return 'admin';
  if (k === p.getProperty('CLAVE_EQUIPO')) return 'equipo';
  return null;
}
function conBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { fn(); } finally { lock.releaseLock(); }
}
function hoja_(nombre) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  if (sh.getLastRow() === 0 && nombre !== HOJA_CONFIG) {
    sh.appendRow(['id', '_ts', '_upd', '_createdBy', '_editedBy']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 5).setFontWeight('bold');
  }
  return sh;
}
function hojaDe_(clave) {
  if (!HOJAS[clave]) throw new Error('Hoja no válida: ' + clave);
  return hoja_(HOJAS[clave]);
}
function encabezados_(sh) {
  return sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
}
function texto_(v) {
  if (v instanceof Date) {
    // fechas y horas que Sheets haya convertido
    if (v.getFullYear() < 1901) return Utilities.formatDate(v, ZONA, 'HH:mm');
    return Utilities.formatDate(v, ZONA, 'yyyy-MM-dd');
  }
  return v;
}

/* ---------- lectura ---------- */
function leerTodo_() {
  const out = {};
  Object.keys(HOJAS).forEach(function (k) {
    const v = hoja_(HOJAS[k]).getDataRange().getValues();
    const h = v[0].map(String);
    out[k] = v.slice(1).filter(function (r) { return r[0] !== '' && r[0] != null; }).map(function (r) {
      const o = {};
      h.forEach(function (c, i) { if (c) o[c] = texto_(r[i]); });
      return o;
    });
  });
  return out;
}
function leerConfig_() {
  const sh = hoja_(HOJA_CONFIG);
  const n = sh.getLastRow();
  if (!n) return null;
  const partes = sh.getRange(1, 1, n, 1).getValues().map(function (r) { return r[0]; }).join('');
  if (!partes) return null;
  try { return JSON.parse(partes); } catch (e) { return null; }
}

/* ---------- escritura ---------- */
function guardar_(clave, id, data) {
  if (!id) throw new Error('Falta id');
  const sh = hojaDe_(clave);
  let h = encabezados_(sh);
  // columnas nuevas (campos agregados desde el aplicativo)
  const nuevas = Object.keys(data || {}).filter(function (k) { return h.indexOf(k) < 0; });
  if (nuevas.length) {
    sh.getRange(1, h.length + 1, 1, nuevas.length).setValues([nuevas]).setFontWeight('bold');
    h = h.concat(nuevas);
  }
  const fila = h.map(function (c) { return c === 'id' ? String(id) : (data[c] === undefined || data[c] === null ? '' : data[c]); });
  const formatos = fila.map(function (v) { return typeof v === 'number' ? '0' : '@'; });
  const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const i = ids.indexOf(String(id));
  const filaNum = i >= 0 ? i + 2 : sh.getLastRow() + 1;
  const rango = sh.getRange(filaNum, 1, 1, h.length);
  rango.setNumberFormats([formatos]);
  rango.setValues([fila]);
}
function borrar_(clave, id) {
  const sh = hojaDe_(clave);
  if (sh.getLastRow() < 2) return;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const i = ids.indexOf(String(id));
  if (i >= 0) sh.deleteRow(i + 2);
}
function escribirConfig_(cfg) {
  const sh = hoja_(HOJA_CONFIG);
  sh.clear();
  const s = JSON.stringify(cfg);
  const trozos = [];
  for (let i = 0; i < s.length; i += 40000) trozos.push([s.slice(i, i + 40000)]);
  const r = sh.getRange(1, 1, trozos.length, 1);
  r.setNumberFormat('@');
  r.setValues(trozos);
}
