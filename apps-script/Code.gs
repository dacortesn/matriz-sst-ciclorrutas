/**
 * API de la Matriz SST · Ciclorrutas
 * Guarda los registros de la encuesta en este Google Sheet y se los entrega al aplicativo web.
 *
 * Instalación (una sola vez):
 *   1. En el Google Sheet: Extensiones > Apps Script. Borra lo que haya y pega este archivo.
 *   2. Ejecuta configurar() (botón ▶ Ejecutar) y acepta los permisos. Las claves se generan solas
 *      y quedan en la hoja "_claves".
 *   3. Implementar > Nueva implementación > tipo "Aplicación web":
 *        Ejecutar como: Yo   ·   Quién tiene acceso: Cualquier usuario
 *      Copia la URL que termina en /exec y pégala en config.js del aplicativo.
 * Si cambias este código: Implementar > Gestionar implementaciones > editar (lápiz) > Versión: nueva.
 */

const HOJAS = { campo: 'Campo SST', reuniones: 'Reuniones y recorridos', pmt: 'PMT' };
const HOJA_CONFIG = '_config';
const ZONA = 'America/Bogota';
// Si el script no está vinculado a la hoja (creado en script.google.com), pon aquí el ID del Google Sheet
// (la parte de la URL entre /d/ y /edit).
const ID_HOJA = '';

function libro_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(ID_HOJA);
}

/**
 * Ejecuta esta función una vez. Crea las hojas y genera las dos claves de acceso
 * (si aún no existen). Las claves quedan en la hoja "_claves", que solo ve el dueño del archivo.
 */
function configurar() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('CLAVE_EQUIPO')) p.setProperty('CLAVE_EQUIPO', claveNueva_('campo'));   // personal de campo
  if (!p.getProperty('CLAVE_ADMIN')) p.setProperty('CLAVE_ADMIN', claveNueva_('coord'));     // coordinación SST
  const ss = libro_();
  if (/sin t[ií]tulo|untitled/i.test(ss.getName())) ss.rename('Matriz SST - registros');
  Object.keys(HOJAS).forEach(function (k) { hoja_(HOJAS[k]); });
  hoja_(HOJA_CONFIG);
  mostrarClaves_();
  const sobra = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (sobra && sobra.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sobra);
}

/** Genera claves nuevas (por ejemplo si una se filtró). Quien tenga la anterior deberá ingresar de nuevo. */
function cambiarClaves() {
  PropertiesService.getScriptProperties().setProperties({ CLAVE_EQUIPO: claveNueva_('campo'), CLAVE_ADMIN: claveNueva_('coord') });
  mostrarClaves_();
}

/**
 * Ejecútala después de escribir tus propias claves en
 * Configuración del proyecto > Propiedades de la secuencia de comandos (CLAVE_EQUIPO, CLAVE_ADMIN):
 * actualiza la hoja "_claves" con los valores vigentes.
 */
function actualizarHojaClaves() {
  mostrarClaves_();
}

function claveNueva_(prefijo) {
  const c = 'abcdefghjkmnpqrstuvwxyz23456789';
  let s = '';
  for (let i = 0; i < 8; i++) s += c.charAt(Math.floor(Math.random() * c.length));
  return prefijo + '-' + s;
}

function mostrarClaves_() {
  const p = PropertiesService.getScriptProperties();
  const sh = hoja_('_claves');
  sh.clear();
  sh.getRange(1, 1, 4, 2).setValues([
    ['Clave del equipo (personal de campo)', p.getProperty('CLAVE_EQUIPO')],
    ['Clave de coordinación (puede cambiar la estructura)', p.getProperty('CLAVE_ADMIN')],
    ['', ''],
    ['Para cambiarlas: Apps Script > Configuración del proyecto > Propiedades de la secuencia de comandos, y luego ejecutar actualizarHojaClaves (o ejecutar cambiarClaves para generarlas al azar)', '']
  ]);
  sh.getRange(1, 1, 2, 1).setFontWeight('bold');
  sh.autoResizeColumns(1, 2);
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
  const ss = libro_();
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  if (sh.getLastRow() === 0 && nombre !== HOJA_CONFIG && nombre !== '_claves') {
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
  // Los reportes automáticos de cierre de jornada son uno por TRAMO (auto-AAAA-MM-DD-T5).
  // Se ignoran los de versiones anteriores del aplicativo (uno por subtramo) que lleguen de páginas sin actualizar.
  if (/^auto-\d{4}-\d{2}-\d{2}-/.test(String(id)) && !/^auto-\d{4}-\d{2}-\d{2}-T\d+$/.test(String(id))) return;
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
  if (i < 0) return;
  // Con un filtro activo en la hoja, Sheets no borra las filas ocultas: se quita el filtro, se borra y se vuelve a poner igual.
  const f = sh.getFilter();
  let guardado = null;
  if (f) {
    const r = f.getRange(), crit = {};
    for (let c = r.getColumn(); c <= r.getLastColumn(); c++) { const cr = f.getColumnFilterCriteria(c); if (cr) crit[c] = cr.copy().build(); }
    guardado = { col: r.getColumn(), ncol: r.getNumColumns(), crit: crit };
    f.remove();
  }
  sh.deleteRow(i + 2);
  if (guardado) {
    const nf = sh.getRange(1, guardado.col, Math.max(2, sh.getLastRow()), guardado.ncol).createFilter();
    Object.keys(guardado.crit).forEach(function (c) { nf.setColumnFilterCriteria(Number(c), guardado.crit[c]); });
  }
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
