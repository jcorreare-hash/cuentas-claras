/**
 * Cuentas Claras: puente entre la app del celular y SU hoja de Google. Versión 3.
 *
 * Cómo se instala (una sola vez, mejor desde un computador):
 *  1. En una hoja de Google en blanco: Extensiones › Apps Script. Borre lo que haya, pegue este código y guarde.
 *  2. Implementar › Nueva implementación › Aplicación web. Ejecutar como: Yo. Quién tiene acceso: Cualquier persona.
 *  3. Arriba, elija la función crearCodigo y toque Ejecutar (la primera vez, Google pide permisos).
 *  4. En la hoja, pestaña "conexion", copie la celda A2 y péguela en la app.
 *
 * La clave se crea sola la primera vez y queda guardada en las propiedades de este proyecto, no en el código.
 * La app manda cada petición con esa clave; sin ella no se lee ni se escribe nada.
 * Las columnas de cada pestaña salen de su fila 1: si la app manda un dato nuevo,
 * el puente agrega la columna (y la pestaña, si no existe) sin tener que cambiar este código.
 * No comparta el código de conexión ni la clave.
 */
const CLAVE_FIJA = '__CLAVE__'; // déjelo así: la clave de verdad se crea sola
const VERSION = 3;
const ENLACE_VALIDO = /^https:\/\/script\.google\.com\/.+\/exec$/;

function propiedades_() { return PropertiesService.getScriptProperties(); }
function clave_() {
  if (CLAVE_FIJA.indexOf('__') !== 0) return CLAVE_FIJA;
  const p = propiedades_();
  let k = p.getProperty('CLAVE');
  if (!k) {
    k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    p.setProperty('CLAVE', k);
  }
  return k;
}

const COLECCIONES = ['gastos', 'ingresos', 'dias', 'deudas', 'pagos', 'config', 'prestamos', 'abonos'];
// Pestañas que nunca se tocan desde la app. Las que empiezan por "_" también quedan libres para sus notas.
const RESERVADAS = { conexion: 1 };
const NOMBRE_VALIDO = /^[a-z][A-Za-z0-9]{1,30}$/;
const EN_JSON = { pagos: 1, config: 1 };
const NUMEROS = { monto: 1, saldoBase: 1, cuota: 1, diaPago: 1, corte: 1, orden: 1, repone: 1, tasa: 1, manejo: 1 };
const BOOLEANOS = { cobrado: 1, sinGastos: 1 };
const COLUMNAS_INICIALES = {
  gastos: ['id', 'fecha', 'mes', 'monto', 'categoria', 'medio', 'nota', 'cobrado', 'creado'],
  ingresos: ['id', 'fecha', 'mes', 'monto', 'concepto', 'creado', 'tipo', 'destino', 'prestamo', 'repone', 'cubre'],
  dias: ['id', 'fecha', 'sinGastos', 'creado'],
  deudas: ['id', 'nombre', 'saldoBase', 'fechaBase', 'cuota', 'diaPago', 'corte', 'tarjeta', 'nota', 'orden', 'tasa', 'manejo'],
  abonos: ['id', 'deuda', 'monto', 'fecha', 'mes', 'origen', 'nota', 'creado'],
  prestamos: ['id', 'persona', 'monto', 'fecha', 'mes', 'origen', 'nota', 'creado'],
  pagos: ['id', 'json', 'actualizado'],
  config: ['id', 'json', 'actualizado']
};

let libro_ = null;
function libro_abrir_() {
  if (!libro_) {
    const id = propiedades_().getProperty('HOJA');
    libro_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  }
  return libro_;
}

function hoja_(nombre, crear) {
  let sh = libro_abrir_().getSheetByName(nombre);
  if (!sh && crear) {
    sh = libro_abrir_().insertSheet(nombre);
    const cols = COLUMNAS_INICIALES[nombre] || ['id'];
    asegurarTamano_(sh, 1, cols.length);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function encabezados_(sh) {
  const n = sh.getLastColumn();
  if (n < 1) return [];
  return sh.getRange(1, 1, 1, n).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
}

function salida_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** Abrir el enlace en el navegador solo confirma que el puente está publicado. No muestra datos. */
function doGet() {
  return salida_({ ok: true, app: 'Cuentas Claras', version: VERSION });
}

function doPost(e) {
  let pet;
  try { pet = JSON.parse(e.postData.contents); } catch (err) { return salida_({ ok: false, error: 'formato' }); }
  if (!pet || !pet.clave || pet.clave !== clave_()) return salida_({ ok: false, error: 'clave' });
  const candado = LockService.getScriptLock();
  try {
    candado.waitLock(25000);
  } catch (err) {
    return salida_({ ok: false, error: 'ocupado' });
  }
  try {
    if (pet.accion === 'todo') return salida_({ ok: true, version: VERSION, datos: leerTodo_(), hora: new Date().toISOString() });
    if (pet.accion === 'lote') {
      const cambios = Array.isArray(pet.cambios) ? pet.cambios : [];
      cambios.forEach(aplicar_);
      SpreadsheetApp.flush();
      return salida_({ ok: true, version: VERSION, aplicados: cambios.length });
    }
    return salida_({ ok: false, error: 'accion' });
  } catch (err) {
    return salida_({ ok: false, error: String(err && err.message || err) });
  } finally {
    candado.releaseLock();
  }
}

function esColeccion_(nombre) {
  return typeof nombre === 'string' && NOMBRE_VALIDO.test(nombre) && !RESERVADAS[nombre];
}

function leerTodo_() {
  const out = {};
  const nombres = COLECCIONES.slice();
  libro_abrir_().getSheets().forEach(function (sh) {
    const n = sh.getName();
    if (esColeccion_(n) && nombres.indexOf(n) < 0) nombres.push(n);
  });
  nombres.forEach(function (nombre) {
    out[nombre] = [];
    const sh = hoja_(nombre, false);
    if (!sh) return;
    const ultima = sh.getLastRow();
    if (ultima < 2) return;
    if (EN_JSON[nombre]) {
      out[nombre] = sh.getRange(2, 1, ultima - 1, 2).getValues()
        .filter(function (r) { return r[0] !== '' && r[0] !== null; })
        .map(function (r) {
          let d = {};
          try { d = JSON.parse(r[1] || '{}'); } catch (err) { d = {}; }
          d.id = String(r[0]);
          return d;
        });
      return;
    }
    const cols = encabezados_(sh);
    if (!cols.length) return;
    out[nombre] = sh.getRange(2, 1, ultima - 1, cols.length).getValues()
      .filter(function (r) { return r[0] !== '' && r[0] !== null; })
      .map(function (r) { return aDoc_(cols, r); });
  });
  return out;
}

function aDoc_(cols, r) {
  const d = {};
  cols.forEach(function (c, i) {
    if (!c) return;
    let v = r[i];
    if (v === '' || v === null || v === undefined) return;
    if (v instanceof Date) v = Utilities.formatDate(v, 'America/Bogota', 'yyyy-MM-dd');
    if (NUMEROS[c]) v = Number(v);
    else if (BOOLEANOS[c]) v = (v === true || /^(TRUE|VERDADERO)$/i.test(String(v)));
    else if (typeof v !== 'number' && typeof v !== 'boolean') {
      v = String(v);
      if (v.indexOf('json:') === 0) { try { v = JSON.parse(v.slice(5)); } catch (err) { /* se deja como texto */ } }
    }
    d[c] = v;
  });
  d.id = String(d.id);
  return d;
}

function celda_(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'object') return 'json:' + JSON.stringify(v);
  return v;
}

function formato_(v) {
  if (typeof v === 'number') return '0';
  if (typeof v === 'boolean') return 'General';
  return '@';
}

/** Las pestañas tienen un tamaño fijo: si hace falta otra columna o más filas, se agregan antes de escribir. */
function asegurarTamano_(sh, filas, columnas) {
  const mc = sh.getMaxColumns();
  if (columnas > mc) sh.insertColumnsAfter(mc, columnas - mc);
  const mr = sh.getMaxRows();
  if (filas > mr) sh.insertRowsAfter(mr, Math.max(filas - mr, 500));
}

function buscarFila_(sh, id) {
  const ultima = sh.getLastRow();
  if (ultima < 2) return 0;
  const ids = sh.getRange(2, 1, ultima - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return 0;
}

function aplicar_(cambio) {
  const nombre = cambio && cambio.col;
  if (!esColeccion_(nombre) || !cambio.id) return;
  const id = String(cambio.id);
  const sh = hoja_(nombre, cambio.op !== 'del');
  if (!sh) return;
  const fila = buscarFila_(sh, id);
  if (cambio.op === 'del') { if (fila) sh.deleteRow(fila); return; }
  const doc = cambio.doc || {};
  let valores;
  if (EN_JSON[nombre]) {
    const copia = Object.assign({}, doc);
    delete copia.id;
    valores = [id, JSON.stringify(copia), new Date().toISOString()];
  } else {
    let cols = encabezados_(sh);
    if (!cols.length) { sh.getRange(1, 1).setValue('id'); cols = ['id']; }
    const nuevas = Object.keys(doc).filter(function (k) {
      return k !== 'id' && cols.indexOf(k) < 0 && doc[k] !== undefined && doc[k] !== null && doc[k] !== '';
    });
    if (nuevas.length) {
      asegurarTamano_(sh, 1, cols.length + nuevas.length);
      sh.getRange(1, cols.length + 1, 1, nuevas.length).setValues([nuevas]).setFontWeight('bold');
      cols = cols.concat(nuevas);
    }
    valores = cols.map(function (c) { return c === 'id' ? id : celda_(doc[c]); });
  }
  const destino = fila || sh.getLastRow() + 1;
  asegurarTamano_(sh, destino, valores.length);
  const rango = sh.getRange(destino, 1, 1, valores.length);
  rango.setNumberFormats([valores.map(function (v, i) { return (i === 0 || EN_JSON[nombre]) ? '@' : formato_(v); })]);
  rango.setValues([valores]);
}

/** Menú en la hoja, para no tener que entrar a Apps Script cada vez. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Cuentas Claras').addItem('Crear mi código de conexión', 'crearCodigo').addToUi();
}

/**
 * Deja en la celda A2 de la pestaña "conexion" el código que se pega en la app.
 * Toma el enlace de la aplicación web solo; si no lo encuentra, péguelo en la celda C2 y vuelva a ejecutar.
 * Si esta hoja es una copia de otra, crea una clave nueva: cada hoja tiene la suya.
 */
function crearCodigo() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const p = propiedades_();
  if (p.getProperty('HOJA') !== libro.getId()) {
    p.setProperty('HOJA', libro.getId());
    p.deleteProperty('CLAVE');
  }
  libro_ = libro;
  let sh = libro.getSheetByName('conexion');
  if (!sh) {
    sh = libro.insertSheet('conexion');
    sh.getRange(1, 1, 1, 3).setValues([['Código de conexión de la app', 'Cómo se usa', 'Enlace de la aplicación web (termina en /exec)']]).setFontWeight('bold');
  }
  let url = String(sh.getRange('C2').getValue() || '').trim();
  if (!ENLACE_VALIDO.test(url)) {
    try { url = String(ScriptApp.getService().getUrl() || ''); } catch (err) { url = ''; }
  }
  if (!ENLACE_VALIDO.test(url)) {
    throw new Error('No encontré el enlace de la aplicación web. Primero haga Implementar › Nueva implementación › Aplicación web; después pegue la URL (termina en /exec) en la celda C2 de la pestaña "conexion" y vuelva a ejecutar crearCodigo.');
  }
  sh.getRange('C2').setValue(url);
  sh.getRange('B2').setValue('Copie la celda A2 y péguela en la app. No la comparta: con ese código se entra a sus datos.');
  const codigo = Utilities.base64EncodeWebSafe(JSON.stringify({ u: url, k: clave_() }));
  sh.getRange('A2').setNumberFormat('@').setValue(codigo);
  COLECCIONES.forEach(function (n) { hoja_(n, true); });
  try { SpreadsheetApp.getUi().alert('Listo. Copie la celda A2 de la pestaña "conexion" y péguela en la app.'); } catch (err) { /* sin pantalla de la hoja */ }
  Logger.log('Listo. El código quedó en la celda A2 de la pestaña "conexion".');
}
