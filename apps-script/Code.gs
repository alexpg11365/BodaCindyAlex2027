/**
 * Confirmaciones de la boda de Cindy & Alex (25.09.2027)
 *
 * Recibe las respuestas del formulario de la web y las guarda en esta hoja de
 * Google Sheets. Cada vez que alguien confirma (o cambia su respuesta) manda un
 * email de aviso.
 *
 * Instrucciones paso a paso: CONFIGURAR-FORMULARIO.md en el repositorio.
 */

// ===================== CONFIGURACIÓN =====================
// El aviso por email llega siempre a la cuenta de Google que publica el script.
// Los demás correos que deban recibirlo NO se escriben aquí (este código es
// público en GitHub): se guardan en Configuración del proyecto → Propiedades
// del script, con la propiedad AVISAR_TAMBIEN_A y los correos separados por comas.
// Ver CONFIGURAR-FORMULARIO.md.
// (Alternativa: en la copia del script que hay en Google, que es privada, se
// pueden escribir aquí. En GitHub esta lista debe quedarse vacía.)
const AVISAR_TAMBIEN_A_PRIVADO = [];
const ENVIAR_EMAIL = true;

// Último momento para confirmar (hora de España). Después el formulario se cierra.
const FECHA_LIMITE = new Date('2027-07-25T23:59:59+02:00');

// Protección contra envíos masivos (bots o bromas).
const MAX_ENVIOS_10_MIN = 40;   // respuestas como máximo cada 10 minutos
const MAX_ENVIOS_DIA = 300;     // respuestas como máximo al día
const TIEMPO_MINIMO_MS = 3000;  // una persona tarda al menos unos segundos en rellenarlo
const MENUS = ['Normal', 'Vegetariano', 'Vegano', 'Infantil'];
// ==========================================================

const HOJA = 'Confirmaciones';
const CABECERAS = [
  'Recibido', 'Modificado', 'Nombre', '¿Viene?', 'Personas',
  'Alergias', 'Menú',
  'Acompañante', 'Alergias acompañante', 'Menú acompañante',
  'Canción', 'Mensaje', 'ID'
];
const COL_ID = CABECERAS.length; // la última columna

/** Ejecútala una vez a mano: crea las pestañas "Confirmaciones" y "Resumen". */
function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = obtenerHoja_(ss);
  crearResumen_(ss);
  ss.setActiveSheet(hoja);
}

/** Abrir la dirección de la app en el navegador sirve para comprobar que está publicada. */
function doGet() {
  return ContentService.createTextOutput('La web de la boda está conectada correctamente.');
}

/** Recibe cada respuesta del formulario de la web. */
function doPost(e) {
  const p = (e && e.parameter) || {};

  // Campo trampa para bots: una persona nunca lo rellena. Y una persona tarda
  // unos segundos en rellenar el formulario; un bot lo envía al instante.
  // A los bots se les responde "ok" para que no insistan, pero no se guarda nada.
  if (p.web) return json_({ ok: true });
  if (p.t !== undefined && !(Number(p.t) >= TIEMPO_MINIMO_MS)) return json_({ ok: true });

  if (new Date() > FECHA_LIMITE) return json_({ ok: false, error: 'plazo_cerrado' });

  const nombre = limpiar_(p.nombre, 120);
  const viene = p.asistencia === 'si' ? 'Sí' : p.asistencia === 'no' ? 'No' : '';
  if (!nombre || !viene) return json_({ ok: false, error: 'faltan_datos' });

  const si = viene === 'Sí';
  const acomp = si && p.acompanado === 'si';
  const id = String(p.id || '').replace(/[^A-Za-z0-9-]/g, '').slice(0, 64);

  const fila = [
    new Date(), '', nombre, viene, si ? (acomp ? 2 : 1) : 0,
    si ? limpiar_(p.alergias, 300) : '',
    si ? menu_(p.menu) : '',
    acomp ? limpiar_(p.acompanante_nombre, 120) : '',
    acomp ? limpiar_(p.acompanante_alergias, 300) : '',
    acomp ? menu_(p.acompanante_menu) : '',
    si ? limpiar_(p.cancion, 150) : '',
    limpiar_(p.mensaje, 1000),
    id
  ];

  let cambio = false;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!dentroDelLimite_()) return json_({ ok: false, error: 'demasiados' });
    const hoja = obtenerHoja_(SpreadsheetApp.getActiveSpreadsheet());
    const filaExistente = buscarPorId_(hoja, id);
    if (filaExistente) {
      // El mismo invitado cambia su respuesta: se actualiza su fila.
      fila[0] = hoja.getRange(filaExistente, 1).getValue();
      fila[1] = new Date();
      hoja.getRange(filaExistente, 1, 1, fila.length).setValues([fila]);
      cambio = true;
    } else {
      hoja.appendRow(fila);
    }
  } finally {
    lock.releaseLock();
  }

  if (ENVIAR_EMAIL) {
    try { avisar_(fila, cambio); } catch (err) { console.error(err); }
  }
  return json_({ ok: true });
}

// ---------------------------------------------------------------------------

/** Solo se aceptan los menús de la lista; cualquier otro valor cuenta como Normal. */
function menu_(v) {
  return MENUS.indexOf(String(v || '')) >= 0 ? String(v) : 'Normal';
}

/** Cuenta los envíos de los últimos 10 minutos y del día. Se llama con el bloqueo puesto. */
function dentroDelLimite_() {
  const cache = CacheService.getScriptCache();
  const ahora = Date.now();
  const k10 = 'envios10_' + Math.floor(ahora / 600000);
  const kDia = 'enviosDia_' + Utilities.formatDate(new Date(ahora), 'Europe/Madrid', 'yyyyMMdd');
  const n10 = Number(cache.get(k10) || 0), nDia = Number(cache.get(kDia) || 0);
  if (n10 >= MAX_ENVIOS_10_MIN || nDia >= MAX_ENVIOS_DIA) return false;
  cache.put(k10, String(n10 + 1), 900);
  cache.put(kDia, String(nDia + 1), 90000);
  return true;
}

function obtenerHoja_(ss) {
  let hoja = ss.getSheetByName(HOJA);
  if (!hoja) hoja = ss.insertSheet(HOJA, 0);
  if (hoja.getLastRow() <= 1) {
    // Sin respuestas todavía: (re)escribe las cabeceras.
    hoja.clear();
    hoja.appendRow(CABECERAS);
    hoja.setFrozenRows(1);
    hoja.getRange(1, 1, 1, CABECERAS.length)
      .setFontWeight('bold').setBackground('#24325f').setFontColor('#f3e9d6');
    hoja.getRange('A:B').setNumberFormat('dd/mm/yyyy hh:mm');
    hoja.setColumnWidth(3, 200);
    hoja.setColumnWidth(12, 320);
  }
  return hoja;
}

function crearResumen_(ss) {
  const r = ss.getSheetByName('Resumen') || ss.insertSheet('Resumen');
  r.clear();
  const c = HOJA + '!';
  // En hojas en español (y otros idiomas con coma decimal) las fórmulas separan con ";".
  const s = separadorFormulas_(ss);
  const contar = (valor) => '=COUNTIF(' + c + 'G2:G' + s + '"' + valor + '")+COUNTIF(' + c + 'J2:J' + s + '"' + valor + '")';
  const datos = [
    ['Resumen de confirmaciones', ''],
    ['Personas que vienen', '=SUM(' + c + 'E2:E)'],
    ['Respuestas "Sí"', '=COUNTIF(' + c + 'D2:D' + s + '"Sí")'],
    ['Respuestas "No"', '=COUNTIF(' + c + 'D2:D' + s + '"No")'],
    ['Menús normales', contar('Normal')],
    ['Menús vegetarianos', contar('Vegetariano')],
    ['Menús veganos', contar('Vegano')],
    ['Menús infantiles', contar('Infantil')],
    ['Personas con alergias indicadas', '=COUNTA(' + c + 'F2:F)+COUNTA(' + c + 'I2:I)']
  ];
  r.getRange(1, 1, datos.length, 2).setValues(datos);
  r.getRange('A1').setFontWeight('bold').setFontSize(14);
  r.getRange(2, 2, datos.length - 1, 1).setFontWeight('bold');
  r.setColumnWidth(1, 260);
}

function separadorFormulas_(ss) {
  const idioma = String(ss.getSpreadsheetLocale() || 'en').toLowerCase();
  return /^(en|ja|ko|zh|th|he|iw|hi|ms|fil|tl)/.test(idioma) ? ',' : ';';
}

function buscarPorId_(hoja, id) {
  if (!id) return 0;
  const n = hoja.getLastRow() - 1;
  if (n < 1) return 0;
  const ids = hoja.getRange(2, COL_ID, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return 0;
}

/** Recorta el texto y evita que Sheets lo interprete como fórmula. */
function limpiar_(v, max) {
  let s = String(v || '').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

/** Correos adicionales guardados en las propiedades privadas del script. */
function correosExtra_() {
  const valor = PropertiesService.getScriptProperties().getProperty('AVISAR_TAMBIEN_A') || '';
  return valor.split(',').concat(AVISAR_TAMBIEN_A_PRIVADO).map(function (c) { return c.trim(); }).filter(function (c) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(c); });
}

function avisar_(fila, cambio) {
  const destinatarios = [Session.getEffectiveUser().getEmail()].concat(correosExtra_())
    .filter((v, i, a) => v && a.indexOf(v) === i).join(',');
  if (!destinatarios) return;
  // Google limita los emails diarios. Si queda poca cuota, no se envía el aviso
  // (la respuesta ya está guardada en la hoja) para no gastarla toda.
  if (MailApp.getRemainingDailyQuota() < destinatarios.split(',').length + 3) return;
  const [, , nombre, viene, personas, alergias, menu, acomp, acompAlergias, acompMenu, cancion, mensaje] = fila;
  const asunto = (cambio ? 'Respuesta cambiada: ' : 'Nueva confirmación: ') + nombre + ' (' +
    (viene === 'Sí' ? 'viene, ' + personas + (personas === 1 ? ' persona' : ' personas') : 'no viene') + ')';
  const lineas = [
    'Nombre: ' + nombre,
    '¿Viene?: ' + viene
  ];
  if (viene === 'Sí') {
    lineas.push('Menú: ' + menu, 'Alergias: ' + (alergias || 'ninguna'));
    if (acomp) lineas.push('', 'Acompañante: ' + acomp, 'Menú acompañante: ' + acompMenu,
      'Alergias acompañante: ' + (acompAlergias || 'ninguna'));
    lineas.push('', 'Canción: ' + (cancion || '-'));
  }
  if (mensaje) lineas.push('', 'Mensaje: ' + mensaje);
  lineas.push('', 'Todas las respuestas: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl());
  MailApp.sendEmail({ to: destinatarios, subject: asunto, body: lineas.join('\n') });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
