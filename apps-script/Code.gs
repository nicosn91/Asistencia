/**
 * App de asistencia: "Ingresé" / "Me fui"
 * - Se usa desde la PC del trabajo; cada empleado se identifica con su PIN cada vez.
 * - Permite horario cortado: varios ingresos/salidas en el mismo día (cada uno es un "tramo").
 * - Muestra al empleado sus horas del mes, redondeadas.
 * - Los empleados no ven la planilla: la app escribe con los permisos del gerente.
 * - La hora la toma el servidor de Google, no la PC.
 */

const TZ = 'America/Argentina/Buenos_Aires';
// Planilla donde se guardan las horas (el ID es lo que está entre /d/ y /edit en su dirección).
// Si el script está pegado a la planilla (Extensiones > Apps Script) se puede dejar vacío.
const ID_PLANILLA = '';
function libro_() {
  return ID_PLANILLA ? SpreadsheetApp.openById(ID_PLANILLA) : SpreadsheetApp.getActiveSpreadsheet();
}
const HOJA_JORNADAS = 'Tramos';            // una fila por cada ingreso/salida
const HOJA_DIARIO = 'Resumen diario';     // horas por día y empleado (reales y redondeadas)
const HOJA_MENSUAL = 'Resumen mensual';   // horas redondeadas por mes y empleado
const HOJA_LOG = 'Registro';              // historial crudo de cada toque de botón
const HOJA_VALORES = 'Valor hora';        // valor de la hora de cada empleado (lo completa el dueño)
// Planilla de gestión del local: el parte de turno que se carga desde la app va a su pestaña "Parte de turno".
// (el ID es lo que está entre /d/ y /edit en su dirección; la cuenta dueña de este script tiene que poder editarla)
const ID_GESTION = '';
const HOJA_PARTE = 'Parte de turno';

const MAX_HORAS_TRAMO = 16;        // si alguien se olvidó de marcar salida, pasado esto el tramo queda "SIN MARCAR"
const MAX_INTENTOS_FALLIDOS = 10;  // PIN incorrecto: bloqueo tras esta cantidad seguida de errores
const MINUTOS_BLOQUEO = 5;         // duración del bloqueo; un PIN correcto pone el contador en cero
/**
 * TURNOS: se usan para detectar llegadas tarde.
 * Un ingreso cuenta para el turno si es desde 2 h antes del inicio hasta el fin.
 */
const TURNOS = [
  { nombre: 'Mañana', inicio: '09:00', fin: '13:00' },
  { nombre: 'Tarde', inicio: '16:00', fin: '20:00' }
];
const MIN_TOLERANCIA = 5;          // llegar hasta 5 min después del inicio no cuenta como tarde
const HORA_CONTROL = 21;           // todos los días a esta hora se revisan las salidas sin marcar (el local cierra a las 20)

/**
 * REDONDEO (se aplica al total de cada día):
 * las horas se redondean a enteros o medias horas (x,0 o x,5).
 * Si al total del día le faltan MIN_REDONDEO_ARRIBA minutos o menos para llegar
 * a la siguiente hora o media hora, se redondea para arriba; si le faltan más, para abajo.
 *   Ej.: 3 h 55 min -> 4     (le faltaban 5)
 *        3 h 40 min -> 3,5   (le faltaban 20 para las 4, entonces queda en 3,5)
 *        3 h 20 min -> 3,5   (le faltaban 10 para 3,5)
 *        3 h 10 min -> 3     (le faltaban 20 para 3,5)
 */
const MIN_REDONDEO_ARRIBA = 15;

const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio',
  'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

/**
 * EJECUTAR UNA SOLA VEZ (y cada vez que cambies nombres o PINs).
 */
function configurar() {
  const pines = {
    '111111': 'Nombre 1',   // <-- cambiá PIN y nombre (no subas los PIN reales a GitHub)
    '222222': 'Nombre 2'     // <-- cambiá PIN y nombre
  };
  PropertiesService.getScriptProperties().setProperty('PINES', JSON.stringify(pines));

  const ss = libro_();
  ss.setSpreadsheetTimeZone(TZ);
  [HOJA_JORNADAS, HOJA_DIARIO, HOJA_MENSUAL, HOJA_LOG, HOJA_VALORES].forEach(hoja_);
  asegurarColumnaTarde_();
  // Cada empleado en la hoja "Valor hora" (el valor lo completa el dueño)
  const val = hoja_(HOJA_VALORES);
  const ya = valoresHora_();
  Object.keys(pines).forEach(function (p) {
    const nom = pines[p];
    if (!(nom in ya)) val.appendRow([nom, 0]);
  });
  val.getRange(2, 2, Math.max(val.getLastRow() - 1, 1), 1).setNumberFormat('$ #,##0');
  recalcularResumen();

  // Control diario de salidas sin marcar (se borra el anterior para no duplicarlo)
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'revisarSalidasSinMarcar') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('revisarSalidasSinMarcar').timeBased()
    .everyDays(1).atHour(HORA_CONTROL).inTimezone(TZ).create();

  Logger.log('Listo. Empleados: ' + Object.values(pines).join(', ') +
    '. Control de salidas sin marcar: todos los días a las ' + HORA_CONTROL + ' h.');
}

/**
 * Se ejecuta sola todos los días a las HORA_CONTROL.
 * Cierra los tramos que quedaron abiertos (a la hora de fin del turno; si no hay turno, "SIN MARCAR") y manda un mail al dueño
 * de la planilla con la lista, para que cargue la hora real de salida.
 */
function revisarSalidasSinMarcar() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  const cerrados = [], pendientes = [];
  try {
    const sh = hoja_(HOJA_JORNADAS);
    asegurarColumnaTarde_();
    const n = sh.getLastRow() - 1;
    if (n > 0) {
      const datos = sh.getRange(2, 1, n, 4).getValues();
      datos.forEach(function (f, i) {
        if (!(f[2] instanceof Date) || f[3] !== '') return; // solo tramos con ingreso y sin salida
        const fila = i + 2;
        const quien = f[1] + ': entró el ' + Utilities.formatDate(f[2], TZ, 'dd/MM/yyyy') +
          ' a las ' + Utilities.formatDate(f[2], TZ, 'HH:mm');
        const fin = cerrarAutomatico_(sh, fila, f[2]);
        if (fin) cerrados.push(quien + ', se cerró a las ' + Utilities.formatDate(fin, TZ, 'HH:mm') + ' (fila ' + fila + ')');
        else {
          marcarSinSalida_(sh, fila);
          pendientes.push(quien + ' (fila ' + fila + ')');
        }
      });
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  recalcularResumen(); // así también entran las correcciones hechas a mano en el día
  if (!cerrados.length && !pendientes.length) return;
  let cuerpo = '';
  if (cerrados.length) {
    cuerpo += 'No marcaron "Me fui". Se les puso como salida la hora de fin de su turno:\n\n- ' + cerrados.join('\n- ') +
      '\n\nSi se fueron antes, corregí la hora en la columna "Salida" de la hoja "' + HOJA_JORNADAS + '".\n\n';
  }
  if (pendientes.length) {
    cuerpo += 'No marcaron "Me fui" y el ingreso no coincide con ningún turno, así que no suman horas:\n\n- ' +
      pendientes.join('\n- ') + '\n\nEscribí la hora de salida en la columna "Salida" (por ejemplo 20:00).\n\n';
  }
  cuerpo += 'Los resúmenes se recalculan solos cada noche.\n\nPlanilla: ' + libro_().getUrl();
  const total = cerrados.length + pendientes.length;
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
    'Asistencia: ' + total + (total === 1 ? ' salida sin marcar' : ' salidas sin marcar'), cuerpo);
}

/** Fin del turno al que corresponde un ingreso (null si no coincide con ningún turno). */
function finTurno_(ing) {
  const hm = Utilities.formatDate(ing, TZ, 'HH:mm').split(':');
  const m = Number(hm[0]) * 60 + Number(hm[1]);
  for (let i = 0; i < TURNOS.length; i++) {
    const ini = aMin_(TURNOS[i].inicio), fin = aMin_(TURNOS[i].fin);
    if (m >= ini - 120 && m < fin) {
      const d = Utilities.formatDate(ing, TZ, 'yyyy-MM-dd') + 'T' + TURNOS[i].fin + ':00';
      return new Date(d + Utilities.formatDate(ing, TZ, 'XXX'));
    }
  }
  return null;
}

/** Pone como salida el fin del turno. Devuelve la hora puesta, o null si no se pudo. */
function cerrarAutomatico_(sh, fila, ing) {
  const fin = finTurno_(ing);
  if (!fin || fin <= ing) return null;
  sh.getRange(fila, 4).setValue(fin).setNumberFormat('HH:mm');
  sh.getRange(fila, 5).setValue((fin - ing) / 86400000).setNumberFormat('[h]:mm');
  sh.getRange(fila, 7).setValue('Salida automática (no marcó "Me fui")');
  sh.getRange(fila, 1, 1, 5).setBackground('#fff4d6');
  return fin;
}

function marcarSinSalida_(sh, fila) {
  sh.getRange(fila, 4).setValue('SIN MARCAR');
  sh.getRange(fila, 1, 1, 5).setBackground('#fde2e1');
}

/** Menú en la planilla para recalcular después de corregir algo a mano. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Asistencia')
    .addItem('Recalcular resúmenes', 'recalcularResumen')
    .addItem('Revisar salidas sin marcar ahora', 'revisarSalidasSinMarcar')
    .addToUi();
}

/* ---------- App web ---------- */

function doGet() {
  // Se marca solo desde la app instalable (que manda la clave del local); esta página ya no permite marcar.
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;font-size:18px;padding:24px">' +
    'Para marcar usá la app de asistencia en la computadora del local.</p>').setTitle('Asistencia');
}

/**
 * CLAVE DEL LOCAL: ejecutá esta función una vez desde el editor. Crea una clave nueva y la muestra
 * en el registro de ejecución. Pegala en la app de la PC del local (botón "Conexión").
 * Desde ese momento solo se puede marcar desde las computadoras que tengan esa clave.
 * Si la volvés a ejecutar, la clave anterior deja de servir.
 */
function crearClaveLocal() {
  const letras = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let clave = '';
  for (let i = 0; i < 8; i++) clave += letras.charAt(Math.floor(Math.random() * letras.length));
  PropertiesService.getScriptProperties().setProperty('CLAVE_LOCAL', clave);
  Logger.log('Clave del local: ' + clave + '  (pegala en la app de la PC del local, botón "Conexión")');
}

/** Saca la clave: se vuelve a poder marcar desde cualquier computadora con la app. */
function quitarClaveLocal() {
  PropertiesService.getScriptProperties().deleteProperty('CLAVE_LOCAL');
  Logger.log('Clave del local quitada.');
}

function validarClave_(clave) {
  const esperada = PropertiesService.getScriptProperties().getProperty('CLAVE_LOCAL');
  if (esperada && String(clave || '').trim().toUpperCase() !== esperada) {
    throw new Error('Esta computadora no está habilitada para marcar. Avisale al encargado.');
  }
}

/**
 * API para la app instalable (GitHub Pages). Recibe JSON como texto:
 *   { "accion": "identificar", "pin": "123456" }
 *   { "accion": "marcar", "pin": "123456", "tipo": "ingreso" | "salida" }
 * Devuelve { ok: true, data: {...} } o { ok: false, error: "mensaje" }.
 */
function doPost(e) {
  let out;
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    validarClave_(d.clave);
    if (d.accion === 'identificar') out = { ok: true, data: identificar(d.pin) };
    else if (d.accion === 'marcar') out = { ok: true, data: marcar(d.pin, d.tipo) };
    else if (d.accion === 'parte') out = { ok: true, data: guardarParte(d.pin, d.datos || {}) };
    else if (d.accion === 'leido') out = { ok: true, data: marcarLeido(d.pin, d.fila) };
    else throw new Error('Acción inválida.');
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Valida el PIN y devuelve nombre, estado, tramos de hoy y horas del mes. */
function identificar(pin) {
  const nombre = validarPin_(pin);
  const r = info_(nombre);
  // Compañeros (para elegir quién recibe el turno) y último parte (para leer al llegar)
  const pines = JSON.parse(PropertiesService.getScriptProperties().getProperty('PINES') || '{}');
  r.companeros = Object.keys(pines).map(function (p) { return pines[p]; })
    .filter(function (n, i, a) { return n !== nombre && a.indexOf(n) === i; });
  try { r.ultimoParte = ultimoParte_(); } catch (e) { r.ultimoParte = null; r.errorParte = e.message; }
  return r;
}

/* ---------- Parte de turno ---------- */

function hojaParte_() {
  if (!ID_GESTION) throw new Error('Falta conectar la planilla de gestión (ID_GESTION).');
  const sh = SpreadsheetApp.openById(ID_GESTION).getSheetByName(HOJA_PARTE);
  if (!sh) throw new Error('No encuentro la pestaña "' + HOJA_PARTE + '" en la planilla de gestión.');
  return sh;
}

/** Nombre del turno como figura en la planilla de gestión, ej. "Tarde (16 a 20)". */
function turnoAhora_(d) {
  const hm = Utilities.formatDate(d, TZ, 'HH:mm').split(':');
  const m = Number(hm[0]) * 60 + Number(hm[1]);
  for (let i = 0; i < TURNOS.length; i++) {
    const ini = aMin_(TURNOS[i].inicio), fin = aMin_(TURNOS[i].fin);
    if (m >= ini - 120 && m <= fin + 120) {
      return TURNOS[i].nombre + ' (' + Number(TURNOS[i].inicio.split(':')[0]) + ' a ' + Number(TURNOS[i].fin.split(':')[0]) + ')';
    }
  }
  return 'Otro horario';
}

/** Texto seguro para una celda: recorta y evita que se tome como fórmula. */
function texto_(s) {
  s = String(s || '').trim().slice(0, 1500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function guardarParte(pin, d) {
  const nombre = validarPin_(pin);
  if (!String(d.hizo || '').trim() && !String(d.pendiente || '').trim()) {
    throw new Error('Completá al menos qué hiciste o qué quedó pendiente.');
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = hojaParte_();
    const n = Math.max(sh.getLastRow() - 1, 1);
    const colA = sh.getRange(2, 1, n, 1).getValues();
    let fila = -1;
    for (let i = 0; i < colA.length; i++) { if (colA[i][0] === '') { fila = i + 2; break; } }
    if (fila < 0) fila = sh.getLastRow() + 1;
    const ahora = new Date();
    sh.getRange(fila, 1, 1, 9).setValues([[fechaSola_(ahora), turnoAhora_(ahora), nombre, texto_(d.recibe),
      texto_(d.hizo), texto_(d.pendiente), texto_(d.impresiones), texto_(d.caja), texto_(d.novedades)]]);
    sh.getRange(fila, 1).setNumberFormat('dd/mm/yyyy');
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { mensaje: 'Parte de turno guardado. ¡Gracias, ' + nombre + '!' };
}

/** El que llega confirma que leyó el último parte: se tilda "Leído por quien recibe" (columna J). */
function marcarLeido(pin, fila) {
  const nombre = validarPin_(pin);
  const sh = hojaParte_();
  fila = Number(fila);
  if (!(fila >= 2 && fila <= sh.getLastRow()) || sh.getRange(fila, 1).getValue() === '') throw new Error('No encuentro ese parte.');
  sh.getRange(fila, 10).setValue(true);
  return { mensaje: 'Listo, ' + nombre + '. ¡Buen turno!' };
}

/** El último parte cargado (para que lo lea el que llega). */
function ultimoParte_() {
  const sh = hojaParte_();
  const ultima = sh.getLastRow();
  if (ultima < 2) return null;
  // La columna J tiene casillas en muchas filas vacías: se busca la última fila con Fecha (columna A)
  const colA = sh.getRange(2, 1, ultima - 1, 1).getValues();
  let fila = 0;
  for (let i = colA.length - 1; i >= 0; i--) { if (colA[i][0] !== '') { fila = i + 2; break; } }
  if (!fila) return null;
  const ini = fila;
  const filas = sh.getRange(fila, 1, 1, 9).getDisplayValues();
  const leido = sh.getRange(fila, 10).getValue() === true;
  for (let i = filas.length - 1; i >= 0; i--) {
    const f = filas[i];
    if (f[0] !== '') {
      return { fila: ini + i, fecha: f[0], turno: f[1], entrega: f[2], recibe: f[3], hizo: f[4], pendiente: f[5],
        impresiones: f[6], caja: f[7], novedades: f[8], leido: leido };
    }
  }
  return null;
}

/** tipo: 'ingreso' | 'salida' */
function marcar(pin, tipo) {
  const nombre = validarPin_(pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let mensaje;
  try {
    const ahora = new Date();
    const hora = Utilities.formatDate(ahora, TZ, 'HH:mm');
    const sh = hoja_(HOJA_JORNADAS);
    let fila = filaAbierta_(sh, nombre);

    // Si al marcar "Ingresé" tiene un tramo abierto de un turno que ya terminó (ej. no marcó la salida
    // a la mañana), ese tramo se cierra a la hora de fin de su turno.
    if (fila) {
      const ingresoPrevio = sh.getRange(fila, 3).getValue();
      const finPrevio = finTurno_(ingresoPrevio);
      if (tipo === 'ingreso' && finPrevio && ahora > finPrevio) {
        asegurarColumnaTarde_();
        cerrarAutomatico_(sh, fila, ingresoPrevio);
        fila = null;
      } else if ((ahora - ingresoPrevio) / 3600000 > MAX_HORAS_TRAMO) {
        asegurarColumnaTarde_();
        if (!cerrarAutomatico_(sh, fila, ingresoPrevio)) marcarSinSalida_(sh, fila);
        fila = null;
      }
    }

    if (tipo === 'ingreso') {
      if (fila) {
        const desde = Utilities.formatDate(sh.getRange(fila, 3).getValue(), TZ, 'HH:mm');
        throw new Error('Ya marcaste ingreso a las ' + desde + '. Si te vas, tocá "Me fui".');
      }
      const tarde = minutosTarde_(ahora);
      sh.appendRow([fechaSola_(ahora), nombre, ahora, '', '', tarde || '']);
      const r = sh.getLastRow();
      sh.getRange(r, 1).setNumberFormat('dd/mm/yyyy');
      sh.getRange(r, 3, 1, 2).setNumberFormat('HH:mm');
      sh.getRange(r, 5).setNumberFormat('[h]:mm');
      if (tarde) sh.getRange(r, 6).setBackground('#ffe3c2');
      mensaje = 'Ingreso registrado a las ' + hora; // la llegada tarde solo queda en la planilla
    } else if (tipo === 'salida') {
      if (!fila) throw new Error('No tenés un ingreso abierto. Tocá "Ingresé" primero.');
      const ingreso = sh.getRange(fila, 3).getValue();
      sh.getRange(fila, 4).setValue(ahora).setNumberFormat('HH:mm');
      sh.getRange(fila, 5).setValue((ahora - ingreso) / 86400000).setNumberFormat('[h]:mm');
      mensaje = 'Salida registrada a las ' + hora;
    } else {
      throw new Error('Acción inválida.');
    }

    const log = hoja_(HOJA_LOG);
    log.appendRow([ahora, nombre, tipo === 'ingreso' ? 'Ingresó' : 'Se fue']);
    log.getRange(log.getLastRow(), 1).setNumberFormat('dd/mm/yyyy HH:mm:ss');

    if (tipo === 'salida') recalcularResumen();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const r = info_(nombre);
  r.mensaje = mensaje;
  return r;
}

/* ---------- Cálculos ---------- */

/** Redondea una duración (ms) a enteros o medias horas según MIN_REDONDEO_ARRIBA. */
/** Minutos de llegada tarde para un ingreso (0 si llegó a horario o dentro de la tolerancia). */
function minutosTarde_(ing) {
  const hm = Utilities.formatDate(ing, TZ, 'HH:mm').split(':');
  const m = Number(hm[0]) * 60 + Number(hm[1]);
  for (let i = 0; i < TURNOS.length; i++) {
    const ini = aMin_(TURNOS[i].inicio), fin = aMin_(TURNOS[i].fin);
    if (m >= ini - 120 && m < fin) {
      const t = m - ini;
      return t > MIN_TOLERANCIA ? t : 0;
    }
  }
  return 0;
}

function aMin_(s) {
  const p = s.split(':');
  return Number(p[0]) * 60 + Number(p[1]);
}

/** Convierte lo que hay en una celda de hora en fecha completa (si se escribió solo la hora, usa el día de la fila). */
function aFecha_(valor, texto, dia) {
  if (!(valor instanceof Date)) return null;
  if (valor.getFullYear() >= 1900) return valor;
  const hm = String(texto).match(/(\d{1,2}):(\d{2})/);
  if (!hm || !(dia instanceof Date)) return null;
  const d = Utilities.formatDate(dia, TZ, 'yyyy-MM-dd') + 'T' + ('0' + hm[1]).slice(-2) + ':' + hm[2] + ':00';
  return new Date(d + Utilities.formatDate(dia, TZ, 'XXX'));
}

/** Agrega el encabezado de la columna F en "Tramos" si la hoja es de antes. */
function asegurarColumnaTarde_() {
  const sh = hoja_(HOJA_JORNADAS);
  if (sh.getRange(1, 6).getValue() === '') {
    sh.getRange(1, 6).setValue('Llegó tarde (min)')
      .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    sh.setColumnWidth(6, 150);
  }
  if (sh.getRange(1, 7).getValue() === '') {
    sh.getRange(1, 7).setValue('Observación')
      .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    sh.setColumnWidth(7, 260);
  }
}

/** Recalcula la columna "Llegó tarde (min)" (por si se corrigió un ingreso a mano) y devuelve las llegadas tarde. */
function tardanzas_() {
  const sh = hoja_(HOJA_JORNADAS);
  asegurarColumnaTarde_();
  const n = sh.getLastRow() - 1;
  const lista = [];
  if (n < 1) return lista;
  const datos = sh.getRange(2, 1, n, 3).getValues();
  const textos = sh.getRange(2, 3, n, 1).getDisplayValues();
  const col = datos.map(function (f, i) {
    const ing = aFecha_(f[2], textos[i][0], f[0]);
    if (!ing) return [''];
    const t = minutosTarde_(ing);
    if (t) lista.push({ mes: Utilities.formatDate(ing, TZ, 'yyyy-MM'), nombre: f[1], min: t });
    return [t || ''];
  });
  sh.getRange(2, 6, n, 1).setValues(col)
    .setBackgrounds(col.map(function (c) { return [c[0] ? '#ffe3c2' : null]; }));
  return lista;
}

/** Valor de la hora por empleado, de la hoja "Valor hora". */
function valoresHora_() {
  const sh = hoja_(HOJA_VALORES);
  const n = sh.getLastRow() - 1;
  const r = {};
  if (n < 1) return r;
  sh.getRange(2, 1, n, 2).getValues().forEach(function (f) {
    if (f[0] !== '') r[String(f[0]).trim()] = Number(f[1]) || 0;
  });
  return r;
}

function redondear_(ms) {
  const min = Math.round(ms / 60000);
  let medias = Math.floor(min / 30);
  const resto = min % 30;
  if (resto > 0 && 30 - resto <= MIN_REDONDEO_ARRIBA) medias++;
  return medias / 2;
}

/** Suma los tramos cerrados por día y empleado. */
function dias_() {
  const sh = hoja_(HOJA_JORNADAS);
  const n = sh.getLastRow() - 1;
  const dias = {};
  if (n < 1) return dias;
  const textos = sh.getRange(2, 4, n, 1).getDisplayValues(); // "Salida" tal como se ve (HH:mm)
  const textosIng = sh.getRange(2, 3, n, 1).getDisplayValues(); // "Ingreso" tal como se ve
  sh.getRange(2, 1, n, 4).getValues().forEach(function (f, i) {
    // Ingreso cargado a mano escribiendo solo la hora (ej. 9:00): se toma el día de la columna Fecha
    const ing = aFecha_(f[2], textosIng[i][0], f[0]);
    let sal = f[3];
    if (!(ing instanceof Date) || !(sal instanceof Date)) return; // abiertos o SIN MARCAR no suman
    // Salida corregida a mano escribiendo solo la hora (ej. 20:00): se toma el mismo día del ingreso
    if (sal.getFullYear() < 1900) {
      const hm = String(textos[i][0]).match(/(\d{1,2}):(\d{2})/);
      if (!hm) return;
      const dia = Utilities.formatDate(ing, TZ, 'yyyy-MM-dd') + 'T' + ('0' + hm[1]).slice(-2) + ':' + hm[2] + ':00';
      sal = new Date(dia + Utilities.formatDate(ing, TZ, 'XXX'));
    }
    if (sal <= ing) return;
    const dia = Utilities.formatDate(ing, TZ, 'yyyy-MM-dd');
    const k = dia + '|' + f[1];
    if (!dias[k]) dias[k] = { dia: dia, nombre: f[1], ms: 0, tramos: 0 };
    dias[k].ms += sal - ing;
    dias[k].tramos++;
  });
  return dias;
}

/** Reescribe las hojas "Resumen diario" y "Resumen mensual". */
function recalcularResumen() {
  const dias = dias_();
  const lista = Object.keys(dias).map(function (k) { return dias[k]; })
    .sort(function (a, b) { return a.dia === b.dia ? (a.nombre < b.nombre ? -1 : 1) : (a.dia < b.dia ? -1 : 1); });

  // Diario
  const diario = hoja_(HOJA_DIARIO);
  limpiar_(diario, 5);
  if (lista.length) {
    diario.getRange(2, 1, lista.length, 5).setValues(lista.map(function (d) {
      return [diaADate_(d.dia), d.nombre, d.tramos, d.ms / 86400000, redondear_(d.ms)];
    }));
    diario.getRange(2, 1, lista.length, 1).setNumberFormat('dd/mm/yyyy');
    diario.getRange(2, 4, lista.length, 1).setNumberFormat('[h]:mm');
    diario.getRange(2, 5, lista.length, 1).setNumberFormat('0.0');
  }

  // Mensual
  const meses = {};
  lista.forEach(function (d) {
    const k = d.dia.slice(0, 7) + '|' + d.nombre;
    if (!meses[k]) meses[k] = { mes: d.dia.slice(0, 7), nombre: d.nombre, dias: 0, horas: 0, tardes: 0, minTarde: 0 };
    meses[k].dias++;
    meses[k].horas += redondear_(d.ms);
  });
  tardanzas_().forEach(function (t) {
    const k = t.mes + '|' + t.nombre;
    if (!meses[k]) meses[k] = { mes: t.mes, nombre: t.nombre, dias: 0, horas: 0, tardes: 0, minTarde: 0 };
    meses[k].tardes++;
    meses[k].minTarde += t.min;
  });
  const valores = valoresHora_();
  // Un bloque por mes (el más reciente arriba):
  //   HORAS TOTALES EN EL MES DE DICIEMBRE 2026
  //   Empleado | Días trabajados | Horas totales
  //   Juan     | 20              | 160
  const porMes = {};
  Object.keys(meses).forEach(function (k) {
    const m = meses[k];
    (porMes[m.mes] = porMes[m.mes] || []).push(m);
  });
  const mensual = hoja_(HOJA_MENSUAL);
  mensual.clear();
  mensual.getRange(1, 1, mensual.getMaxRows(), mensual.getMaxColumns()).breakApart();
  mensual.setFrozenRows(0);
  mensual.setColumnWidth(1, 220);
  mensual.setColumnWidths(2, 6, 140);

  let fila = 1;
  Object.keys(porMes).sort().reverse().forEach(function (mes) {
    const nombreMes = MESES[Number(mes.slice(5, 7)) - 1].toUpperCase() + ' ' + mes.slice(0, 4);
    mensual.getRange(fila, 1, 1, 7).merge()
      .setValue('HORAS TOTALES EN EL MES DE ' + nombreMes)
      .setFontWeight('bold').setFontSize(12)
      .setBackground('#1f3a5f').setFontColor('#ffffff');
    mensual.getRange(fila + 1, 1, 1, 7)
      .setValues([['Empleado', 'Días trabajados', 'Horas totales', 'Llegadas tarde', 'Minutos tarde', 'Valor hora', 'A pagar']])
      .setFontWeight('bold').setBackground('#dde5ef');
    const empleados = porMes[mes].sort(function (a, b) { return a.nombre < b.nombre ? -1 : 1; });
    mensual.getRange(fila + 2, 1, empleados.length, 7)
      .setValues(empleados.map(function (m) {
        const vh = valores[m.nombre] || 0;
        return [m.nombre, m.dias, m.horas, m.tardes, m.minTarde, vh, m.horas * vh];
      }));
    mensual.getRange(fila + 2, 3, empleados.length, 1).setNumberFormat('0.0').setFontWeight('bold');
    mensual.getRange(fila + 2, 6, empleados.length, 2).setNumberFormat('$ #,##0');
    mensual.getRange(fila + 2, 7, empleados.length, 1).setFontWeight('bold');
    const totalPagar = empleados.reduce(function (s, m) { return s + m.horas * (valores[m.nombre] || 0); }, 0);
    mensual.getRange(fila + 2 + empleados.length, 6, 1, 2)
      .setValues([['Total', totalPagar]]).setFontWeight('bold');
    mensual.getRange(fila + 2 + empleados.length, 7).setNumberFormat('$ #,##0');
    fila += empleados.length + 4; // fila de total y fila en blanco entre meses
  });
}

/** Datos que ve el empleado en la pantalla. */
function info_(nombre) {
  const ahora = new Date();
  const hoy = Utilities.formatDate(ahora, TZ, 'yyyy-MM-dd');
  const mes = hoy.slice(0, 7);

  let horasMes = 0, diasMes = 0;
  const dias = dias_();
  Object.keys(dias).forEach(function (k) {
    const d = dias[k];
    if (d.nombre === nombre && d.dia.slice(0, 7) === mes) {
      horasMes += redondear_(d.ms);
      diasMes++;
    }
  });

  // Tramos de hoy
  const sh = hoja_(HOJA_JORNADAS);
  const ultima = sh.getLastRow();
  const tramosHoy = [];
  let adentro = false, desde = null;
  if (ultima >= 2) {
    const ini = Math.max(2, ultima - 100);
    sh.getRange(ini, 1, ultima - ini + 1, 4).getValues().forEach(function (f) {
      if (f[1] !== nombre || !(f[2] instanceof Date)) return;
      if (Utilities.formatDate(f[2], TZ, 'yyyy-MM-dd') !== hoy) return;
      const e = Utilities.formatDate(f[2], TZ, 'HH:mm');
      if (f[3] instanceof Date) {
        tramosHoy.push(e + ' a ' + Utilities.formatDate(f[3], TZ, 'HH:mm'));
      } else if (f[3] === '') {
        tramosHoy.push(e + ' a (en curso)');
      }
    });
    const fila = filaAbierta_(sh, nombre);
    if (fila) {
      adentro = true;
      desde = Utilities.formatDate(sh.getRange(fila, 3).getValue(), TZ, 'HH:mm');
    }
  }

  const m = Number(mes.slice(5, 7)) - 1;
  return {
    nombre: nombre,
    adentro: adentro,
    desde: desde,
    tramosHoy: tramosHoy,
    horasMes: horasMes,
    diasMes: diasMes,
    mesTexto: MESES[m] + ' ' + mes.slice(0, 4)
  };
}

/* ---------- Internos ---------- */

function validarPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fallos = Number(cache.get('fallos') || 0);
  if (fallos >= MAX_INTENTOS_FALLIDOS) {
    throw new Error('Demasiados PIN incorrectos seguidos. Probá de nuevo en ' + MINUTOS_BLOQUEO + ' minutos.');
  }
  const pines = JSON.parse(PropertiesService.getScriptProperties().getProperty('PINES') || '{}');
  const nombre = pines[String(pin || '').trim()];
  if (!nombre) {
    cache.put('fallos', String(fallos + 1), MINUTOS_BLOQUEO * 60);
    throw new Error('PIN incorrecto.');
  }
  if (fallos) cache.remove('fallos'); // un PIN correcto borra los errores anteriores de cualquiera
  return nombre;
}

/** Fila del tramo abierto (con ingreso y sin salida) del empleado, o null. */
function filaAbierta_(sh, nombre) {
  const ultima = sh.getLastRow();
  if (ultima < 2) return null;
  const desde = Math.max(2, ultima - 300);
  const datos = sh.getRange(desde, 2, ultima - desde + 1, 3).getValues(); // B:D
  for (let i = datos.length - 1; i >= 0; i--) {
    if (datos[i][0] === nombre) return datos[i][2] === '' ? desde + i : null;
  }
  return null;
}

function fechaSola_(d) {
  return diaADate_(Utilities.formatDate(d, TZ, 'yyyy-MM-dd'));
}

function diaADate_(s) {
  const p = s.split('-');
  return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
}

function limpiar_(sh, cols) {
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, cols).clearContent();
}

function hoja_(nombre) {
  const ss = libro_();
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    const enc = {};
    enc[HOJA_JORNADAS] = ['Fecha', 'Empleado', 'Ingreso', 'Salida', 'Horas del tramo', 'Llegó tarde (min)', 'Observación'];
    enc[HOJA_DIARIO] = ['Fecha', 'Empleado', 'Tramos', 'Horas reales', 'Horas redondeadas'];
    enc[HOJA_MENSUAL] = ['Mes', 'Empleado', 'Días trabajados', 'Horas redondeadas'];
    enc[HOJA_LOG] = ['Fecha y hora', 'Empleado', 'Acción'];
    enc[HOJA_VALORES] = ['Empleado', 'Valor hora ($)'];
    const e = enc[nombre];
    sh.getRange(1, 1, 1, e.length).setValues([e])
      .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, e.length, 150);
  }
  return sh;
}
