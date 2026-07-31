/**
 * RESUMEN SEMANAL POR EMAIL — Reporte Semanal de Supervisores
 *
 * Corre todos los lunes a las 8:00 (disparador semanal) y envía a cada
 * responsable un email con el resumen de SUS servicios: quién reportó y
 * quién no, urgencias, avisos de cobro, ausencias, faltantes de MP,
 * cambios de menú, envíos y checklist incompleto.
 *
 * Lee la hoja "Reportes" con las columnas que escribe codigo.gs:
 * Fecha, Supervisor, Servicio, Novedades, Pendientes, Ausencias, PAE,
 * Urgencias, Cobros, Semana, PAEServicio, PAENovedades, FaltanteMP,
 * FaltanteMPDetalle, CambioMenu, CambioMenuDetalle, EnviosCoordinar,
 * EnviosPendientes, Checklist, CierreMes.
 *
 * INSTALACIÓN (una sola vez):
 *   1. Ejecutar "probarResumen" → autorizar permisos → llegan los emails de prueba.
 *   2. Ejecutar "crearDisparador" → queda programado todos los lunes 8:00.
 *   (Verificar en Configuración del proyecto que la zona horaria sea America/Montevideo.)
 */

const CONFIG = {
  responsables: [
    {
      nombre: 'Anto',
      email: 'akatzformoso@gmail.com',
      servicios: ['Ansina', 'Liceo 6 TBO', 'Liceo 4 TBO', 'Rivera', 'Vichadero',
                  'Tranqueras', 'San Gregorio', 'La Paloma', 'Paso de los Toros'],
    },
    {
      nombre: 'Ximena',
      email: 'ximenaboragno@gmail.com',
      servicios: ['Liceo 4 Melo', 'Liceo 5 Melo', 'UTU Melo', 'Liceo Treinta y Tres',
                  'Liceo Santa Clara', 'Liceo Cerro Chato', 'Liceo Pintadito',
                  'Liceo Young 2', 'Liceo San Javier'],
    },
  ],
  // Se incluyen los reportes enviados dentro de esta ventana de días
  // (9 días cubre de viernes a lunes con margen para rezagados).
  diasVentana: 9,
  nombreHoja: 'Reportes',
};

// Supervisores para el recordatorio del viernes (email + servicios a su cargo
// + a quién va la copia). Rivera, Vichadero y Tranqueras quedan fuera hasta
// que tengan supervisor asignado.
const SUPERVISORES = [
  { nombre: 'Carla Mora', email: 'cmora@ble.com.uy',
    servicios: ['Ansina', 'Liceo 6 TBO', 'Liceo 4 TBO'], copia: 'akatzformoso@gmail.com' },
  { nombre: 'Martina Bentancor', email: 'mbentancor@ble.com.uy',
    servicios: ['San Gregorio', 'La Paloma', 'Paso de los Toros'], copia: 'akatzformoso@gmail.com' },
  { nombre: 'Héctor Dutra', email: 'hdutra@ble.com.uy',
    servicios: ['Liceo 4 Melo', 'Liceo 5 Melo', 'UTU Melo'], copia: 'ximenaboragno@gmail.com' },
  { nombre: 'Juan Pablo Gruenbergue', email: 'jpgruenbergue@ble.com.uy',
    servicios: ['Liceo Treinta y Tres', 'Liceo Santa Clara', 'Liceo Cerro Chato'], copia: 'ximenaboragno@gmail.com' },
  { nombre: 'Mariana Cannosa', email: 'mcanosa@ble.com.uy',
    servicios: ['Liceo Pintadito'], copia: 'ximenaboragno@gmail.com' },
  { nombre: 'Lucía Machado', email: 'lmachado@ble.com.uy',
    servicios: ['Liceo Young 2', 'Liceo San Javier'], copia: 'ximenaboragno@gmail.com' },
];

/**
 * RECORDATORIO DEL VIERNES — corre los viernes a las 17:00.
 * Avisa a cada supervisor qué servicios suyos aún no reportaron esta semana,
 * con copia a su coordinadora.
 */
function recordatorioViernes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(CONFIG.nombreHoja) || ss.getSheets()[0];
  const datos = hoja.getDataRange().getValues();
  if (datos.length < 1) return;

  const headers = datos[0].map(h => normalizar(h));
  const colServicio = headers.indexOf('servicio');
  const colFecha = headers.indexOf('fecha');
  if (colServicio === -1 || colFecha === -1) return;

  // Lunes de esta semana a las 00:00
  const ahora = new Date();
  const lunes = new Date(ahora);
  lunes.setDate(ahora.getDate() - ((ahora.getDay() + 6) % 7));
  lunes.setHours(0, 0, 0, 0);

  const reportados = {};
  for (let i = 1; i < datos.length; i++) {
    const f = parsearFecha(datos[i][colFecha]);
    if (f && f >= lunes) reportados[String(datos[i][colServicio]).trim()] = true;
  }

  SUPERVISORES.forEach(s => {
    if (s.email.indexOf('@') === -1) return;
    const faltan = s.servicios.filter(x => !reportados[x]);
    if (!faltan.length) return;
    MailApp.sendEmail({
      to: s.email,
      cc: s.copia,
      subject: '⏰ Recordatorio: Reporte Semanal pendiente',
      htmlBody: '<div style="font-family:Segoe UI,Arial,sans-serif;color:#1f2937;max-width:560px">'
        + '<p>Hola ' + escaparHtml(s.nombre.split(' ')[0]) + ',</p>'
        + '<p>Todavía no recibimos tu Reporte Semanal de:</p>'
        + '<ul>' + faltan.map(x => '<li><b>' + escaparHtml(x) + '</b></li>').join('') + '</ul>'
        + '<p>Completalo antes del cierre del día acá 👉 '
        + '<a href="https://akatzformoso.github.io/reporte-semanal/">Formulario de Reporte Semanal</a></p>'
        + '<p style="font-size:12px;color:#6b7280">Mensaje automático del Sistema de Reporte Semanal.</p></div>',
    });
  });
}

// ============================================================
// RECORDATORIO DE CIERRE DE MES — último día hábil, 8:00 AM
// Editá esta lista con las tareas que deben quedar cerradas:
const TAREAS_CIERRE = [
  'Enviar los anexos del mes',
  'Enviar los consumos del mes',
  'Dejar todas las facturas del mes cargadas',
  'Stock y correcciones de OC al día',
];

function recordatorioCierreMes() {
  if (!esUltimoDiaHabil(new Date())) return; // los demás días no hace nada
  const lista = TAREAS_CIERRE.map(t => '<li><b>' + escaparHtml(t) + '</b></li>').join('');
  SUPERVISORES.forEach(s => {
    if (s.email.indexOf('@') === -1) return;
    MailApp.sendEmail({
      to: s.email,
      cc: s.copia,
      subject: '📅 Hoy es cierre de mes — tareas que deben quedar cerradas',
      htmlBody: '<div style="font-family:Segoe UI,Arial,sans-serif;color:#1f2937;max-width:560px">'
        + '<p>Hola ' + escaparHtml(s.nombre.split(' ')[0]) + ',</p>'
        + '<p>Hoy es el <b>último día hábil del mes</b>. Antes del cierre del día tienen que quedar completas:</p>'
        + '<ul>' + lista + '</ul>'
        + '<p>Acordate también de marcar "Cierre de mes: Sí" en tu Reporte Semanal de esta semana.</p>'
        + '<p style="font-size:12px;color:#6b7280">Mensaje automático del Sistema de Reporte Semanal.</p></div>',
    });
  });
}

function esUltimoDiaHabil(d) {
  const dow = d.getDay();
  if (dow === 0 || dow === 6) return false; // sábado o domingo no son hábiles
  const y = d.getFullYear(), m = d.getMonth();
  const ultimoDia = new Date(y, m + 1, 0).getDate();
  for (let dia = d.getDate() + 1; dia <= ultimoDia; dia++) {
    const dw = new Date(y, m, dia).getDay();
    if (dw !== 0 && dw !== 6) return false; // queda otro día hábil este mes
  }
  return true;
}

/** Programa el chequeo diario de las 8:00 (solo envía el último día hábil). */
function crearDisparadorCierreMes() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'recordatorioCierreMes') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('recordatorioCierreMes')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();
}

/** Programa el recordatorio automático todos los viernes entre las 17:00 y las 18:00. */
function crearDisparadorViernes() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'recordatorioViernes') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('recordatorioViernes')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(17)
    .create();
}

// ============================================================

function enviarResumenSemanal() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hoja = ss.getSheetByName(CONFIG.nombreHoja) || ss.getSheets()[0];
  const datos = hoja.getDataRange().getValues();
  if (datos.length < 2) return;

  // Mapear columnas por nombre de encabezado (tolerante a mayúsculas/espacios)
  const headers = datos[0].map(h => normalizar(h));
  const col = nombre => headers.indexOf(normalizar(nombre));
  if (col('servicio') === -1) {
    MailApp.sendEmail(CONFIG.responsables[0].email, '⚠️ Resumen semanal: error de configuración',
      'No se encontró la columna "Servicio" en la hoja. Encabezados: ' + datos[0].join(' | '));
    return;
  }
  const val = (fila, nombre) => {
    const c = col(nombre);
    if (c === -1) return '';
    const v = fila[c];
    if (v instanceof Date && !isNaN(v)) {
      return Utilities.formatDate(v, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    }
    return String(v || '').trim();
  };

  // Filtrar filas de la última semana (por fecha de envío = columna Fecha)
  const ahora = new Date();
  const limite = new Date(ahora.getTime() - CONFIG.diasVentana * 24 * 60 * 60 * 1000);
  const filas = [];
  for (let i = 1; i < datos.length; i++) {
    const f = parsearFecha(datos[i][col('fecha')]);
    // Si la fecha no se puede leer, se incluye igual (mejor de más que de menos)
    if (!f || f >= limite) filas.push(datos[i]);
  }

  CONFIG.responsables.forEach(resp => {
    if (resp.email.indexOf('@') === -1) return; // email sin completar
    const propias = filas.filter(fila => resp.servicios.indexOf(val(fila, 'servicio')) !== -1);
    const html = armarHtml(resp, propias, val);
    MailApp.sendEmail({
      to: resp.email,
      subject: '📋 Resumen semanal de reportes — ' + Utilities.formatDate(ahora, Session.getScriptTimeZone(), 'dd/MM/yyyy'),
      htmlBody: html,
    });
  });
}

function armarHtml(resp, filas, val) {
  const reportaron = {};
  filas.forEach(f => { reportaron[val(f, 'servicio')] = f; });
  const sinReporte = resp.servicios.filter(s => !reportaron[s]);

  let h = '<div style="font-family:Segoe UI,Arial,sans-serif;max-width:640px;color:#1f2937">';
  h += '<h2 style="color:#1e3a5f">📋 Resumen semanal — servicios de ' + resp.nombre + '</h2>';

  // Quién reportó / quién no
  h += seccion('✅ Reportaron (' + Object.keys(reportaron).length + ' de ' + resp.servicios.length + ')');
  h += '<ul>' + Object.keys(reportaron).map(s => {
    const f = reportaron[s];
    const semana = val(f, 'semana') || val(f, 'fecha');
    return '<li><b>' + s + '</b> — ' + val(f, 'supervisor') + ' (semana ' + semana + ')</li>';
  }).join('') + '</ul>';
  if (sinReporte.length) {
    h += seccion('❌ Sin reporte');
    h += '<ul style="color:#dc2626">' + sinReporte.map(s => '<li><b>' + s + '</b></li>').join('') + '</ul>';
  }

  // Secciones de contenido (solo aparecen si hay algo para mostrar)
  h += bloque('🚨 Urgencias', filas, val, 'urgencias', '#dc2626');
  h += bloque('💰 Avisos de cobro / inconsistencias salariales', filas, val, 'cobros', '#d97706');
  h += bloque('👥 Ausencias', filas, val, 'ausencias');
  h += bloqueCondicional('⚠️ Faltante de materia prima (OC vs factura)', filas, val, 'faltantemp', 'faltantempdetalle');
  h += bloqueCondicional('🍽 Cambios de menú', filas, val, 'cambiomenu', 'cambiomenudetalle');
  h += bloque('📦 Envíos a coordinar', filas, val, 'envioscoordinar');
  h += bloque('📬 Envíos pendientes de entrega', filas, val, 'enviospendientes');

  // Visita PAE (Sí/No + servicio visitado + novedades)
  const conPAE = filas.filter(f => val(f, 'pae') === 'Sí');
  if (conPAE.length) {
    h += seccion('🏥 Visita PAE Media');
    conPAE.forEach(f => {
      const lugar = val(f, 'paeservicio');
      const det = val(f, 'paenovedades');
      h += '<p><b>' + val(f, 'servicio') + ':</b> ' + (lugar ? 'visita en ' + escaparHtml(lugar) + '. ' : '')
        + escaparHtml(det || '(sin detalle)').replace(/\n/g, '<br>') + '</p>';
    });
  }

  // Checklist incompleto
  const conPendientes = filas.filter(f => (val(f, 'checklist').match(/⬜/g) || []).length > 0);
  if (conPendientes.length) {
    h += seccion('☑️ Checklist con ítems sin completar');
    conPendientes.forEach(f => {
      const faltan = val(f, 'checklist').split('\n').filter(l => l.indexOf('⬜') !== -1)
        .map(l => l.replace('⬜', '').trim());
      h += '<p><b>' + val(f, 'servicio') + ':</b> ' + escaparHtml(faltan.join(' · ')) + '</p>';
    });
  }
  h += bloque('📅 Cierre de mes', filas, val, 'cierremes');

  // Novedades y pendientes
  h += bloque('📣 Novedades', filas, val, 'novedades');
  h += bloque('🗂 Pendientes para la próxima semana', filas, val, 'pendientes');

  // Cronograma: es UNO por supervisor (lo carga en cualquiera de sus reportes),
  // así que se agrupa por supervisor y se toma el primero con contenido.
  const cronPorSup = {};
  const supsSemana = {};
  filas.forEach(f => {
    const sup = val(f, 'supervisor') || '(sin nombre)';
    supsSemana[sup] = true;
    if (!cronPorSup[sup] && tieneContenido(val(f, 'cronograma'))) cronPorSup[sup] = val(f, 'cronograma');
  });
  const sinCron = Object.keys(supsSemana).filter(s => !cronPorSup[s]);
  if (Object.keys(cronPorSup).length || sinCron.length) {
    h += seccion('🗓 Cronograma próxima semana (por supervisor)');
    Object.keys(cronPorSup).forEach(sup => {
      h += '<p><b>' + escaparHtml(sup) + ':</b><br>' + escaparHtml(cronPorSup[sup]).replace(/\n/g, '<br>') + '</p>';
    });
    if (sinCron.length) {
      h += '<p style="color:#dc2626"><b>❗ Sin cronograma esta semana:</b> ' + sinCron.map(escaparHtml).join(', ') + '</p>';
    }
  }

  h += '<hr style="border:none;border-top:1px solid #e5e7eb;margin-top:24px">';
  h += '<p style="font-size:12px;color:#6b7280">Generado automáticamente desde la planilla de reportes semanales.</p></div>';
  return h;
}

// --- helpers de armado ---

function seccion(titulo) {
  return '<h3 style="color:#1e3a5f;border-left:4px solid #2e6da4;padding-left:10px;margin-top:22px">' + titulo + '</h3>';
}

function tieneContenido(texto) {
  const t = String(texto || '').trim();
  if (!t) return false;
  const vacios = ['sin ', '(sin', '(no indicado)', '(no respondido)', 'no aplica', 'no es cierre', '—', '-'];
  const tl = t.toLowerCase();
  return !vacios.some(v => tl.indexOf(v) === 0);
}

function bloque(titulo, filas, val, campo, color) {
  const con = filas.filter(f => tieneContenido(val(f, campo)));
  if (!con.length) return '';
  let h = seccion(titulo);
  con.forEach(f => {
    h += '<p' + (color ? ' style="color:' + color + '"' : '') + '><b>' + val(f, 'servicio') + ':</b><br>'
      + escaparHtml(val(f, campo)).replace(/\n/g, '<br>') + '</p>';
  });
  return h;
}

function bloqueCondicional(titulo, filas, val, campoSiNo, campoDetalle) {
  const con = filas.filter(f => val(f, campoSiNo) === 'Sí');
  if (!con.length) return '';
  let h = seccion(titulo);
  con.forEach(f => {
    h += '<p><b>' + val(f, 'servicio') + ':</b> '
      + escaparHtml(val(f, campoDetalle) || '(sin detalle)').replace(/\n/g, '<br>') + '</p>';
  });
  return h;
}

function normalizar(s) {
  return String(s || '').trim().toLowerCase().replace(/\s+/g, '');
}

function escaparHtml(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function parsearFecha(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  const m = String(v || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12);
  return null;
}

// ============================================================
// EJECUTAR UNA VEZ CADA UNA:

/** Envía los resúmenes AHORA con los datos de la última semana (para probar). */
function probarResumen() {
  enviarResumenSemanal();
}

/** Programa el envío automático todos los lunes entre las 8:00 y las 9:00. */
function crearDisparador() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'enviarResumenSemanal') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('enviarResumenSemanal')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(8)
    .create();
}
