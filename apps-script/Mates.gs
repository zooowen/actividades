/**
 * Matemáticas · hoja de notas independiente (5.º DUAL)
 * Recoge SOLO los resultados de las actividades de matemáticas (fichas de refuerzo, Reto de multiplicar, Taller de divisiones).
 * No depende de la hoja «Seis actividades diarias». Solo guarda CÓDIGOS de alumno, nunca nombres.
 *
 * Instalación (una sola vez):
 *  1. Crea una hoja de cálculo nueva en tu Drive del distrito y ponle nombre (por ejemplo, «Matemáticas 5.º DUAL»).
 *  2. Extensiones → Apps Script. Borra lo que haya, pega este archivo y guarda.
 *  3. Elige la función «preparar» y pulsa Ejecutar (acepta los permisos).
 *  4. Vuelve a la hoja y recárgala. Menú ➗ Mates → «Traer códigos y resultados de la hoja antigua»: pega la dirección
 *     de la hoja «Seis actividades diarias» y copiará los códigos, las clases y los resultados de mates que ya había.
 *     (O escribe a mano los códigos en la pestaña «Códigos»: columna A el código, columna B la clase.)
 *  5. En Apps Script: Implementar → Nueva implementación → tipo «Aplicación web».
 *     Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario.
 *  6. Copia la URL que termina en /exec y pásamela (va en config.js de la web, como resultsUrlMates).
 *
 * Pestañas:
 *  - Resumen: una fila por semana y clase.
 *  - Una pestaña por semana (la más reciente, la primera): quién ha hecho cada actividad y quién llega al 80 %, por clase.
 *  - Por días: qué actividad se ha hecho cada día en cada clase, cuántos la han hecho y quién.
 *  - Fichas de la semana: las fichas que mandas cada semana. Salen como columnas en la pestaña de esa semana desde el
 *    lunes, aunque nadie las haya hecho todavía (así ves quién no ha empezado). Una fila por ficha: cualquier fecha de
 *    esa semana, el número de la ficha (el de «&i=» del enlace) y, si quieres, el título.
 *  - Resultados: cada intento. · Códigos: códigos válidos y su clase.
 * Las pestañas de semana y el resumen se ponen al día solos al abrir la hoja (o con el menú ➗ Mates → Actualizar).
 */

const HOJA_RESULTADOS = 'Resultados';
const HOJA_CODIGOS = 'Códigos';
const HOJA_RESUMEN = 'Resumen';
const HOJA_PLAN = 'Fichas de la semana';
const VERSION_SCRIPT = '2026-12-14'; // se ve al abrir la URL /exec: sirve para saber si la implementación es la nueva
const ACT_FICHAS = 'Fichas · Refuerzo de matemáticas'; // «Actividad» que envían las fichas de refuerzo (fichas-mates)
const META = 80; // porcentaje que cuenta como «conseguido»
const COLUMNAS = ['Fecha', 'Código', 'Actividad', 'Tema', 'Nº', 'Ejercicio', 'Aciertos', 'Total', 'Nota (%)', 'Detalle por pregunta'];
const ES_MATES = /matem|multiplic|divisi/i;

function preparar() {
  const ss = SpreadsheetApp.getActive();
  const r = ss.getSheetByName(HOJA_RESULTADOS) || ss.insertSheet(HOJA_RESULTADOS);
  r.getRange(1, 1, 1, COLUMNAS.length).setValues([COLUMNAS]).setFontWeight('bold').setBackground('#fff8e1');
  r.setFrozenRows(1);
  r.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
  const c = ss.getSheetByName(HOJA_CODIGOS) || ss.insertSheet(HOJA_CODIGOS);
  c.getRange(1, 1, 1, 2).setValues([['Código (iniciales + número, sin nombres)', 'Clase (verde, azul…)']]).setFontWeight('bold');
  c.setFrozenRows(1);
  c.setColumnWidth(1, 300);
  c.setColumnWidth(2, 180);
  ['Hoja 1', 'Sheet1'].forEach(x => { const v = ss.getSheetByName(x); if (v && v.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(v); });
  actualizar();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('➗ Mates').addItem('Actualizar', 'actualizar')
    .addItem('📅 Crear sola la pestaña de cada semana (lunes)', 'activarPestanaSemanal')
    .addItem('⏱️ Actualizar solo cada minuto', 'activarActualizacionAutomatica')
    .addItem('Traer códigos y resultados de la hoja antigua', 'traerDeLaHojaAntigua').addToUi();
  try { actualizar(); } catch (e) {}
}

// Cuando toda la clase envía a la vez, cada envío espera su turno hasta 30 s. Si aun así no lo consigue, contesta
// «ocupado» y la web lo vuelve a intentar sola. Cada nota lleva un identificador: si llega dos veces (un reintento
// de algo que sí se había guardado), la segunda no se apunta.
// La web pregunta primero «?v=1» para saber si esta hoja admite consultar la mejor nota de un alumno en una ficha.
// (Tiene que empezar por «mates-v2».)
function doGet(e) {
  return salida('mates-v2 · Matemáticas 5.º DUAL: lista para recibir notas. Versión ' + VERSION_SCRIPT + '.');
}

// Las pestañas de semana y el resumen son una foto: sin esto solo cambian al abrir la hoja o con el menú.
// Ejecuta esta función UNA vez (desde Apps Script o desde el menú ➗ Mates) y se pondrán al día solas cada minuto.
function activarActualizacionAutomatica() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'actualizacionAutomatica_').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('actualizacionAutomatica_').timeBased().everyMinutes(1).create();
  actualizar();
  try { SpreadsheetApp.getUi().alert('Hecho: el resumen y las pestañas de semana se actualizarán solos cada minuto.'); } catch (e) {}
}
// Cada lunes, entre la 1 y las 2 de la madrugada, crea la pestaña de la semana nueva (vacía hasta que lleguen notas,
// salvo las fichas que hayas puesto en «Fichas de la semana»). Ejecuta esta función UNA vez.
function activarPestanaSemanal() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'pestanaSemanal_').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('pestanaSemanal_').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(1).create();
  actualizar();
  try { SpreadsheetApp.getUi().alert('Hecho: cada lunes de madrugada se creará sola la pestaña de la semana nueva.'); } catch (e) {}
}
function pestanaSemanal_() { actualizar(); }
function actualizacionAutomatica_() { if (hayCambios_()) actualizar(); }
// Cada minuto solo se mira si ha llegado algo nuevo (es muy rápido); las tablas se rehacen únicamente cuando hay
// notas, códigos o fichas de la semana nuevos, o al empezar otro día. Así no se gasta la cuota diaria de Apps Script.
function hayCambios_() {
  const ss = SpreadsheetApp.getActive(), props = PropertiesService.getScriptProperties();
  const filas = h => { const x = ss.getSheetByName(h); return x ? x.getLastRow() : 0; };
  const firma = [filas(HOJA_RESULTADOS), filas(HOJA_CODIGOS), filas(HOJA_PLAN), Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd')].join('|');
  if (props.getProperty('firma') === firma) return false;
  props.setProperty('firma', firma);
  return true;
}

// Mejor nota (%) de un código en una ficha, o -1 si no la ha hecho. La web la usa para no dejar repetir fichas ya superadas.
function mejorNota_(d) {
  const codigo = limpiaCodigo(d.codigo), act = texto(d.actividad, 40), num = String(Number(d.ejercicio) || ''), tit = texto(d.titulo, 120);
  const r = SpreadsheetApp.getActive().getSheetByName(HOJA_RESULTADOS), n = r ? r.getLastRow() : 0;
  if (!codigo || n < 2) return -1;
  let mejor = -1;
  r.getRange(2, 2, n - 1, 8).getValues().forEach(f => {
    if (limpiaCodigo(f[0]) === codigo && String(f[1]) === act && String(f[3]) === num && String(f[4]) === tit) mejor = Math.max(mejor, Number(f[7]) || 0);
  });
  return mejor;
}

function doPost(e) {
  let consulta = null;
  try { consulta = JSON.parse(e.postData.contents); } catch (err) {}
  if (consulta && consulta.accion === 'consulta') { try { return salida('mejor:' + mejorNota_(consulta)); } catch (err) { return salida('mejor:-1'); } }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return salida('ocupado');
  try {
    const d = JSON.parse(e.postData.contents);
    const cache = CacheService.getScriptCache(), id = d.id ? 'envio:' + String(d.id).slice(0, 80) : '';
    if (id && cache.get(id)) return salida('ok');
    const codigo = limpiaCodigo(d.codigo);
    const ss = SpreadsheetApp.getActive();
    const validos = ss.getSheetByName(HOJA_CODIGOS).getRange('A2:A').getValues().map(x => limpiaCodigo(x[0])).filter(String);
    if (!validos.includes(codigo)) return salida('codigo-desconocido');
    const fecha = fechaEnvio_(d.fecha);
    const aciertos = Number(d.aciertos) || 0, total = Number(d.total) || 0;
    ss.getSheetByName(HOJA_RESULTADOS).appendRow([fecha, codigo, texto(d.actividad, 40), texto(d.tema, 60), Number(d.ejercicio) || '',
      texto(d.titulo, 120), aciertos, total, total ? Math.round(aciertos / total * 100) : 0, texto(d.detalle, 500)]);
    SpreadsheetApp.flush();
    if (id) cache.put(id, '1', 21600);
    return salida('ok');
  } catch (err) {
    return salida('error');
  } finally {
    lock.releaseLock();
  }
}

// Pone al día el resumen y las pestañas de semana (las dos últimas y las que falten).
function actualizar() {
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), ahora = new Date();
  const r = ss.getSheetByName(HOJA_RESULTADOS), n = r ? r.getLastRow() : 0;
  const filas = n > 1 ? r.getRange(2, 1, n - 1, 9).getValues() : [];
  const alumnos = leeAlumnos_(ss), clases = [];
  alumnos.forEach(a => { if (clases.indexOf(a.clase) < 0) clases.push(a.clase); });
  clases.sort();
  const estaSemana = lunesDe_(ahora, tz), semanas = {};
  semanas[estaSemana] = true;
  const plan = leePlan_(ss, tz);
  Object.keys(plan).forEach(l => { if (l <= estaSemana) semanas[l] = true; });
  filas.forEach(f => { const d = f[0] instanceof Date ? f[0] : new Date(f[0]); f.lunes = isNaN(d.getTime()) ? '' : lunesDe_(d, tz); if (f.lunes) semanas[f.lunes] = true; });
  const lunes = Object.keys(semanas).sort();
  let hr = ss.getSheetByName(HOJA_RESUMEN);
  if (!hr) { hr = ss.insertSheet(HOJA_RESUMEN); ss.setActiveSheet(hr); ss.moveActiveSheet(1); }
  const datos = {};
  let hayNuevas = false;
  lunes.forEach((l, i) => {
    datos[l] = semanaMates_(filas, alumnos, l, tz, plan[l] || []);
    const nombre = nombrePestana_(l);
    let h = ss.getSheetByName(nombre);
    const nueva = !h;
    if (nueva) h = ss.insertSheet(nombre);
    if (nueva || i >= lunes.length - 2) pintaSemanaMates_(h, l, alumnos, clases, datos[l], ahora, tz);
    if (nueva) hayNuevas = true;
  });
  // Orden de las pestañas: resumen y, después, las semanas de la más reciente a la más antigua.
  if (hayNuevas) lunes.forEach(l => { ss.setActiveSheet(ss.getSheetByName(nombrePestana_(l))); ss.moveActiveSheet(2); });
  try { pintaDias_(ss, filas, alumnos, ahora, tz, hayNuevas); } catch (e) {}
  hr.clear();
  const R = [['Semana', 'Clase', 'Alumnos', 'Han trabajado', 'Sin actividad', 'Actividades distintas', 'Actividades hechas (suma)', 'Con ' + META + ' % o más (suma)', '% conseguidas']];
  lunes.slice().reverse().forEach(l => clases.forEach(cl => {
    const g = alumnos.filter(a => a.clase === cl), S = datos[l];
    let hechas = 0, ok = 0;
    g.forEach(a => S.cols.forEach(c => { const d = S.al[a.codigo].notas; if (c.clave in d) { hechas++; if (d[c.clave] >= META) ok++; } }));
    const act = g.filter(a => S.al[a.codigo].intentos > 0).length;
    R.push([etiquetaSemana_(l), cl, g.length, act, g.length - act, S.cols.length, hechas, ok, hechas ? Math.round(ok / hechas * 100) + ' %' : '']);
  }));
  hr.getRange(1, 1, R.length, R[0].length).setValues(R).setHorizontalAlignment('center');
  hr.getRange(1, 1, 1, R[0].length).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1d6fd6').setWrap(true).setVerticalAlignment('middle');
  hr.setRowHeight(1, 55);
  hr.setFrozenRows(1);
  hr.setColumnWidth(1, 210);
  hr.getRange(R.length + 2, 1).setValue(alumnos.length
    ? 'Actualizado el ' + Utilities.formatDate(ahora, tz, 'dd/MM/yyyy') + ' a las ' + Utilities.formatDate(ahora, tz, 'HH:mm') + '. Cada semana tiene su pestaña abajo; la más reciente es la primera.'
    : 'Todavía no hay alumnos: escribe los códigos en la pestaña «Códigos» o usa el menú ➗ Mates → «Traer códigos y resultados de la hoja antigua».')
    .setFontColor('#5b6476').setHorizontalAlignment('left');
}

// Pestaña «Por días»: qué actividad se ha hecho cada día en cada clase, cuántos la han hecho y quién (con su mejor nota del día).
const HOJA_DIAS = 'Por días';
const DIAS_ = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado', 'domingo'];
function pintaDias_(ss, filas, alumnos, ahora, tz, mover) {
  let h = ss.getSheetByName(HOJA_DIAS);
  const nueva = !h;
  if (nueva) h = ss.insertSheet(HOJA_DIAS);
  const claseDe = {};
  alumnos.forEach(a => claseDe[a.codigo] = a.clase);
  const grupos = {}; // día|clase|actividad → { código: mejor nota de ese día }
  filas.forEach(f => {
    const d = f[0] instanceof Date ? f[0] : new Date(f[0]), cod = limpiaCodigo(f[1]);
    if (isNaN(d.getTime()) || !(cod in claseDe)) return;
    const dia = Utilities.formatDate(d, tz, 'yyyy-MM-dd'), titulo = String(f[5] || f[3] || f[2] || 'Sin nombre');
    const k = [dia, claseDe[cod], String(f[2] || ''), Number(f[4]) || 0, titulo].join('\u0001');
    const g = grupos[k] || (grupos[k] = { dia: dia, clase: claseDe[cod], act: String(f[2] || ''), num: Number(f[4]) || 0, titulo: titulo, notas: {}, u: Number(Utilities.formatDate(d, tz, 'u')) });
    const nota = Number(f[8]) || 0;
    if (!(cod in g.notas) || nota > g.notas[cod]) g.notas[cod] = nota;
  });
  const total = {};
  alumnos.forEach(a => total[a.clase] = (total[a.clase] || 0) + 1);
  const lista = Object.keys(grupos).map(k => grupos[k]).sort((a, b) => a.dia < b.dia ? 1 : a.dia > b.dia ? -1 : a.clase < b.clase ? -1 : a.clase > b.clase ? 1 : a.act < b.act ? -1 : a.act > b.act ? 1 : a.num - b.num);
  const CAB = ['Día', 'Clase', 'Actividad', 'La han hecho', 'Con ' + META + ' % o más', 'Quién la ha hecho (mejor nota del día)'];
  const V = lista.map(g => {
    const cods = Object.keys(g.notas).sort(), ok = cods.filter(c => g.notas[c] >= META).length;
    return [DIAS_[g.u - 1] + ' ' + g.dia.slice(8) + '/' + g.dia.slice(5, 7) + '/' + g.dia.slice(0, 4), g.clase, g.titulo, cods.length + ' de ' + (total[g.clase] || 0), ok + ' de ' + cods.length,
      cods.map(c => c + ' ' + g.notas[c] + ' %' + (g.notas[c] >= META ? ' ✓' : '')).join(' · ')];
  });
  const f0 = h.getFilter();
  if (f0) f0.remove();
  h.clear();
  h.getRange(1, 1).setValue('Actividades de cada día · actualizado el ' + Utilities.formatDate(ahora, tz, 'dd/MM/yyyy') + ' a las ' + Utilities.formatDate(ahora, tz, 'HH:mm') +
    ' · Usa los filtros de la cabecera para ver un solo día, una clase o una actividad.').setFontColor('#5b6476');
  h.getRange(2, 1, 1, CAB.length).setValues([CAB]).setFontWeight('bold').setFontColor('#ffffff').setBackground('#1d6fd6').setVerticalAlignment('middle');
  if (V.length) {
    if (h.getMaxRows() < V.length + 2) h.insertRowsAfter(h.getMaxRows(), V.length + 2 - h.getMaxRows());
    h.getRange(3, 1, V.length, CAB.length).setNumberFormat('@').setValues(V).setVerticalAlignment('top');
    h.getRange(3, 6, V.length, 1).setWrap(true);
    h.getRange(3, 4, V.length, 2).setHorizontalAlignment('center');
    // Un color suave alterno por día, para separar los días a la vista.
    let tono = false, ant = '';
    h.getRange(3, 1, V.length, CAB.length).setBackgrounds(lista.map(g => { if (g.dia !== ant) { tono = !tono; ant = g.dia; } return CAB.map(() => tono ? '#ffffff' : '#eef3fb'); }));
    h.getRange(2, 1, V.length + 1, CAB.length).createFilter();
  } else {
    h.getRange(3, 1).setValue('Todavía no hay resultados.');
  }
  h.setFrozenRows(2);
  h.setColumnWidth(1, 170);
  h.setColumnWidth(2, 90);
  h.setColumnWidth(3, 380);
  h.setColumnWidths(4, 2, 120);
  h.setColumnWidth(6, 620);
  if (nueva || mover) { ss.setActiveSheet(h); ss.moveActiveSheet(2); }
}

// Copia, una sola vez, los códigos (con su clase) y los resultados de matemáticas de la hoja «Seis actividades diarias».
function traerDeLaHojaAntigua() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Traer datos de la hoja antigua', 'Pega aquí la dirección (URL) de la hoja «Seis actividades diarias»:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  let vieja;
  try { vieja = SpreadsheetApp.openByUrl(String(resp.getResponseText()).trim()); }
  catch (e) { ui.alert('No he podido abrir esa hoja. Comprueba que la dirección está completa y que es de tu cuenta.'); return; }
  const ss = SpreadsheetApp.getActive();
  const c = ss.getSheetByName(HOJA_CODIGOS), r = ss.getSheetByName(HOJA_RESULTADOS);
  if (!c || !r) { ui.alert('Primero ejecuta la función «preparar» en Apps Script.'); return; }
  let nCod = 0, nRes = 0;
  const vc = vieja.getSheetByName(HOJA_CODIGOS);
  if (vc && vc.getLastRow() > 1) {
    const ya = {};
    (c.getLastRow() > 1 ? c.getRange(2, 1, c.getLastRow() - 1, 1).getValues() : []).forEach(x => ya[limpiaCodigo(x[0])] = true);
    const nuevos = vc.getRange(2, 1, vc.getLastRow() - 1, 2).getValues().filter(x => limpiaCodigo(x[0]) && !ya[limpiaCodigo(x[0])]).map(x => [limpiaCodigo(x[0]), String(x[1] || '').trim()]);
    if (nuevos.length) { c.getRange(c.getLastRow() + 1, 1, nuevos.length, 2).setNumberFormat('@').setValues(nuevos); nCod = nuevos.length; }
  }
  const vr = vieja.getSheetByName(HOJA_RESULTADOS);
  if (vr && vr.getLastRow() > 1) {
    const clave = f => [f[0] instanceof Date ? f[0].getTime() : String(f[0]), limpiaCodigo(f[1]), f[4], f[5]].join('|');
    const ya = {};
    (r.getLastRow() > 1 ? r.getRange(2, 1, r.getLastRow() - 1, COLUMNAS.length).getValues() : []).forEach(f => ya[clave(f)] = true);
    const nuevos = vr.getRange(2, 1, vr.getLastRow() - 1, COLUMNAS.length).getValues().filter(f => ES_MATES.test(String(f[2])) && !ya[clave(f)]);
    if (nuevos.length) { r.getRange(r.getLastRow() + 1, 1, nuevos.length, COLUMNAS.length).setValues(nuevos); nRes = nuevos.length; }
  }
  actualizar();
  ui.alert('Hecho: ' + nCod + ' códigos y ' + nRes + ' resultados de matemáticas copiados.');
}

function lunesDe_(d, tz) {
  const p = Utilities.formatDate(d, tz, 'yyyy-MM-dd').split('-').map(Number);
  const u = Number(Utilities.formatDate(d, tz, 'u')); // 1 = lunes … 7 = domingo
  return new Date(Date.UTC(p[0], p[1] - 1, p[2] - (u - 1))).toISOString().slice(0, 10);
}

function etiquetaSemana_(lunes) {
  const a = new Date(lunes + 'T00:00:00Z'), b = new Date(a.getTime() + 6 * 864e5);
  const f = x => ('0' + x.getUTCDate()).slice(-2) + '/' + ('0' + (x.getUTCMonth() + 1)).slice(-2);
  return 'Del ' + f(a) + ' al ' + f(b) + '/' + b.getUTCFullYear();
}

function nombrePestana_(lunes) {
  const a = new Date(lunes + 'T00:00:00Z'), b = new Date(a.getTime() + 6 * 864e5);
  return a.getUTCDate() + ' ' + MESES_[a.getUTCMonth()] + ' - ' + b.getUTCDate() + ' ' + MESES_[b.getUTCMonth()] + ' ' + b.getUTCFullYear();
}

function leeAlumnos_(ss) {
  const hc = ss.getSheetByName(HOJA_CODIGOS);
  const lista = hc && hc.getLastRow() > 1 ? hc.getRange(2, 1, hc.getLastRow() - 1, 2).getValues() : [];
  const alumnos = [], visto = {};
  lista.forEach(x => {
    const c = limpiaCodigo(x[0]);
    if (!c || visto[c]) return;
    visto[c] = true;
    const cl = String(x[1] || '').trim();
    alumnos.push({ codigo: c, clase: cl ? cl.charAt(0).toUpperCase() + cl.slice(1).toLowerCase() : 'Sin clase' });
  });
  return alumnos;
}

// Fichas de la semana: { lunes: [{ act, num, titulo }] }. Si la pestaña no existe, la crea con las de esta semana.
function leePlan_(ss, tz) {
  let h = ss.getSheetByName(HOJA_PLAN);
  if (!h) {
    h = ss.insertSheet(HOJA_PLAN, ss.getSheets().length);
    h.getRange(1, 1, 1, 4).setValues([['Semana (cualquier día de esa semana)', 'Nº de ficha (el de «&i=»)', 'Título (opcional)', 'Actividad (vacío = fichas de refuerzo)']])
      .setFontWeight('bold').setFontColor('#ffffff').setBackground('#1d6fd6').setWrap(true).setVerticalAlignment('middle');
    h.setRowHeight(1, 45);
    h.setFrozenRows(1);
    h.setColumnWidths(1, 4, 230);
    // Primera semana: las fichas de multiplicar decimales por enteros (iniciación, nivel medio y avanzado).
    const lunes = new Date(2026, 11, 14), niveles = ['Iniciación', 'Nivel medio', 'Avanzado'], filas = [];
    for (let i = 0; i < 12; i++) filas.push([lunes, 212 + i, 'Decimales × enteros · ' + niveles[Math.floor(i / 4)] + ' ' + (i % 4 + 1), '']);
    h.getRange(2, 1, filas.length, 1).setNumberFormat('dd/MM/yyyy');
    h.getRange(2, 1, filas.length, 4).setValues(filas);
  }
  const n = h.getLastRow(), plan = {};
  (n > 1 ? h.getRange(2, 1, n - 1, 4).getValues() : []).forEach(x => {
    const d = fechaPlan_(x[0]), num = Number(x[1]);
    if (isNaN(d.getTime()) || !(num > 0)) return;
    const l = lunesDe_(d, tz), act = String(x[3] || '').trim() || ACT_FICHAS;
    const lista = plan[l] || (plan[l] = []);
    if (!lista.some(p => p.act === act && p.num === num)) lista.push({ act: act, num: num, titulo: String(x[2] || '').trim() });
  });
  return plan;
}

// Acepta una fecha de la hoja o un texto como 14/12/2026 o 14-12 (día/mes; sin año, el de este curso).
function fechaPlan_(v) {
  if (v instanceof Date) return v;
  const m = /^\s*(\d{1,2})[\/.-](\d{1,2})(?:[\/.-](\d{2,4}))?\s*$/.exec(String(v || ''));
  if (!m) return new Date(String(v || ''));
  const hoy = new Date(), mes = Number(m[2]) - 1;
  let anio = m[3] ? Number(m[3]) : hoy.getFullYear() + (mes > 6 && hoy.getMonth() < 6 ? -1 : mes < 6 && hoy.getMonth() > 6 ? 1 : 0);
  if (anio < 100) anio += 2000;
  return new Date(anio, mes, Number(m[1]), 12);
}

function semanaMates_(filas, alumnos, lunes, tz, plan) {
  const al = {}, cols = [], colDe = {}, delPlan = {};
  alumnos.forEach(a => al[a.codigo] = { notas: {}, intentos: 0 });
  // Primero, las fichas mandadas esa semana, en el orden de la pestaña «Fichas de la semana».
  (plan || []).forEach((p, i) => {
    const clave = 'plan|' + p.act + '|' + p.num;
    delPlan[p.act + '|' + p.num] = clave;
    colDe[clave] = 1;
    cols.push({ clave: clave, act: p.act, titulo: p.titulo, num: p.num, plan: i + 1 });
  });
  filas.forEach(f => {
    const cod = limpiaCodigo(f[1]);
    if (!al[cod] || f.lunes !== lunes) return;
    const clave = delPlan[String(f[2]) + '|' + (Number(f[4]) || 0)] || [f[2], f[3], f[4], f[5]].join('|');
    const c = cols.find(x => x.clave === clave);
    if (c && !c.titulo) c.titulo = String(f[5] || '');
    if (!(clave in colDe)) { colDe[clave] = 1; cols.push({ clave: clave, act: String(f[2] || ''), titulo: String(f[5] || f[3] || f[2] || 'Sin nombre'), num: Number(f[4]) || 0 }); }
    const nota = Number(f[8]) || 0;
    al[cod].intentos++;
    if (!(clave in al[cod].notas) || nota > al[cod].notas[clave]) al[cod].notas[clave] = nota;
  });
  cols.forEach(c => { if (!c.titulo) c.titulo = 'Ficha ' + c.num; });
  cols.sort((x, y) => (x.plan || 1e9) - (y.plan || 1e9) || (x.act < y.act ? -1 : x.act > y.act ? 1 : x.num - y.num || (x.titulo < y.titulo ? -1 : 1)));
  return { cols: cols, al: al };
}

function pintaSemanaMates_(h, lunes, alumnos, clases, S, ahora, tz) {
  const FIJAS = 4, cols = S.cols, ancho = FIJAS + cols.length;
  const V = [], B = [], N = [], C = [];
  const fila = (vals, fondo, negrita, color) => {
    const v = vals.slice(); while (v.length < ancho) v.push('');
    V.push(v);
    B.push(typeof fondo === 'string' ? v.map(() => fondo) : fondo);
    N.push(v.map(() => negrita ? 'bold' : 'normal'));
    C.push(v.map(() => color || '#1e2a45'));
  };
  fila(['➗ Matemáticas · Semana ' + etiquetaSemana_(lunes).toLowerCase()], '#ffffff', true);
  fila(['Cada casilla es la mejor nota (%) del alumno en esa actividad durante la semana. Verde: ' + META + ' % o más. Amarillo o rojo: hecha, sin llegar al ' + META + ' %. Gris: sin hacer.'], '#ffffff', false, '#5b6476');
  fila(['Actualizado el ' + Utilities.formatDate(ahora, tz, 'dd/MM/yyyy') + ' a las ' + Utilities.formatDate(ahora, tz, 'HH:mm') + '. Se pone al día sola al abrir la hoja; también con el menú ➗ Mates → Actualizar.'], '#ffffff', false, '#5b6476');
  const cabeceras = [];
  clases.forEach(cl => {
    const g = alumnos.filter(a => a.clase === cl), act = g.filter(a => S.al[a.codigo].intentos > 0).length;
    fila([''], '#ffffff');
    fila(['Clase ' + cl + ' · ' + g.length + ' alumnos · ' + act + ' han trabajado · ' + (g.length - act) + ' sin ninguna actividad'], '#fff8e1', true);
    cabeceras.push(V.length + 1);
    fila(['Código', 'Actividades hechas', 'Con ' + META + ' % o más', 'Intentos'].concat(cols.map(c => c.titulo)), '#1d6fd6', true, '#ffffff');
    fila(['La han hecho', '', '', ''].concat(cols.map(c => g.filter(a => c.clave in S.al[a.codigo].notas).length + ' de ' + g.length)), '#eef3fb', true);
    fila(['Con ' + META + ' % o más', '', '', ''].concat(cols.map(c => g.filter(a => S.al[a.codigo].notas[c.clave] >= META).length + ' de ' + g.length)), '#eef3fb', true);
    g.forEach(a => {
      const d = S.al[a.codigo], rojo = d.intentos ? '#ffffff' : '#fbd5d5';
      fila([a.codigo, cols.filter(c => c.clave in d.notas).length, cols.filter(c => d.notas[c.clave] >= META).length, d.intentos]
        .concat(cols.map(c => c.clave in d.notas ? d.notas[c.clave] : '')),
        [rojo, rojo, '#ffffff', '#ffffff'].concat(cols.map(c => !(c.clave in d.notas) ? '#eceff4' : d.notas[c.clave] >= META ? '#d7f0dc' : d.notas[c.clave] >= 60 ? '#fff1c2' : '#fbd5d5')), false);
      N[N.length - 1][0] = 'bold';
    });
  });
  if (!clases.length) fila(['Todavía no hay alumnos en la pestaña «Códigos».'], '#ffffff', false, '#d62828');
  h.clear();
  if (h.getMaxColumns() < ancho) h.insertColumnsAfter(h.getMaxColumns(), ancho - h.getMaxColumns());
  if (h.getMaxRows() < V.length) h.insertRowsAfter(h.getMaxRows(), V.length - h.getMaxRows());
  h.getRange(1, 1, V.length, 1).setNumberFormat('@');
  h.getRange(1, 1, V.length, ancho).setValues(V).setBackgrounds(B).setFontWeights(N).setFontColors(C);
  if (ancho > 1 && V.length > 3) h.getRange(4, 2, V.length - 3, ancho - 1).setHorizontalAlignment('center');
  cabeceras.forEach(r => { h.getRange(r, 1, 1, ancho).setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center'); h.setRowHeight(r, 70); });
  h.getRange(1, 1).setFontSize(15);
  h.setFrozenColumns(1);
  h.setColumnWidth(1, 150);
  h.setColumnWidths(2, 3, 105);
  if (cols.length) h.setColumnWidths(FIJAS + 1, cols.length, 115);
}

function limpiaCodigo(c) { return String(c || '').trim().toUpperCase().slice(0, 12); }
// Evita que un texto empiece por = + - @ y la hoja lo trate como fórmula.
function texto(v, max) { const s = String(v == null ? '' : v).slice(0, max); return /^[=+\-@]/.test(s) ? "'" + s : s; }
// Fecha en que el alumno terminó la ficha (si la nota llega tarde por un reintento); si no es válida, la de ahora.
function fechaEnvio_(f) {
  const d = f ? new Date(f) : null, ahora = new Date();
  return d && !isNaN(d.getTime()) && d <= ahora && ahora - d < 30 * 864e5 ? d : ahora;
}
function salida(t) { return ContentService.createTextOutput(t); }
const MESES_ = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
