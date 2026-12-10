/**
 * BASE DE DATOS ICFES SABER 11 · I.E. Julio Pérez Ferrero
 * Script para Google Sheets. Conecta la hoja con la plataforma, el lector de hojas y los informes.
 *
 * Instalación (una sola vez):
 *  1. En la hoja de cálculo: Extensiones > Apps Script. Borra lo que haya y pega este código. Guarda.
 *  2. Ejecuta la función "configurar" (botón ▶). Acepta los permisos.
 *  3. Implementar > Nueva implementación > Tipo: Aplicación web.
 *     Ejecutar como: Yo · Quién tiene acceso: Cualquier persona. Copia la URL que termina en /exec.
 *  4. En la hoja, pestaña "Config", está la clave de acceso para los docentes.
 */

const VERSION = '1.1';
const HOJAS = {
  Estudiantes: ['id', 'nombre', 'documento', 'curso', 'sede', 'actualizado'],
  Simulacros: ['id', 'nombre', 'fecha', 'orden_sesion1', 'orden_sesion2', 'actualizado'],
  Claves: ['simulacro_id', 'sesion', 'clave', 'docente', 'actualizado'],
  Resultados: ['simulacro_id', 'simulacro', 'estudiante_id', 'nombre', 'curso', 'sede', 'documento', 'sesion', 'respuestas', 'docente', 'actualizado'],
  Progreso: ['documento', 'nombre', 'curso', 'puntos', 'preguntas_correctas', 'ultimo_tema', 'detalle', 'actualizado'],
  Puntajes: ['simulacro', 'fecha', 'nombre', 'curso', 'sede', 'Lectura Crítica', 'Matemáticas', 'Sociales y Ciudadanas', 'Ciencias Naturales', 'Inglés', 'Global aproximado', 'sesiones']
};
const PREGUNTAS = { 1: 120, 2: 134 };
const ORDEN_DEFECTO = { 1: 'MAT 1-25; LC 26-66; SOC 67-91; CN 92-120', 2: 'SOC 1-25; MAT 26-50; CN 51-79; ING 80-134' };
const AREAS = ['LC', 'MAT', 'SOC', 'CN', 'ING'];

// ── Menú en la hoja ──────────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('ICFES')
    .addItem('Actualizar pestaña de puntajes', 'actualizarPuntajes')
    .addItem('Ver clave de acceso', 'verClave')
    .addItem('Cambiar clave de acceso', 'cambiarClave')
    .addToUi();
}
function configurar() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HOJAS).forEach(n => hoja_(n));
  let cfg = ss.getSheetByName('Config');
  if (cfg && !String(cfg.getRange('B1').getValue()).trim()) cfg.getRange('B1').setValue(nuevaClave_());
  if (!cfg) {
    cfg = ss.insertSheet('Config');
    cfg.getRange('A1:B4').setValues([
      ['Clave de acceso para docentes', nuevaClave_()],
      ['Versión', VERSION],
      ['Nota', 'Comparte la clave solo con docentes. Si la cambias, cada docente debe escribir la nueva en el lector.'],
      ['Nota', 'No cambies los nombres ni el orden de las columnas de las pestañas.']
    ]);
    cfg.getRange('A1:A4').setFontWeight('bold'); cfg.setColumnWidth(1, 220); cfg.setColumnWidth(2, 420);
  }
  const s1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  return 'Listo. Clave de acceso: ' + clave_();
}
function verClave() { SpreadsheetApp.getUi().alert('Clave de acceso para docentes:\n\n' + clave_()); }
function cambiarClave() {
  const c = nuevaClave_(); SpreadsheetApp.getActive().getSheetByName('Config').getRange('B1').setValue(c);
  SpreadsheetApp.getUi().alert('Nueva clave de acceso:\n\n' + c + '\n\nCada docente debe escribirla de nuevo en el lector.');
}
function nuevaClave_() { const a = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; let s = ''; for (let i = 0; i < 10; i++) s += a[Math.floor(Math.random() * a.length)]; return s.slice(0, 5) + '-' + s.slice(5); }
function claveOk_(t) { const c = clave_(); return !!t && !!c && String(t).trim().toUpperCase() === c.toUpperCase(); }
function clave_() { const c = SpreadsheetApp.getActive().getSheetByName('Config'); return c ? String(c.getRange('B1').getValue()).trim() : ''; }
function hoja_(nombre) {
  const ss = SpreadsheetApp.getActive(); let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    const h = HOJAS[nombre];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#E9E3FF');
    sh.setFrozenRows(1);
    // todo como texto: evita que "11-1" se vuelva fecha o que "-ABC" se lea como fórmula
    if (nombre !== 'Puntajes') sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
  }
  return sh;
}

// ── Lectura y escritura de tablas ────────────────────
function leer_(nombre) {
  const sh = hoja_(nombre), n = sh.getLastRow(); if (n < 2) return [];
  const h = HOJAS[nombre], v = sh.getRange(2, 1, n - 1, h.length).getValues();
  return v.map((r, i) => { const o = { _fila: i + 2 }; h.forEach((k, j) => o[k] = r[j] === null || r[j] === undefined ? '' : String(r[j]).trim()); return o; })
    .filter(o => h.some(k => o[k] !== ''))
    .map(o => { if (nombre === 'Estudiantes' && !o.id) o.id = o.documento ? String(o.documento).replace(/\D/g, '') : 'F' + o._fila; return o; }); // filas escritas a mano
}
// Inserta o actualiza filas según las columnas clave
function upsert_(nombre, filas, claves) {
  if (!filas.length) return 0;
  const sh = hoja_(nombre), h = HOJAS[nombre], actuales = leer_(nombre);
  const idx = {}; actuales.forEach(o => idx[claves.map(k => o[k]).join('\u0001')] = o._fila);
  const nuevas = [];
  filas.forEach(f => {
    const fila = h.map(k => f[k] === undefined || f[k] === null ? '' : String(f[k]));
    const k = claves.map(c => String(f[c])).join('\u0001');
    if (idx[k]) sh.getRange(idx[k], 1, 1, h.length).setValues([fila]);
    else { nuevas.push(fila); idx[k] = -1; }
  });
  if (nuevas.length) sh.getRange(sh.getLastRow() + 1, 1, nuevas.length, h.length).setNumberFormat('@').setValues(nuevas);
  return filas.length;
}
function borrar_(nombre, cond) {
  const sh = hoja_(nombre), filas = leer_(nombre).filter(cond).map(o => o._fila).sort((a, b) => b - a);
  filas.forEach(f => sh.deleteRow(f)); return filas.length;
}
const ahora_ = () => Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'America/Bogota', 'yyyy-MM-dd HH:mm:ss');
const limpio_ = (o) => { const r = {}; Object.keys(o).forEach(k => { if (k !== '_fila') r[k] = o[k]; }); return r; };

// ── Calificación (igual que en el lector) ────────────
function mapaOrden_(txt, ses) {
  const map = new Array(PREGUNTAS[ses] + 1).fill(null);
  String(txt || ORDEN_DEFECTO[ses]).split(/[;\n]+/).forEach(p => {
    const m = p.trim().toUpperCase().match(/^(LC|MAT|SOC|CN|ING)\s*:?\s*(\d+)\s*[-–a]\s*(\d+)$/);
    if (m) for (let i = +m[2]; i <= Math.min(+m[3], PREGUNTAS[ses]); i++) map[i] = m[1];
  });
  return map;
}
function calificar_(resp, clave, map, out) {
  for (let i = 0; i < resp.length; i++) {
    const k = clave[i], a = map[i + 1];
    if (!a || !k || k === '-' || k === '*') continue;
    out[a] = out[a] || { ok: 0, n: 0 }; out[a].n++; if (resp[i] === k) out[a].ok++;
  }
}
function puntajes_() {
  const sims = leer_('Simulacros'), claves = leer_('Claves'), res = leer_('Resultados');
  return sims.map(s => {
    const cl = { 1: '', 2: '' }; claves.filter(c => c.simulacro_id === s.id).forEach(c => cl[c.sesion] = c.clave);
    const mapa = { 1: mapaOrden_(s.orden_sesion1, 1), 2: mapaOrden_(s.orden_sesion2, 2) };
    const est = {};
    res.filter(r => r.simulacro_id === s.id).forEach(r => {
      const e = est[r.estudiante_id] = est[r.estudiante_id] || { nombre: r.nombre, curso: r.curso, sede: r.sede, g: {}, ses: [] };
      e.ses.push(r.sesion);
      if (cl[r.sesion]) calificar_(r.respuestas, cl[r.sesion], mapa[r.sesion], e.g);
    });
    const filas = Object.values(est).map(e => {
      const p = AREAS.map(a => e.g[a] ? Math.round(e.g[a].ok / e.g[a].n * 100) : '');
      const glob = p.every(x => x !== '') ? Math.round((3 * (p[0] + p[1] + p[2] + p[3]) + p[4]) / 13 * 5) : '';
      return { nombre: e.nombre, curso: e.curso, sede: e.sede, puntajes: p, global: glob, sesiones: e.ses.sort().join('+') };
    }).sort((a, b) => (a.curso || '').localeCompare(b.curso || '') || a.nombre.localeCompare(b.nombre));
    return { id: s.id, nombre: s.nombre, fecha: s.fecha, conClave: !!(cl[1] || cl[2]), filas };
  });
}
function actualizarPuntajes() {
  const sh = hoja_('Puntajes'), h = HOJAS.Puntajes;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, h.length).clearContent();
  const out = [];
  puntajes_().forEach(s => s.filas.forEach(f => out.push([s.nombre, s.fecha, f.nombre, f.curso, f.sede, ...f.puntajes, f.global, f.sesiones])));
  if (out.length) sh.getRange(2, 1, out.length, h.length).setValues(out);
  return out.length;
}

// ── API web ──────────────────────────────────────────
function doGet(e) {
  // Segunda vía: algunos navegadores bloquean el envío por POST; el lector manda la misma solicitud en ?q=
  if (e && e.parameter && e.parameter.q) return doPost({ postData: { contents: e.parameter.q } });
  const a = e && e.parameter && e.parameter.accion;
  if (a === 'ping') return json_({ ok: true, version: VERSION, hoja: SpreadsheetApp.getActive().getName() });
  return json_({ ok: true, mensaje: 'Base de datos ICFES Saber 11 activa. Versión ' + VERSION });
}
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Solicitud no válida' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return json_(atender_(req));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function atender_(req) {
  const acc = req.accion;
  // Única acción sin clave: un estudiante guarda su propio progreso con su documento
  if (acc === 'progreso') return progreso_(req);
  if (acc === 'ping') return { ok: true, version: VERSION, hoja: SpreadsheetApp.getActive().getName(), claveOk: claveOk_(req.token) };
  if (!claveOk_(req.token)) return { ok: false, error: 'Clave de acceso incorrecta', codigo: 'clave' };
  if (acc === 'leerTodo') return {
    ok: true, hora: ahora_(),
    estudiantes: leer_('Estudiantes').map(limpio_), simulacros: leer_('Simulacros').map(limpio_),
    claves: leer_('Claves').map(limpio_), resultados: leer_('Resultados').map(limpio_)
  };
  if (acc === 'puntajes') return { ok: true, simulacros: puntajes_() };
  if (acc === 'progresoLista') return { ok: true, progreso: leer_('Progreso').map(limpio_) };
  if (acc === 'lote') {
    const res = (req.ops || []).map(op => { try { return operar_(op, req.docente || ''); } catch (err) { return { ok: false, error: String(err.message || err) }; } });
    return { ok: res.every(r => r.ok), resultados: res };
  }
  return operar_(req, req.docente || '');
}
function operar_(op, docente) {
  const t = ahora_();
  switch (op.accion) {
    case 'guardarEstudiantes':
      return { ok: true, n: upsert_('Estudiantes', (op.lista || []).map(s => ({ id: s.id, nombre: s.nombre, documento: s.doc || '', curso: s.curso || '', sede: s.sede || '', actualizado: t })), ['id']) };
    case 'borrarEstudiante':
      return { ok: true, n: borrar_('Estudiantes', o => o.id === op.id) };
    case 'guardarSimulacro': {
      const s = op.sim || {};
      upsert_('Simulacros', [{ id: s.id, nombre: s.name, fecha: s.fecha || '', orden_sesion1: s.orden1 || ORDEN_DEFECTO[1], orden_sesion2: s.orden2 || ORDEN_DEFECTO[2], actualizado: t }], ['id']);
      // si cambió el nombre, actualizarlo también en Resultados
      const sh = hoja_('Resultados'); leer_('Resultados').forEach(r => { if (r.simulacro_id === s.id && r.simulacro !== s.name) sh.getRange(r._fila, 2).setValue(s.name); });
      return { ok: true };
    }
    case 'borrarSimulacro':
      borrar_('Claves', o => o.simulacro_id === op.id); borrar_('Resultados', o => o.simulacro_id === op.id);
      return { ok: true, n: borrar_('Simulacros', o => o.id === op.id) };
    case 'guardarClave':
      return { ok: true, n: upsert_('Claves', [{ simulacro_id: op.simId, sesion: String(op.sesion), clave: op.clave || '', docente: docente, actualizado: t }], ['simulacro_id', 'sesion']) };
    case 'guardarResultado': {
      const e = op.est || {};
      return { ok: true, n: upsert_('Resultados', [{ simulacro_id: op.simId, simulacro: op.simNombre || '', estudiante_id: e.id, nombre: e.nombre, curso: e.curso || '', sede: e.sede || '', documento: e.doc || '', sesion: String(op.sesion), respuestas: op.respuestas, docente: docente, actualizado: t }], ['simulacro_id', 'estudiante_id', 'sesion']) };
    }
    case 'borrarResultado':
      return { ok: true, n: borrar_('Resultados', o => o.simulacro_id === op.simId && o.estudiante_id === op.estId && (!op.sesion || o.sesion === String(op.sesion))) };
    default:
      return { ok: false, error: 'Acción desconocida: ' + op.accion };
  }
}
function progreso_(req) {
  const doc = String(req.documento || '').replace(/\D/g, '');
  if (doc.length < 5) return { ok: false, error: 'Escribe tu número de documento completo.', codigo: 'doc' };
  const est = leer_('Estudiantes').find(s => String(s.documento).replace(/\D/g, '') === doc);
  if (!est) return { ok: false, error: 'Ese documento no está en la lista del colegio. Pídele a tu docente que lo revise.', codigo: 'noLista' };
  if (req.soloVerificar) return { ok: true, nombre: est.nombre, curso: est.curso };
  const d = req.datos || {};
  upsert_('Progreso', [{ documento: doc, nombre: est.nombre, curso: est.curso, puntos: String(+d.puntos || 0), preguntas_correctas: String(+d.correctas || 0), ultimo_tema: String(d.ultimo || '').slice(0, 200), detalle: JSON.stringify(d.areas || {}).slice(0, 40000), actualizado: ahora_() }], ['documento']);
  return { ok: true, nombre: est.nombre, curso: est.curso };
}
