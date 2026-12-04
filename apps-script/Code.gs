const SCALE = [1, 1, 1.1, 1.1, 1.1, 1.1, 1.2, 1.2, 1.2, 1.2, 1.3, 1.3, 1.3, 1.3, 1.4, 1.4, 1.4, 1.4, 1.5, 1.5, 1.5, 1.5, 1.6, 1.6, 1.6, 1.6, 1.7, 1.7, 1.7, 1.7, 1.8, 1.8, 1.8, 1.8, 1.9, 1.9, 1.9, 1.9, 2, 2, 2, 2, 2.1, 2.1, 2.1, 2.1, 2.2, 2.2, 2.2, 2.2, 2.3, 2.3, 2.3, 2.3, 2.4, 2.4, 2.4, 2.4, 2.5, 2.5, 2.5, 2.5, 2.6, 2.6, 2.6, 2.6, 2.7, 2.7, 2.7, 2.7, 2.8, 2.8, 2.8, 2.8, 2.9, 2.9, 2.9, 2.9, 3, 3, 3, 3, 3.1, 3.1, 3.1, 3.1, 3.2, 3.2, 3.2, 3.2, 3.3, 3.3, 3.3, 3.3, 3.4, 3.4, 3.4, 3.4, 3.5, 3.5, 3.5, 3.5, 3.6, 3.6, 3.6, 3.6, 3.7, 3.7, 3.7, 3.7, 3.8, 3.8, 3.8, 3.8, 3.9, 3.9, 3.9, 3.9, 4, 4, 4, 4, 4.1, 4.1, 4.2, 4.2, 4.2, 4.3, 4.3, 4.3, 4.4, 4.4, 4.5, 4.5, 4.5, 4.6, 4.6, 4.6, 4.7, 4.7, 4.8, 4.8, 4.8, 4.9, 4.9, 4.9, 5, 5, 5.1, 5.1, 5.1, 5.2, 5.2, 5.2, 5.3, 5.3, 5.4, 5.4, 5.4, 5.5, 5.5, 5.5, 5.6, 5.6, 5.7, 5.7, 5.7, 5.8, 5.8, 5.8, 5.9, 5.9, 6, 6, 6, 6.1, 6.1, 6.1, 6.2, 6.2, 6.3, 6.3, 6.3, 6.4, 6.4, 6.4, 6.5, 6.5, 6.6, 6.6, 6.6, 6.7, 6.7, 6.7, 6.8, 6.8, 6.9, 6.9, 6.9, 7, 7];
const WEIGHTS = [15, 25, 20, 5, 5, 20, 10];
/**
 * Notas finales Capstone — backend en Google Apps Script.
 * INSTALACIÓN: ver README del repositorio. Cambia CLAVE_ADMIN antes de publicar.
 * Versión 2: varias planillas (cursos) y borrar notas de un grupo.
 */
const CLAVE_ADMIN = 'CAMBIA-ESTA-CLAVE';
const LV_PCT = [1, 0.6, 0.3, 0];
const LV_NOM = ['Completamente logrado', 'Logrado', 'Logro incipiente', 'No logrado'];
const H_EVAL = ['Evaluador', 'Rol', 'Grupo', 'Proyecto', 'RUT', 'Alumno', 'Estado', 'Ind 1', 'Ind 2', 'Ind 3', 'Ind 4', 'Ind 5', 'Ind 7', 'Ind 8', 'Puntaje', 'Nota', 'Fecha', 'sel', 'Planilla'];
const H_CURSOS = ['id', 'Nombre', 'Cargada', 'datos'];
const C_CURSO = 19; // columna «Planilla» en Evaluaciones (1-based)

function doGet(){ return out({ok: true, app: 'notas-finales-capstone', version: 2}); }
function doPost(e){
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const b = JSON.parse(e.postData.contents || '{}');
    const fn = ACTIONS[b.action]; if(!fn) throw new Error('Acción desconocida');
    return out(Object.assign({ok: true}, fn(b)));
  }catch(err){ return out({ok: false, error: String(err.message || err)}); }
  finally{ lock.releaseLock(); }
}
function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function sh(name, header){
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let s = ss.getSheetByName(name);
  if(!s){ s = ss.insertSheet(name); if(header){ s.appendRow(header); s.setFrozenRows(1); s.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#1b2a4a').setFontColor('#ffffff'); } }
  return s;
}
// --- Planillas (cursos). Migra la versión 1 (una sola planilla en Config!A1) a la id «c1».
function cursos(){
  const s = sh('Cursos', H_CURSOS);
  if(s.getLastRow() < 2){ const c = sh('Config').getRange('A1').getValue(); if(c){ const r = JSON.parse(c); s.appendRow(['c1', r.asignatura || 'Planilla 1', r.loadedAt || new Date().toISOString(), c]);
    const ev0 = sh('Evaluaciones', H_EVAL), n0 = ev0.getLastRow(); if(n0 > 1) ev0.getRange(2, C_CURSO, n0 - 1, 1).setValues(Array.from({length: n0 - 1}, () => ['c1']));
    sh('Config').getRange('A1').setValue(''); } }
  const ev = sh('Evaluaciones', H_EVAL); if(ev.getRange(1, C_CURSO).getValue() !== 'Planilla') ev.getRange(1, C_CURSO).setValue('Planilla');
  return s.getDataRange().getValues().slice(1).map((r, i) => ({id: String(r[0]), nombre: String(r[1]), cargada: r[2] ? new Date(r[2]).toISOString() : '', row: i + 2, json: r[3]})).filter(c => c.id);
}
function curso(b){ const cs = cursos(); if(!cs.length) return null; const c = cs.find(x => x.id === b.curso) || (b.curso ? null : cs[0]); if(!c) throw new Error('La planilla seleccionada ya no existe. Recarga la página.'); return c; }
function roster(b){ const c = curso(b); return c ? JSON.parse(c.json) : null; }
function saveRoster(c, r){ sh('Cursos').getRange(c.row, 4).setValue(JSON.stringify(r)); }
function hash(s){ return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'capstone:' + s).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function evaluadores(){ const s = sh('Evaluadores', ['Nombre', 'Rol', 'PIN (hash)', 'Fecha']); const v = s.getDataRange().getValues().slice(1); return v.filter(r => r[0]).map((r, i) => ({name: String(r[0]), role: String(r[1]), h: String(r[2]), row: i + 2})); }
function listaEvaluadores(r){ r = r || {}; return [].concat((r.docentes || []).map(n => ({name: n, role: 'docente'})), (r.comision || []).map(n => ({name: n, role: 'comision'}))); }
function isAdmin(b){ return b.admin && b.admin === CLAVE_ADMIN && CLAVE_ADMIN !== 'CAMBIA-ESTA-CLAVE'; }
function auth(b){
  const ev = listaEvaluadores(roster(b)).find(x => x.name === b.name); if(!ev) throw new Error('No figuras como evaluador en esta planilla');
  const c = evaluadores().find(x => x.name === b.name);
  if(!c || !c.h) throw new Error('Ese nombre aún no tiene PIN. Elige tu nombre y crea un PIN.');
  if(c.h !== hash(String(b.pin))) throw new Error('PIN incorrecto');
  return ev;
}
function docente(b){ if(isAdmin(b)) return {name: 'admin', role: 'docente'}; const e = auth(b); if(e.role !== 'docente') throw new Error('Solo los docentes pueden hacer esto'); return e; }
function points(sel){ if(!sel || sel.length !== 7 || sel.some(v => !(v >= 0 && v <= 3))) return null; return sel.reduce((a, v, i) => a + WEIGHTS[i] * LV_PCT[v], 0); }
function nota(p){ return p == null ? null : SCALE[Math.round(p * 2)]; }
function evalRows(){ const s = sh('Evaluaciones', H_EVAL); const v = s.getDataRange().getValues().slice(1); v.forEach(r => { while(r.length < C_CURSO) r.push(''); }); return {s, v}; }
function cid(r, first){ return String(r[C_CURSO - 1] || first); }
function evalMap(cursoId, filterName){
  const first = cursos()[0]?.id, m = {};
  for(const r of evalRows().v){ if(!r[0] || cid(r, first) !== cursoId || (filterName && r[0] !== filterName)) continue;
    const n = r[0], g = String(r[2]); m[n] = m[n] || {}; m[n][g] = m[n][g] || {status: r[6] === 'Registrado' ? 'final' : 'draft', sel: {}, at: r[16] ? new Date(r[16]).toISOString() : ''};
    try{ m[n][g].sel[String(r[4]).split('-')[0]] = JSON.parse(r[17]); }catch(e){} }
  return m;
}
function deleteRows(s, rows){ rows.sort((a, b) => b - a).forEach(r => s.deleteRow(r)); }

const ACTIONS = {
  // Lista de planillas y datos públicos de la elegida (sin notas parciales)
  info(b){
    const cs = cursos(), lista = cs.map(c => ({id: c.id, nombre: c.nombre, cargada: c.cargada}));
    const c = cs.find(x => x.id === b.curso) || cs[0]; if(!c) return {cursos: [], curso: null, roster: null, evaluadores: []};
    const r = JSON.parse(c.json), claimed = evaluadores().filter(x => x.h).map(x => x.name);
    return {cursos: lista, curso: c.id, roster: {asignatura: r.asignatura, students: r.students.map(s => ({n: s.n, rut: s.rut, nombre: s.nombre, k: s.k, g: s.g, p: s.p})), docentes: r.docentes, comision: r.comision, weights: r.weights},
      evaluadores: listaEvaluadores(r).map(e => Object.assign(e, {claimed: claimed.indexOf(e.name) >= 0}))};
  },
  // Primera vez: asocia un PIN a un nombre (vale para todas las planillas donde aparezca).
  claim(b){
    const ev = listaEvaluadores(roster(b)).find(x => x.name === b.name); if(!ev) throw new Error('Evaluador no válido');
    if(!/^\d{4,8}$/.test(String(b.pin))) throw new Error('El PIN debe tener entre 4 y 8 dígitos');
    const s = sh('Evaluadores', ['Nombre', 'Rol', 'PIN (hash)', 'Fecha']); const c = evaluadores().find(x => x.name === b.name);
    if(c && c.h) throw new Error('Ese nombre ya está registrado. Si eres tú, ingresa con tu PIN.');
    if(c) s.getRange(c.row, 2, 1, 3).setValues([[ev.role, hash(String(b.pin)), new Date()]]);
    else s.appendRow([ev.name, ev.role, hash(String(b.pin)), new Date()]);
    return {me: ev};
  },
  login(b){ return {me: auth(b)}; },
  mine(b){ const e = auth(b); return {mine: evalMap(curso(b).id, e.name)[e.name] || {}}; },
  save(b){
    const e = auth(b), c = curso(b), r = JSON.parse(c.json), g = Number(b.g), final = b.final === true, first = cursos()[0].id;
    const mem = r.students.filter(s => s.g === g); if(!mem.length) throw new Error('Grupo no válido');
    const {s, v} = evalRows();
    const rows = []; let locked = false;
    v.forEach((x, i) => { if(x[0] === e.name && Number(x[2]) === g && cid(x, first) === c.id){ rows.push(i + 2); if(x[6] === 'Registrado') locked = true; } });
    if(locked) throw new Error('Ya registraste las notas de este grupo; no se pueden modificar.');
    if(final && mem.some(m => points((b.sel || {})[m.k]) == null)) throw new Error('Faltan indicadores por marcar.');
    deleteRows(s, rows);
    const now = new Date();
    const add = mem.map(m => { const sel = ((b.sel || {})[m.k] || []).slice(0, 7); while(sel.length < 7) sel.push(-1); const p = points(sel);
      return [e.name, e.role === 'docente' ? 'Docente' : 'Comisión', g, m.p, m.rut, m.nombre, final ? 'Registrado' : 'En curso'].concat(sel.map(x => x >= 0 ? LV_NOM[x] : ''), [p == null ? '' : p, nota(p) == null ? '' : nota(p), now, JSON.stringify(sel), c.id]); });
    s.getRange(s.getLastRow() + 1, 1, add.length, H_EVAL.length).setValues(add);
    return {mine: evalMap(c.id, e.name)[e.name] || {}};
  },
  // Solo docentes: todas las notas, CP1-3 y evaluaciones de la planilla elegida
  summary(b){ docente(b); const c = curso(b), r = JSON.parse(c.json); return {roster: r, evals: evalMap(c.id), evaluadores: listaEvaluadores(r)}; },
  // Carga una planilla nueva o reemplaza la elegida (reemplazar conserva las notas)
  upload(b){
    const cs = cursos();
    if(!isAdmin(b)){ if(!cs.length) throw new Error('Para la primera carga usa la clave de administración del script.'); docente(b); }
    const r = b.roster, s = sh('Cursos', H_CURSOS), nombre = String(b.nombre || r.asignatura || 'Planilla').slice(0, 120);
    r.loadedAt = new Date().toISOString();
    if(b.reemplazar){ const c = cs.find(x => x.id === b.reemplazar); if(!c) throw new Error('No encontré la planilla a reemplazar');
      r.weights = JSON.parse(c.json).weights || r.weights; s.getRange(c.row, 2, 1, 3).setValues([[nombre, r.loadedAt, JSON.stringify(r)]]); return {curso: c.id}; }
    r.weights = r.weights || {doc: 70, com: 30, mode: 'pond'};
    const id = 'c' + Date.now().toString(36); s.appendRow([id, nombre, r.loadedAt, JSON.stringify(r)]); return {curso: id};
  },
  weights(b){ docente(b); const c = curso(b), r = JSON.parse(c.json); r.weights = b.weights; saveRoster(c, r); return {}; },
  reopen(b){ docente(b); const c = curso(b), first = cursos()[0].id, {s, v} = evalRows(); v.forEach((x, i) => { if(x[0] === b.evaluador && Number(x[2]) === Number(b.g) && cid(x, first) === c.id) s.getRange(i + 2, 7).setValue('En curso'); }); return {}; },
  // Borra todas las notas (de todos los evaluadores) de un grupo en la planilla elegida
  clearGroup(b){ docente(b); const c = curso(b), first = cursos()[0].id, {s, v} = evalRows(); const rows = [];
    v.forEach((x, i) => { if(x[0] && Number(x[2]) === Number(b.g) && cid(x, first) === c.id) rows.push(i + 2); }); deleteRows(s, rows); return {borradas: rows.length}; },
  // Elimina una planilla y sus notas
  deleteCurso(b){ docente(b); const c = curso(b), cs = cursos(), first = cs[0].id, {s, v} = evalRows(); const rows = [];
    v.forEach((x, i) => { if(x[0] && cid(x, first) === c.id) rows.push(i + 2); });
    deleteRows(s, rows); sh('Cursos').deleteRow(c.row); return {}; },
  release(b){ docente(b); const c = evaluadores().find(x => x.name === b.evaluador); if(c) sh('Evaluadores').getRange(c.row, 3).setValue(''); return {}; }
};
