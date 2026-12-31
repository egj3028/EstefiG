// EstefiG — backend (Google Apps Script). Fase 6: checklist + entrenamiento + medidas + alimentación (+despensa) + finanzas (meses automáticos) + gráficas.
// La clave NO va en el código: Proyecto > Configuración (engranaje) > Propiedades del script > CLAVE = tu clave.
const TZ = 'America/Bogota';
const EXCLUIR = null; // null = todos los eventos salen en el checklist. Ejemplo para ocultar: /Dormir/i

const SESIONES = {
  A: { n: 'A. Glúteo + isquios', ej: [['Hip thrust con barra', '4×8–12', 4], ['Peso muerto rumano con barra', '3×8–10', 3], ['Abducción con mini band', '3×15–20', 3], ['Dead bug', '2×10/lado', 2]] },
  B: { n: 'B. Espalda + core', ej: [['Remo con barra', '3×10', 3], ['Pull-apart con banda', '3×15', 3], ['Reverse fly / face pull con banda', '3×15', 3], ['Pallof press con banda', '3×10/lado', 3], ['Plancha (seg)', '3×30–40 s', 3]] },
  C: { n: 'C. Pierna + pantorrilla', ej: [['Sentadilla con barra', '4×8–10', 4], ['Sentadilla búlgara', '3×10/lado', 3], ['Pantorrilla de pie a una pierna', '4×12–20', 4]] },
  D: { n: 'D. Glúteo B + abdomen', ej: [['Hip thrust a una pierna', '3×10–12/lado', 3], ['Frog pump con banda', '3×20', 3], ['Reverse crunch', '3×12–15', 3], ['Plancha lateral (seg)', '2×30 s/lado', 2], ['Hollow hold (seg)', '2×20 s', 2]] },
  E: { n: 'E. Superior + pantorrilla', ej: [['Flexiones', '3×AMRAP−2', 3], ['Press militar con barra', '3×8–10', 3], ['Curl y extensión de tríceps', '2×15', 2], ['Pantorrilla', '4×15–20', 4]] },
  F: { n: 'F. Movilidad 15 min + caminata con Apolo', ej: [] }
};
// Antes del 18 ene 2027 (sin Comfama) y desde el 18 ene (con Comfama). 1=lun ... 7=dom. Viernes = descanso.
const SEMANA_A = { 1: ['A'], 2: ['B'], 3: ['C'], 4: ['D'], 5: [], 6: ['E'], 7: ['F'] };
const SEMANA_B = { 1: [], 2: ['B', 'C'], 3: [], 4: ['D'], 5: [], 6: ['A', 'E'], 7: ['F'] };
const H_ENT = ['Fecha', 'Sesion', 'Ejercicio', 'Serie', 'Reps/seg', 'Peso kg o banda', 'RIR', 'Registrado', 'Actualizado'];
const MED_CAMPOS = ['peso', 'cintura', 'cadera', 'gluteo', 'muslo_i', 'muslo_d', 'pantorrilla_i', 'pantorrilla_d', 'brazo_i', 'brazo_d', 'dolor'];
const H_MED = ['Fecha', 'Peso kg', 'Cintura cm', 'Cadera cm', 'Glúteo cm', 'Muslo izq cm', 'Muslo der cm', 'Pantorrilla izq cm', 'Pantorrilla der cm', 'Brazo izq cm', 'Brazo der cm', 'Dolor espalda/cuello 0-10', 'Registrado', 'Actualizado'];

// Alimentación. Menu/Mercado/Prep los llenan las skills cada semana; Comidas lo llena la app.
const H_PLAN = ['Fecha', 'Sesion', 'Ejercicio', 'Objetivo', 'Series', 'Nota']; // Plan de entrenamiento por fecha (lo llena la skill; si no hay filas se usa el plan del código)
const H_MENU = ['Fecha', 'Comida', 'Plato', 'Con Hugo'];
const H_COM = ['Fecha', 'Comida', 'Lo que comi', 'Registrado', 'Actualizado'];
const H_MER = ['Semana', 'Item', 'Estado', 'Actualizado'];      // Estado: Falta | Pedido | Tengo
const H_PREP = ['Semana', 'Orden', 'Preparacion', 'Estado', 'Actualizado']; // Estado: Pendiente | En proceso | Hecho
const H_PASOS = ['Semana', 'Paso', 'Preparacion', 'Instruccion', 'Min', 'Hecho', 'Actualizado']; // Plan de cocción de la semana, paso a paso (lo llena la skill). Hecho = Si | vacío
const H_DES = ['Item', 'Estado', 'Llego', 'Ubicacion', 'Basico', 'Actualizado']; // Despensa (lo que tengo hoy). Estado: Tengo | Poco | Se acabó. Basico = Si → si se acaba, vuelve a Mercado como Falta

function hojaN_(nombre, enc) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nombre);
  if (!sh) { sh = ss.insertSheet(nombre); sh.appendRow(enc); sh.setFrozenRows(1); }
  else if (sh.getRange(1, 1, 1, enc.length).getValues()[0].join('|') !== enc.join('|')) sh.getRange(1, 1, 1, enc.length).setValues([enc]);
  return sh;
}
// Momento exacto en que registraste (hora del celular si viene, para que funcione sin conexión)
function ts_(p) { const d = p && p.ts ? new Date(p.ts) : new Date(); return Utilities.formatDate(isNaN(d) ? new Date() : d, TZ, 'yyyy-MM-dd HH:mm:ss'); }
// Línea de tiempo: cada cambio queda registrado y nunca se borra
function log_(p, hoja, clave, datos) { hojaN_('Historial', ['Momento', 'Hoja', 'Clave', 'Datos']).appendRow([ts_(p), hoja, clave, JSON.stringify(datos)]); }
const f_ = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v);
const num_ = v => (v === '' || v == null) ? '' : Number(v);
const val_ = v => (v === '' || v == null) ? '' : (isNaN(Number(v)) ? String(v) : Number(v)); // kg o nombre de banda

// La clave ya no viaja en la URL: la app envía todo por POST (form-urlencoded). GET queda desactivado.
function doGet(e) { return out_({ error: 'usa POST' }); }
function doPost(e) { return handle_(e); }

function handle_(e) {
  const p = e.parameter || {};
  const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
  if (!clave || p.key !== clave) return out_({ error: 'clave' });
  const escribe = ['check', 'setlog', 'medida', 'comida', 'mercadoset', 'mercadoadd', 'prepset', 'pasoset', 'despset', 'llegopedido', 'finmov', 'cobro', 'cobraradd', 'pagodebo', 'cierreset', 'finedit', 'findel'].indexOf(p.action) >= 0;
  const lock = LockService.getScriptLock();
  try {
    if (escribe) lock.waitLock(15000);
    switch (p.action) {
      case 'check': return out_(check_(p));
      case 'plan': return out_(plan_(p.date));
      case 'sets': return out_(sets_(p));
      case 'setlog': return out_(setlog_(p));
      case 'medida': return out_(medida_(p));
      case 'medidas': return out_(medidas_());
      case 'menu': return out_(menu_(p.date));
      case 'comida': return out_(comida_(p));
      case 'mercado': return out_(mercado_(p.date));
      case 'mercadoset': return out_(mercadoset_(p));
      case 'mercadoadd': return out_(mercadoadd_(p));
      case 'prep': return out_(prep_(p.date));
      case 'prepset': return out_(prepset_(p));
      case 'prepsemanas': return out_(prepsemanas_());
      case 'prepdet': return out_(prepdet_(p.sem));
      case 'pasoset': return out_(pasoset_(p));
      case 'despensa': return out_(despensa_());
      case 'despset': return out_(despset_(p));
      case 'llegopedido': return out_(llegopedido_(p));
      case 'finmeses': return out_(finmeses_());
      case 'entgraf': return out_(entgraf_());
      case 'findia': return out_(findia_(p.date));
      case 'finhist': return out_(finhist_());
      case 'fincat': return out_(fincat_(p.mes));
      case 'finopts': return out_(finopts_(p.mes));
      case 'finmov': return out_(movAdd_(p));
      case 'finmovs': return out_(movs_());
      case 'finedit': return out_(movEdit_(p));
      case 'findel': return out_(movDel_(p));
      case 'finmes': return out_(finmes_(p.mes));
      case 'cobrar': return out_(cobrar_());
      case 'cobro': return out_(cobro_(p));
      case 'cobraradd': return out_(cobraradd_(p));
      case 'pagodebo': return out_(pagodebo_(p));
      case 'cierre': return out_(cierre_(p.mes));
      case 'cierreset': return out_(cierreset_(p));
      default: return out_(hoy_(p.date));
    }
  } catch (err) { return out_({ error: String(err) }); }
  finally { if (escribe) lock.releaseLock(); }
}

// ---------- Checklist (Calendar) ----------
function hoy_(fecha) {
  fecha = fecha || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const ini = new Date(fecha + 'T00:00:00-05:00'), fin = new Date(ini.getTime() + 86400000);
  const hechos = {};
  hojaN_('Checks', ['Fecha', 'EventoID', 'Titulo', 'Hecho', 'Hora marcado']).getDataRange().getValues().slice(1).forEach(r => {
    if (f_(r[0]) === fecha && r[3] === true) hechos[r[1]] = true;
  });
  const items = CalendarApp.getDefaultCalendar().getEvents(ini, fin)
    .filter(ev => !ev.isAllDayEvent() && ev.getStartTime() >= ini && (!EXCLUIR || !EXCLUIR.test(ev.getTitle())))
    .map(ev => {
      const id = ev.getId() + '|' + Utilities.formatDate(ev.getStartTime(), TZ, 'HHmm');
      return { id, titulo: ev.getTitle().trim(), ini: Utilities.formatDate(ev.getStartTime(), TZ, 'HH:mm'),
               fin: Utilities.formatDate(ev.getEndTime(), TZ, 'HH:mm'), hecho: !!hechos[id] };
    });
  return { fecha, items };
}

function check_(p) {
  const sh = hojaN_('Checks', ['Fecha', 'EventoID', 'Titulo', 'Hecho', 'Hora marcado']);
  const hecho = p.done === '1', datos = sh.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.date && datos[i][1] === p.id) {
      sh.getRange(i + 1, 4, 1, 2).setValues([[hecho, hecho ? ts_(p) : '']]);
      return { ok: true };
    }
  }
  sh.appendRow([p.date, p.id, p.title || '', hecho, hecho ? ts_(p) : '']);
  return { ok: true };
}

// ---------- Entrenamiento ----------
function planHoja_(fecha) {
  const filas = hojaN_('PlanEnt', H_PLAN).getDataRange().getValues().slice(1).filter(r => f_(r[0]) === fecha && String(r[1]).trim());
  if (!filas.length) return null;
  const ses = [], idx = {}; let nota = '';
  filas.forEach(r => {
    const k = String(r[1]).trim();
    if (!(k in idx)) { idx[k] = ses.length; ses.push({ k, nombre: k, ej: [] }); }
    if (r[5] && !nota) nota = String(r[5]);
    if (String(r[2]).trim()) ses[idx[k]].ej.push({ nombre: String(r[2]).trim(), obj: String(r[3]), series: Number(r[4]) || 3 });
  });
  const descanso = ses.every(x => /^descanso/i.test(x.nombre));
  return { fecha, sesiones: descanso ? [] : ses, nota, descanso };
}

function plan_(fecha) {
  fecha = fecha || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const ph = planHoja_(fecha); if (ph) return ph;
  const d = new Date(fecha + 'T12:00:00-05:00');
  const dow = Number(Utilities.formatDate(d, TZ, 'u'));
  const claves = (fecha >= '2027-01-18' ? SEMANA_B : SEMANA_A)[dow] || [];
  let nota = '';
  if (fecha >= '2026-12-14' && fecha <= '2026-12-20') nota = 'Semana 1 de reentrada: −2 series por sesión, RIR 3–4.';
  else if (fecha >= '2027-01-04' && fecha <= '2027-01-10') nota = 'Semana ligera (inicio en Generation): ~60% de las series.';
  else if (fecha >= '2026-12-21' && fecha <= '2027-01-03') nota = 'Semana de volumen completo. Si es un día malo, versión mínima: 2 ejercicios, 3 series (15 min) y cuenta como hecha.';
  const sesiones = claves.map(k => ({ k, nombre: SESIONES[k].n, ej: SESIONES[k].ej.map(x => ({ nombre: x[0], obj: x[1], series: x[2] })) }));
  return { fecha, sesiones, nota, descanso: claves.length === 0 };
}

function setlog_(p) {
  const sh = hojaN_('Entrenamiento', H_ENT), datos = sh.getDataRange().getValues(), ahora = ts_(p);
  const fila = [p.date, p.ses || '', p.ej, Number(p.serie), num_(p.reps), val_(p.peso), num_(p.rir)];
  const vacio = !p.reps && !p.peso && !p.rir;
  log_(p, 'Entrenamiento', p.date + ' | ' + p.ej + ' | serie ' + p.serie, vacio ? 'borrado' : fila);
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.date && datos[i][2] === p.ej && Number(datos[i][3]) === Number(p.serie)) {
      if (vacio) { sh.deleteRow(i + 1); return { ok: true }; }
      sh.getRange(i + 1, 1, 1, fila.length).setValues([fila]);
      if (!datos[i][7]) sh.getRange(i + 1, 8).setValue(ahora);
      sh.getRange(i + 1, 9).setValue(ahora);
      return { ok: true };
    }
  }
  if (!vacio) sh.appendRow(fila.concat([ahora, ahora]));
  return { ok: true };
}

function sets_(p) {
  const datos = hojaN_('Entrenamiento', H_ENT).getDataRange().getValues().slice(1);
  const hoy = [], prev = {};
  datos.forEach(r => {
    const f = f_(r[0]), s = { ej: r[2], serie: r[3], reps: r[4], peso: r[5], rir: r[6] };
    if (f === p.date) hoy.push(s);
    else if (f < p.date) {
      if (!prev[r[2]] || f > prev[r[2]].fecha) prev[r[2]] = { fecha: f, sets: [s] };
      else if (f === prev[r[2]].fecha) prev[r[2]].sets.push(s);
    }
  });
  return { hoy, prev };
}

function entgraf_() {
  return { filas: hojaN_('Entrenamiento', H_ENT).getDataRange().getValues().slice(1).map(r => ({ f: f_(r[0]), ej: String(r[2]), s: Number(r[3]), reps: r[4], peso: r[5], rir: r[6] })) };
}

// ---------- Medidas ----------
function medida_(p) {
  const sh = hojaN_('Medidas', H_MED), datos = sh.getDataRange().getValues(), ahora = ts_(p);
  const fila = [p.date].concat(MED_CAMPOS.map(c => num_(p[c])));
  log_(p, 'Medidas', p.date, fila);
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.date) {
      sh.getRange(i + 1, 1, 1, fila.length).setValues([fila]);
      if (!datos[i][fila.length]) sh.getRange(i + 1, fila.length + 1).setValue(ahora);
      sh.getRange(i + 1, fila.length + 2).setValue(ahora);
      return { ok: true };
    }
  }
  sh.appendRow(fila.concat([ahora, ahora])); return { ok: true };
}

function medidas_() {
  const filas = hojaN_('Medidas', H_MED).getDataRange().getValues().slice(1)
    .map(r => { const o = { fecha: f_(r[0]) }; MED_CAMPOS.forEach((c, i) => o[c] = r[i + 1]); return o; })
    .sort((a, b) => a.fecha < b.fecha ? 1 : -1);
  return { filas };
}

// ---------- Alimentación ----------
function menu_(fecha) {
  const items = hojaN_('Menu', H_MENU).getDataRange().getValues().slice(1).filter(r => f_(r[0]) === fecha)
    .map(r => ({ comida: String(r[1]), plato: String(r[2]), hugo: String(r[3]).trim() !== '' }));
  const reg = {};
  hojaN_('Comidas', H_COM).getDataRange().getValues().slice(1).forEach(r => { if (f_(r[0]) === fecha) reg[r[1]] = String(r[2]); });
  return { fecha, items, reg };
}

function comida_(p) {
  const sh = hojaN_('Comidas', H_COM), datos = sh.getDataRange().getValues(), ahora = ts_(p);
  const vacio = !String(p.texto || '').trim();
  log_(p, 'Comidas', p.date + ' | ' + p.comida, vacio ? 'borrado' : p.texto);
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.date && datos[i][1] === p.comida) {
      if (vacio) { sh.deleteRow(i + 1); return { ok: true }; }
      sh.getRange(i + 1, 3).setValue(p.texto); sh.getRange(i + 1, 5).setValue(ahora);
      return { ok: true };
    }
  }
  if (!vacio) sh.appendRow([p.date, p.comida, p.texto, ahora, ahora]);
  return { ok: true };
}

// Semana vigente = la más reciente cuya fecha de inicio es <= fecha (si no hay, la primera)
function semanaDe_(filas, fecha) {
  const ws = Array.from(new Set(filas.map(r => f_(r[0])))).filter(Boolean).sort();
  const ok = ws.filter(w => w <= fecha);
  return ok.length ? ok[ok.length - 1] : ws[0];
}

function mercado_(fecha) {
  const filas = hojaN_('Mercado', H_MER).getDataRange().getValues().slice(1), sem = semanaDe_(filas, fecha);
  return { semana: sem || '', items: filas.filter(r => f_(r[0]) === sem).map(r => ({ item: String(r[1]), estado: r[2] || 'Falta' })) };
}

function mercadoset_(p) {
  const sh = hojaN_('Mercado', H_MER), datos = sh.getDataRange().getValues();
  log_(p, 'Mercado', p.sem + ' | ' + p.item, p.estado);
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.sem && datos[i][1] === p.item) { sh.getRange(i + 1, 3, 1, 2).setValues([[p.estado, ts_(p)]]); return { ok: true }; }
  }
  sh.appendRow([p.sem, p.item, p.estado, ts_(p)]); return { ok: true };
}

function mercadoadd_(p) {
  const sh = hojaN_('Mercado', H_MER), datos = sh.getDataRange().getValues();
  const item = String(p.item || '').trim();
  if (!item) return { ok: true };
  log_(p, 'Mercado', p.sem + ' | ' + item, 'agregado');
  for (let i = 1; i < datos.length; i++) if (f_(datos[i][0]) === p.sem && datos[i][1] === item) return { ok: true };
  sh.appendRow([p.sem, item, p.estado || 'Falta', ts_(p)]); return { ok: true };
}

function prep_(fecha) {
  const filas = hojaN_('Prep', H_PREP).getDataRange().getValues().slice(1), sem = semanaDe_(filas, fecha);
  return { semana: sem || '', items: filas.filter(r => f_(r[0]) === sem).sort((a, b) => a[1] - b[1])
    .map(r => ({ orden: Number(r[1]), paso: String(r[2]), estado: r[3] || 'Pendiente' })) };
}

function prepset_(p) {
  const sh = hojaN_('Prep', H_PREP), datos = sh.getDataRange().getValues();
  log_(p, 'Prep', p.sem + ' | ' + p.orden, p.estado);
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.sem && Number(datos[i][1]) === Number(p.orden)) { sh.getRange(i + 1, 4, 1, 2).setValues([[p.estado, ts_(p)]]); return { ok: true }; }
  }
  return { error: 'paso no existe' };
}

// ---------- Prep meal por semana (lista de semanas + detalle paso a paso) ----------
const siH_ = v => String(v).toLowerCase() === 'si';
function prepsemanas_() {
  const w = {};
  const get = s => (w[s] = w[s] || { semana: s, preps: 0, prepsHechas: 0, pasos: 0, pasosHechos: 0, min: 0 });
  hojaN_('Prep', H_PREP).getDataRange().getValues().slice(1).forEach(r => { const s = f_(r[0]); if (!s) return; const o = get(s); o.preps++; if (r[3] === 'Hecho') o.prepsHechas++; });
  hojaN_('PrepPasos', H_PASOS).getDataRange().getValues().slice(1).forEach(r => { const s = f_(r[0]); if (!s) return; const o = get(s); o.pasos++; o.min += N_(r[4]); if (siH_(r[5])) o.pasosHechos++; });
  return { hoy: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), semanas: Object.keys(w).sort().reverse().map(k => w[k]) };
}

function prepdet_(sem) {
  const preps = hojaN_('Prep', H_PREP).getDataRange().getValues().slice(1).filter(r => f_(r[0]) === sem)
    .sort((a, b) => a[1] - b[1]).map(r => ({ orden: Number(r[1]), paso: String(r[2]), estado: r[3] || 'Pendiente' }));
  const pasos = hojaN_('PrepPasos', H_PASOS).getDataRange().getValues().slice(1).filter(r => f_(r[0]) === sem)
    .sort((a, b) => a[1] - b[1]).map(r => ({ n: Number(r[1]), prep: String(r[2]), texto: String(r[3]), min: N_(r[4]), hecho: siH_(r[5]) }));
  return { semana: sem, preps, pasos };
}

function pasoset_(p) {
  const sh = hojaN_('PrepPasos', H_PASOS), datos = sh.getDataRange().getValues();
  log_(p, 'PrepPasos', p.sem + ' | paso ' + p.n, p.hecho);
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.sem && Number(datos[i][1]) === Number(p.n)) { sh.getRange(i + 1, 6, 1, 2).setValues([[p.hecho === '1' ? 'Si' : '', ts_(p)]]); return { ok: true }; }
  }
  return { error: 'paso no existe' };
}

// ---------- Despensa ----------
function despensa_() {
  const f = hojaN_('Despensa', H_DES).getDataRange().getValues().slice(1).filter(r => String(r[0]).trim());
  return { items: f.map(r => ({ item: String(r[0]).trim(), estado: String(r[1]) || 'Tengo', llego: r[2] === '' ? '' : f_(r[2]), ubic: String(r[3]), basico: String(r[4]).toLowerCase() === 'si' })) };
}

// Crea o actualiza un ítem; solo cambia los campos que vienen en p (estado, llego, ubic, basico = '1'/'0')
function despset_(p) {
  const sh = hojaN_('Despensa', H_DES), datos = sh.getDataRange().getValues(), item = String(p.item || '').trim(), ahora = ts_(p);
  if (!item) return { ok: true };
  log_(p, 'Despensa', item, { estado: p.estado, llego: p.llego, ubic: p.ubic, basico: p.basico });
  let basico = p.basico === '1';
  let hecho = false;
  for (let i = 1; i < datos.length && !hecho; i++) {
    if (String(datos[i][0]).trim() !== item) continue;
    if (p.estado) sh.getRange(i + 1, 2).setValue(p.estado);
    if (p.llego) sh.getRange(i + 1, 3).setValue(p.llego);
    if (p.ubic !== undefined) sh.getRange(i + 1, 4).setValue(p.ubic);
    if (p.basico !== undefined) sh.getRange(i + 1, 5).setValue(basico ? 'Si' : ''); else basico = String(datos[i][4]).toLowerCase() === 'si';
    sh.getRange(i + 1, 6).setValue(ahora); hecho = true;
  }
  if (!hecho) sh.appendRow([item, p.estado || 'Tengo', p.llego || '', p.ubic || '', basico ? 'Si' : '', ahora]);
  // Un básico que se acabó vuelve a la lista de mercado de la semana
  if (p.estado === 'Se acabó' && basico) {
    const hoy = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    const sem = p.sem || semanaDe_(hojaN_('Mercado', H_MER).getDataRange().getValues().slice(1), hoy) || hoy;
    mercadoset_({ ts: p.ts, sem, item, estado: 'Falta' });
  }
  return { ok: true };
}

// "Llegó el pedido": lo que estaba en Pedido de esa semana pasa a Tengo y entra a la despensa con la fecha de llegada
function llegopedido_(p) {
  const sh = hojaN_('Mercado', H_MER), datos = sh.getDataRange().getValues(), ahora = ts_(p);
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(p.date || '') ? p.date : Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  let n = 0;
  for (let i = 1; i < datos.length; i++) {
    if (f_(datos[i][0]) === p.sem && datos[i][2] === 'Pedido') {
      sh.getRange(i + 1, 3, 1, 2).setValues([['Tengo', ahora]]);
      despset_({ ts: p.ts, item: String(datos[i][1]), estado: 'Tengo', llego: fecha });
      n++;
    }
  }
  log_(p, 'Mercado', p.sem + ' | llegó el pedido', n);
  return { ok: true, n };
}

// ---------- Finanzas (Google Sheet Finanzas_Estefania) ----------
// La app solo AGREGA filas a MOVIMIENTOS (columnas A, C..J); B (Mes) y K (COP final) son fórmulas y no se tocan.
const FIN_ID = '1-u2CRQaqfW6duVcCS_lj97h2Al480LQfQdJ00LhJeAA';
const POR_COBRAR = 'Por cobrar';
const finSS_ = () => SpreadsheetApp.openById(FIN_ID);
const finTab_ = n => { const t = finSS_().getSheetByName(n); if (!t) throw 'No existe la pestaña ' + n; return t; };

// Ejecutar UNA vez desde el editor (aparece en el menú de funciones) para autorizar el acceso al Sheet de Finanzas.
function autorizar() { Logger.log('Acceso OK a: ' + finSS_().getName()); }

// ---- Pestañas de mes: se crean solas (copia del mes anterior) la primera vez que se necesitan; nunca de un mes futuro ----
const MES_RE = /^\d{4}-\d{2}$/;
const mesHoy_ = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
const mesSig_ = m => { const y = Number(m.slice(0, 4)), n = Number(m.slice(5)); return n === 12 ? (y + 1) + '-01' : y + '-' + ('0' + (n + 1)).slice(-2); };
const tabsMes_ = () => finSS_().getSheets().map(s => s.getName()).filter(n => MES_RE.test(n)).sort();

function asegurarMes_(mes) {
  const ss = finSS_();
  if (!MES_RE.test(String(mes))) throw 'mes inválido: ' + mes;
  if (ss.getSheetByName(mes)) return;
  if (mes > mesHoy_()) throw 'Ese mes todavía no llega';
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const previos = tabsMes_().filter(n => n < mes);
    if (!previos.length) throw 'No hay un mes anterior para copiar (' + mes + ')';
    let prev = previos[previos.length - 1];
    while (prev < mes) {
      const sig = mesSig_(prev);
      if (!ss.getSheetByName(sig)) crearMes_(ss, prev, sig);
      prev = sig;
    }
  } finally { lock.releaseLock(); }
}

// Mismos pasos de la nota de la pestaña: copiar, renombrar AAAA-MM, cambiar B3, borrar TRM cierre, columna ok y Real al cierre
function crearMes_(ss, prev, nuevo) {
  const t = ss.getSheetByName(prev).copyTo(ss);
  t.setName(nuevo);
  t.getRange('B3').setValue(Number(nuevo.replace('-', '')));
  t.getRange('E3').clearContent();
  t.getRange('G16:G65').clearContent();
  t.getRange('Q16:Q55').clearContent();
  // HISTÓRICO: fila nueva para el mes (copia las fórmulas de la última fila)
  const h = ss.getSheetByName('HISTÓRICO'), num = Number(nuevo.replace('-', ''));
  if (h) {
    const a = h.getRange(5, 1, 60, 1).getValues();
    let ultima = 0, existe = false;
    a.forEach((r, i) => { if (/^\d{6}$/.test(String(r[0]).trim())) { ultima = 5 + i; if (Number(r[0]) === num) existe = true; } });
    if (ultima && !existe) {
      h.insertRowAfter(ultima);
      h.getRange(ultima, 1, 1, 12).copyTo(h.getRange(ultima + 1, 1, 1, 12));
      h.getRange(ultima + 1, 1).setValue(num);
    }
  }
  SpreadsheetApp.flush();
  log_({}, 'Finanzas', 'MES CREADO ' + nuevo, 'copia de ' + prev);
}

// Para activar la creación aun sin abrir la app (opcional): ejecutar UNA vez activarCreacionAutomatica()
function crearMesActual_() { asegurarMes_(mesHoy_()); }
function activarCreacionAutomatica() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'crearMesActual_').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('crearMesActual_').timeBased().atHour(1).everyDays(1).inTimezone(TZ).create();
}

// Meses para los desplegables: tabs = tienen pestaña mensual; todos = tabs + los del histórico (nunca futuros)
function finmeses_() {
  try { asegurarMes_(mesHoy_()); } catch (e) {}
  const hoy = mesHoy_(), tabs = tabsMes_().filter(m => m <= hoy);
  let hist = [];
  try { hist = finTab_('HISTÓRICO').getRange('A5:A60').getValues().map(r => String(r[0]).trim()).filter(x => /^\d{6}$/.test(x)).map(x => x.slice(0, 4) + '-' + x.slice(4)); } catch (e) {}
  return { tabs, todos: Array.from(new Set(tabs.concat(hist))).filter(m => m <= hoy).sort(), hoy };
}

function finopts_(mes) {
  try { if (mes <= mesHoy_()) asegurarMes_(mes); } catch (e) {}
  const plan = finTab_('PLAN');
  const cats = plan.getRange('A12:B61').getDisplayValues().filter(r => r[0]).map(r => ({ n: r[0], t: r[1] }));
  const cuentas = plan.getRange('A65:E104').getDisplayValues().filter(r => r[0] && r[4] !== 'No').map(r => ({ n: r[0], g: r[2], m: r[3] }));
  const tab = finSS_().getSheetByName(mes);
  const trm = (tab && tab.getRange('E4').getValue()) || plan.getRange('B4').getValue();
  return { cats, cuentas, trm };
}

function movAdd_(p) {
  const cache = CacheService.getScriptCache();
  if (p.uid && cache.get('f' + p.uid)) return { ok: true, dup: true };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.date || '') || !p.tipo || !p.cat) throw 'faltan datos';
  const usd = num_(p.usd), trm = num_(p.trm), cop = num_(p.cop);
  if (usd === '' && cop === '') throw 'falta el monto';
  const sh = finTab_('MOVIMIENTOS'), a = sh.getRange(5, 1, 996, 1).getValues();
  let last = 0; for (let i = 0; i < a.length; i++) if (a[i][0] !== '') last = i + 1;
  const r = 5 + last;
  if (r > 1000) throw 'MOVIMIENTOS está lleno (fila 1000)';
  sh.getRange(r, 1).setValue(Utilities.parseDate(p.date, TZ, 'yyyy-MM-dd'));
  sh.getRange(r, 3, 1, 8).setValues([[p.tipo, p.cat, p.detalle || '', p.desde || '', p.hacia || '', usd, usd !== '' ? trm : '', usd !== '' ? '' : cop]]);
  if (p.uid) cache.put('f' + p.uid, '1', 21600);
  log_(p, 'Finanzas', p.date + ' | ' + p.tipo + ' | ' + p.cat, [p.detalle, p.desde, p.hacia, usd, trm, cop]);
  return { ok: true, fila: r };
}

const movChk_ = r => [r[2], r[3], r[4], f_(r[0]), r[10]].join('|');
function movs_() {
  const sh = finTab_('MOVIMIENTOS'), a = sh.getRange(5, 1, 996, 1).getValues();
  let last = 0; for (let i = 0; i < a.length; i++) if (a[i][0] !== '') last = i + 1;
  if (!last) return { filas: [] };
  const n = Math.min(80, last), r0 = 5 + last - n, v = sh.getRange(r0, 1, n, 11).getValues();
  // Las filas eliminadas quedan vacías: no se muestran (se toman las últimas 25 con datos)
  return { filas: v.map((r, i) => ({ r, row: r0 + i })).filter(o => o.r[0] !== '').slice(-25).map(({ r, row }) => ({ row, chk: movChk_(r), fecha: f_(r[0]), tipo: String(r[2]), cat: String(r[3]), detalle: String(r[4]), desde: String(r[5]), hacia: String(r[6]), usd: r[7], trm: r[8], cop: r[9], k: N_(r[10]) })).reverse() };
}

// Editar / eliminar: se verifica que la fila siga siendo la misma (por si se movió algo en el Excel)
function movCheck_(sh, p) {
  const row = Number(p.row);
  if (row < 5 || row > 1000) throw 'fila inválida';
  const r = sh.getRange(row, 1, 1, 11).getValues()[0];
  if (movChk_(r) !== p.chk) throw 'Ese movimiento cambió en el Excel; recarga y vuelve a intentar';
  return row;
}
function movEdit_(p) {
  const cache = CacheService.getScriptCache();
  if (p.uid && cache.get('f' + p.uid)) return { ok: true, dup: true };
  const sh = finTab_('MOVIMIENTOS'), row = movCheck_(sh, p);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.date || '') || !p.tipo || !p.cat) throw 'faltan datos';
  const usd = num_(p.usd), trm = num_(p.trm), cop = num_(p.cop);
  if (usd === '' && cop === '') throw 'falta el monto';
  sh.getRange(row, 1).setValue(Utilities.parseDate(p.date, TZ, 'yyyy-MM-dd'));
  sh.getRange(row, 3, 1, 8).setValues([[p.tipo, p.cat, p.detalle || '', p.desde || '', p.hacia || '', usd, usd !== '' ? trm : '', usd !== '' ? '' : cop]]);
  if (p.uid) cache.put('f' + p.uid, '1', 21600);
  log_(p, 'Finanzas', 'EDITADO fila ' + row, [p.chk, p.date, p.tipo, p.cat, p.detalle, p.desde, p.hacia, usd, trm, cop]);
  return { ok: true };
}
function movDel_(p) {
  const cache = CacheService.getScriptCache();
  if (p.uid && cache.get('f' + p.uid)) return { ok: true, dup: true };
  const sh = finTab_('MOVIMIENTOS'), row = movCheck_(sh, p);
  log_(p, 'Finanzas', 'ELIMINADO fila ' + row, p.chk);
  sh.getRange(row, 1).clearContent(); sh.getRange(row, 3, 1, 8).clearContent(); // B (Mes) y K (COP final) son fórmulas: se conservan
  if (p.uid) cache.put('f' + p.uid, '1', 21600);
  return { ok: true };
}

function finmes_(mes) {
  asegurarMes_(mes);
  const t = finTab_(mes), res = t.getRange('A7:D13').getDisplayValues(), g = t.getRange('G6:H13').getDisplayValues();
  return { mes, res, sem: g[0][1], extra: g.slice(1) };
}

// Por cobrar: filas 5-18 (me deben) y 24-31 (yo debo) de POR COBRAR
function cobrar_() {
  const t = finTab_('POR COBRAR'), d = t.getRange('A5:F18').getValues(), o = t.getRange('A24:G31').getValues();
  const fila = (r, i, base) => ({ row: base + i, fecha: f_(r[0]), quien: String(r[1]), concepto: String(r[2]), monto: N_(r[3]), cobrado: N_(r[4]), pend: N_(r[3]) - N_(r[4]) });
  return { deben: d.map((r, i) => r[3] === '' ? null : fila(r, i, 5)).filter(Boolean), debo: o.map((r, i) => r[3] === '' ? null : fila(r, i, 24)).filter(Boolean) };
}
const N_ = v => Number(v) || 0;

function cobraradd_(p) {
  const t = finTab_('POR COBRAR'), deben = p.lista !== 'debo', base = deben ? 5 : 24, n = deben ? 14 : 8;
  if (p.uid && CacheService.getScriptCache().get('f' + p.uid)) return { ok: true, dup: true };
  const v = t.getRange(base, 1, n, 4).getValues();
  let k = -1; for (let i = 0; i < n; i++) if (v[i][0] === '' && v[i][3] === '') { k = i; break; }
  if (k < 0) throw 'No hay filas libres en esa lista de POR COBRAR';
  t.getRange(base + k, 1, 1, 5).setValues([[Utilities.parseDate(p.date, TZ, 'yyyy-MM-dd'), p.quien, p.concepto, N_(p.monto), 0]]);
  if (deben && p.desde) movAdd_({ ts: p.ts, uid: p.uid, date: p.date, tipo: 'Traslado', cat: 'Traslado entre cuentas', detalle: 'Préstamo a ' + p.quien + ': ' + p.concepto, desde: p.desde, hacia: POR_COBRAR, cop: N_(p.monto) });
  else if (p.uid) CacheService.getScriptCache().put('f' + p.uid, '1', 21600);
  log_(p, 'POR COBRAR', p.lista + ' | ' + p.quien, [p.concepto, p.monto]);
  return { ok: true };
}

// Te devuelven plata: sube "Cobrado" y registra el movimiento según el modo (traslado | reintegro | ingreso)
function cobro_(p) {
  const cache = CacheService.getScriptCache();
  if (p.uid && cache.get('f' + p.uid)) return { ok: true, dup: true };
  const t = finTab_('POR COBRAR'), row = Number(p.row), ab = N_(p.abono);
  if (row < 5 || row > 18 || ab <= 0) throw 'datos de cobro inválidos';
  const c = t.getRange(row, 5); c.setValue(N_(c.getValue()) + ab);
  const q = t.getRange(row, 2).getValue();
  const base = { ts: p.ts, date: p.date, cop: ab, hacia: p.hacia };
  if (p.modo === 'traslado') movAdd_(Object.assign(base, { tipo: 'Traslado', cat: 'Traslado entre cuentas', detalle: 'Me devolvió ' + q, desde: POR_COBRAR }));
  else if (p.modo === 'reintegro') movAdd_(Object.assign(base, { tipo: 'Reintegro', cat: p.cat, detalle: 'Me pagó ' + q }));
  else movAdd_(Object.assign(base, { tipo: 'Ingreso', cat: p.cat || 'Otros ingresos', detalle: 'Me pagó ' + q }));
  if (p.uid) cache.put('f' + p.uid, '1', 21600);
  return { ok: true };
}

function pagodebo_(p) {
  const t = finTab_('POR COBRAR'), row = Number(p.row), ab = N_(p.abono);
  if (row < 24 || row > 31 || ab <= 0) throw 'datos inválidos';
  if (p.uid && CacheService.getScriptCache().get('f' + p.uid)) return { ok: true, dup: true };
  const c = t.getRange(row, 5); c.setValue(N_(c.getValue()) + ab);
  if (p.uid) CacheService.getScriptCache().put('f' + p.uid, '1', 21600);
  log_(p, 'POR COBRAR', 'pago deuda fila ' + row, ab);
  return { ok: true };
}

// Cierre de mes: columna Q ("Real al cierre") de la pestaña AAAA-MM; cuentas en J16:J55
function cierre_(mes) {
  asegurarMes_(mes);
  const t = finTab_(mes), d = t.getRange('J16:U55').getDisplayValues(), q = t.getRange('Q16:Q55').getValues();
  return { mes, cuentas: d.map((r, i) => r[0] === '' ? null : { n: r[0], g: r[1], m: r[2], exp: r[6], real: q[i][0], dif: r[11] }).filter(Boolean) };
}

function cierreset_(p) {
  const t = finTab_(p.mes), j = t.getRange('J16:J55').getValues();
  for (let i = 0; i < j.length; i++) {
    if (j[i][0] === p.cuenta) { t.getRange(16 + i, 17).setValue(num_(p.real)); log_(p, 'Cierre ' + p.mes, p.cuenta, p.real); return { ok: true }; }
  }
  throw 'cuenta no encontrada en ' + p.mes;
}

// Movimientos de un día (para el resumen de Inicio)
function findia_(fecha) {
  const v = finTab_('MOVIMIENTOS').getRange(5, 1, 996, 11).getValues();
  return { fecha, filas: v.filter(r => r[0] !== '' && f_(r[0]) === fecha).map(r => ({ tipo: String(r[2]), cat: String(r[3]), detalle: String(r[4]), cop: N_(r[10]) })) };
}

// Gráficas de finanzas
function finhist_() {
  const v = finTab_('HISTÓRICO').getRange('A5:L40').getValues();
  return { meses: v.filter(r => /^\d{6}$/.test(String(r[0]).trim())).map(r => ({ m: String(r[0]).trim(), ing: N_(r[2]), gas: N_(r[3]), aho: N_(r[4]), pat: N_(r[11]) })) };
}

// Gasto neto por categoría del mes = Gasto − Reintegro (igual que "Total gastos" de la pestaña mensual)
function fincat_(mes) {
  const m = parseInt(String(mes).replace('-', ''), 10), v = finTab_('MOVIMIENTOS').getRange(5, 2, 996, 10).getValues(), t = {};
  v.forEach(r => {
    if (Number(r[0]) !== m) return;
    const k = String(r[2]) || 'Sin categoría', x = N_(r[9]);
    if (r[1] === 'Gasto') t[k] = (t[k] || 0) + x; else if (r[1] === 'Reintegro') t[k] = (t[k] || 0) - x;
  });
  return { mes, cats: Object.keys(t).map(k => ({ n: k, v: Math.round(t[k]) })).filter(c => c.v > 0).sort((a, b) => b.v - a.v) };
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
