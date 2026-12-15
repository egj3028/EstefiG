// EstefiG — backend (Google Apps Script). Fase 3: checklist + entrenamiento + medidas + alimentación.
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
const H_MENU = ['Fecha', 'Comida', 'Plato', 'Con Hugo'];
const H_COM = ['Fecha', 'Comida', 'Lo que comi', 'Registrado', 'Actualizado'];
const H_MER = ['Semana', 'Item', 'Estado', 'Actualizado'];      // Estado: Falta | Pedido | Tengo
const H_PREP = ['Semana', 'Orden', 'Preparacion', 'Estado', 'Actualizado']; // Estado: Pendiente | En proceso | Hecho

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

function doGet(e) {
  const p = e.parameter || {};
  const clave = PropertiesService.getScriptProperties().getProperty('CLAVE');
  if (!clave || p.key !== clave) return out_({ error: 'clave' });
  const escribe = ['check', 'setlog', 'medida', 'comida', 'mercadoset', 'mercadoadd', 'prepset'].indexOf(p.action) >= 0;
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
function plan_(fecha) {
  fecha = fecha || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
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

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
