// EstefiG — backend (Google Apps Script). Fase 1: checklist del día desde Google Calendar + checks en Sheets.
// Pega esto en Extensiones > Apps Script de tu hoja "EstefiG_Datos".
const CLAVE = 'CAMBIA-ESTA-CLAVE-POR-UNA-LARGA'; // inventa una frase larga; la misma va en la app
const TZ = 'America/Bogota';
const EXCLUIR = null; // null = todos los eventos salen en el checklist. Ejemplo para ocultar: /Dormir/i

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Checks');
  if (!sh) { sh = ss.insertSheet('Checks'); sh.appendRow(['Fecha', 'EventoID', 'Titulo', 'Hecho', 'Hora marcado']); sh.setFrozenRows(1); }
  return sh;
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.key !== CLAVE) return out_({ error: 'clave' });
  try {
    if (p.action === 'check') return out_(check_(p));
    return out_(hoy_(p.date));
  } catch (err) { return out_({ error: String(err) }); }
}

function hoy_(fecha) {
  fecha = fecha || Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const ini = new Date(fecha + 'T00:00:00-05:00'), fin = new Date(ini.getTime() + 86400000);
  const hechos = {};
  hoja_().getDataRange().getValues().slice(1).forEach(r => {
    const f = r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0]);
    if (f === fecha && r[3] === true) hechos[r[1]] = true;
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
  const sh = hoja_(), hecho = p.done === '1', datos = sh.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    const f = datos[i][0] instanceof Date ? Utilities.formatDate(datos[i][0], TZ, 'yyyy-MM-dd') : String(datos[i][0]);
    if (f === p.date && datos[i][1] === p.id) {
      sh.getRange(i + 1, 4, 1, 2).setValues([[hecho, hecho ? new Date() : '']]);
      return { ok: true };
    }
  }
  sh.appendRow([p.date, p.id, p.title || '', hecho, hecho ? new Date() : '']);
  return { ok: true };
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
