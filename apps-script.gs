// Retiro Marblism: guarda cada respuesta de la encuesta en este Google Sheet.
// Pegar en Extensiones > Apps Script del Sheet y publicar como app web
// (Ejecutar como: yo, Quién tiene acceso: cualquier usuario).

// Fechas nuevas (12 nov 2026): viernes a viernes desde el 26 de marzo.
// Van a hojas nuevas; las respuestas de las fechas viejas se quedan en Respuestas y Resumen.
const DATES = ['Mar 26-Apr 2', 'Apr 9-16', 'Apr 23-30'];
const SHEET = 'Respuestas abril';
const SUMMARY = 'Resumen abril';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const name = clean_(d.name);
    const picked = (Array.isArray(d.dates) ? d.dates : []).filter(x => DATES.includes(x));
    if (!name || !picked.length) return json_({ ok: false, error: 'missing' });

    const sh = setup_();
    const allergies = clean_(d.allergies) || 'Ninguna';
    sh.appendRow([new Date(), name].concat(DATES.map(x => picked.includes(x) ? 'Sí' : 'No'), [allergies]));
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Crea las hojas nuevas la primera vez.
function setup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (sh) return sh;

  sh = ss.insertSheet(SHEET, 0);
  sh.appendRow(['Fecha', 'Nombre'].concat(DATES, ['Alergias']));
  sh.getRange(1, 1, 1, DATES.length + 3).setFontWeight('bold').setBackground('#ffd400');
  sh.setFrozenRows(1);

  const sum = ss.insertSheet(SUMMARY, 1);
  sum.appendRow(['Fechas', 'Pueden ir']);
  DATES.forEach((x, i) => {
    const col = String.fromCharCode(67 + i); // C, D, E
    sum.appendRow([x, "=COUNTIF('" + SHEET + "'!" + col + ':' + col + ',"Sí")']);
  });
  sum.appendRow(['Total respuestas', "=COUNTA('" + SHEET + "'!B:B)-1"]);
  sum.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#ffd400');
  return sh;
}

// Evita que un nombre como "=algo" se ejecute como fórmula.
function clean_(v) {
  const s = String(v || '').trim().slice(0, 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
