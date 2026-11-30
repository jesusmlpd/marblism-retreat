// Retiro Marblism: guarda respuestas en este Google Sheet.
// Pegar en Extensiones > Apps Script del Sheet y publicar como app web
// (Ejecutar como: yo, Quién tiene acceso: cualquier usuario).
// Al cambiar este código: Implementar > Gestionar implementaciones > editar > Nueva versión
// (así la URL /exec sigue siendo la misma).

// ---------- Encuesta de fechas (cerrada: quedó 9 al 16 de abril) ----------
const DATES = ['Mar 26-Apr 2', 'Apr 9-16', 'Apr 23-30'];
const SHEET = 'Respuestas abril';
const SUMMARY = 'Resumen abril';

// ---------- Votación de actividades (30 nov 2026) ----------
// Cada ronda tiene opciones A/B/C; gana la que tenga más votos.
// Un voto por persona: si alguien vuelve a votar con el mismo nombre, se actualiza su fila.
const VOTES = 'Votos actividades';
const VOTES_SUMMARY = 'Resumen actividades';
const ROUNDS = {
  r1: { label: 'Capítulo 1 · Agua', opts: { A: 'Yate + snorkel', B: 'Cenotes', C: 'Wakeboard' } },
  r2: { label: 'Capítulo 2 · Audaz', opts: { A: 'Tatuajes mini', B: 'MMA retreat', C: 'Caballos en la playa', D: 'Paintball' } },
  r3: { label: 'Capítulo 3 · Escapada opcional', opts: { A: 'Alrededores de Tulum', B: 'Playa del Carmen', C: 'Holbox' } }
};
// Sugerencias del equipo (con +1). Hoja: Fecha, Nombre, Idea, Likes, Id
const SUGGEST = 'Sugerencias';
const RKEYS = Object.keys(ROUNDS);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'vote') return json_(saveVote_(d));
    if (d.type === 'suggest') return json_(saveSuggestion_(d));
    if (d.type === 'like') return json_(likeSuggestion_(d));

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

// GET ?action=tally → conteo en vivo para la página.
function doGet(e) {
  return json_(Object.assign({ ok: true, suggestions: suggestions_() }, tally_()));
}

function suggestSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SUGGEST);
  if (sh) return sh;
  sh = ss.insertSheet(SUGGEST, 2);
  sh.appendRow(['Fecha', 'Nombre', 'Idea', 'Likes', 'Id']);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#ffd400');
  sh.setFrozenRows(1);
  return sh;
}

function suggestions_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUGGEST);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .filter(r => r[2] && r[4])
    .map(r => ({ name: String(r[1]).replace(/^'/, ''), idea: String(r[2]).replace(/^'/, ''), likes: Number(r[3]) || 0, id: String(r[4]), at: new Date(r[0]).getTime() }))
    .sort((a, b) => b.likes - a.likes || b.at - a.at)
    .slice(0, 60);
}

function saveSuggestion_(d) {
  const idea = clean_(d.idea).slice(0, 160);
  if (!idea) return { ok: false, error: 'missing' };
  const name = clean_(d.name).slice(0, 60) || 'Anónimo';
  const id = Utilities.getUuid().slice(0, 8);
  suggestSheet_().appendRow([new Date(), name, idea, 1, id]);
  return { ok: true, id: id, suggestions: suggestions_() };
}

function likeSuggestion_(d) {
  const sh = suggestSheet_();
  const delta = Number(d.delta) < 0 ? -1 : 1;
  if (sh.getLastRow() > 1) {
    const ids = sh.getRange(2, 5, sh.getLastRow() - 1, 1).getValues();
    const at = ids.findIndex(r => String(r[0]) === String(d.id));
    if (at >= 0) {
      const cell = sh.getRange(at + 2, 4);
      cell.setValue(Math.max(0, (Number(cell.getValue()) || 0) + delta));
    }
  }
  return { ok: true, suggestions: suggestions_() };
}

function saveVote_(d) {
  const name = clean_(d.name);
  if (!name) return { ok: false, error: 'missing' };
  const picks = RKEYS.map(k => {
    const v = String((d.picks || {})[k] || '').toUpperCase();
    return ROUNDS[k].opts[v] ? v + ' · ' + ROUNDS[k].opts[v] : '';
  });
  if (picks.some(p => !p)) return { ok: false, error: 'missing' };

  const sh = votesSetup_();
  const key = name.toLowerCase().replace(/\s+/g, ' ');
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues() : [];
  const at = rows.findIndex(r => String(r[0]).toLowerCase().replace(/\s+/g, ' ') === key);
  const row = [new Date(), name].concat(picks);
  if (at >= 0) sh.getRange(at + 2, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  return Object.assign({ ok: true, updated: at >= 0 }, tally_());
}

function tally_() {
  const counts = {};
  RKEYS.forEach(k => { counts[k] = {}; Object.keys(ROUNDS[k].opts).forEach(l => counts[k][l] = 0); });
  const voters = [];
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VOTES);
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2 + RKEYS.length).getValues().forEach(r => {
      if (!r[1]) return;
      voters.push(String(r[1]).replace(/^'/, '').split(' ')[0]);
      RKEYS.forEach((k, i) => {
        const letter = String(r[2 + i]).charAt(0);
        if (counts[k][letter] !== undefined) counts[k][letter]++;
      });
    });
  }
  return { counts: counts, voters: voters, total: voters.length };
}

function votesSetup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const header = ['Fecha', 'Nombre'].concat(RKEYS.map(k => ROUNDS[k].label));
  let sh = ss.getSheetByName(VOTES);
  if (!sh) {
    sh = ss.insertSheet(VOTES, 0);
    sh.appendRow(header);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold').setBackground('#ffd400');
    sh.setFrozenRows(1);
  }
  // Si cambiaron las opciones, actualiza encabezados y el resumen.
  const current = sh.getRange(1, 1, 1, header.length).getValues()[0].join('|');
  let sum = ss.getSheetByName(VOTES_SUMMARY);
  if (current !== header.join('|') || !sum) {
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#ffd400');
    if (!sum) sum = ss.insertSheet(VOTES_SUMMARY, 1);
    sum.clear();
    const rows = [['Capítulo', 'Opción', 'Votos']];
    RKEYS.forEach((k, i) => {
      const col = String.fromCharCode(67 + i); // C, D, E
      Object.keys(ROUNDS[k].opts).forEach(letter => {
        const label = letter + ' · ' + ROUNDS[k].opts[letter];
        rows.push([ROUNDS[k].label, label, "=COUNTIF('" + VOTES + "'!" + col + ':' + col + ',"' + label + '")']);
      });
    });
    rows.push(['', 'Total votantes', "=COUNTA('" + VOTES + "'!B:B)-1"]);
    sum.getRange(1, 1, rows.length, 3).setValues(rows);
    sum.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#ffd400');
  }
  return sh;
}

// Ejecutar una vez a mano tras cambiar opciones (o se hace solo con el primer voto).
function refresh() { votesSetup_(); suggestSheet_(); }

// Crea las hojas de fechas la primera vez.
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
