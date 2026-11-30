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
  r1: { label: 'Ronda 1 · Agua', opts: { A: 'Yate + snorkel', B: 'Snorkel en Cozumel', C: 'Cenotes' } },
  r2: { label: 'Ronda 2 · Valor', opts: { A: 'Tatuajes mini', B: 'MMA en resort fitness', C: 'Razers en la playa' } },
  r3: { label: 'Ronda 3 · Ciudad', opts: { A: 'Tour por Mérida', B: 'Tour por Playa del Carmen', C: 'Tulum pueblo + ruinas' } }
};
const RKEYS = Object.keys(ROUNDS);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === 'vote') return json_(saveVote_(d));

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
  return json_(Object.assign({ ok: true }, tally_()));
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
  RKEYS.forEach(k => counts[k] = { A: 0, B: 0, C: 0 });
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
  let sh = ss.getSheetByName(VOTES);
  if (sh) return sh;

  sh = ss.insertSheet(VOTES, 0);
  sh.appendRow(['Fecha', 'Nombre'].concat(RKEYS.map(k => ROUNDS[k].label)));
  sh.getRange(1, 1, 1, 2 + RKEYS.length).setFontWeight('bold').setBackground('#ffd400');
  sh.setFrozenRows(1);

  const sum = ss.insertSheet(VOTES_SUMMARY, 1);
  sum.appendRow(['Ronda', 'Opción', 'Votos']);
  RKEYS.forEach((k, i) => {
    const col = String.fromCharCode(67 + i); // C, D, E
    Object.keys(ROUNDS[k].opts).forEach(letter => {
      const label = letter + ' · ' + ROUNDS[k].opts[letter];
      sum.appendRow([ROUNDS[k].label, label, "=COUNTIF('" + VOTES + "'!" + col + ':' + col + ',"' + label + '")']);
    });
  });
  sum.appendRow(['', 'Total votantes', "=COUNTA('" + VOTES + "'!B:B)-1"]);
  sum.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#ffd400');
  return sh;
}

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
