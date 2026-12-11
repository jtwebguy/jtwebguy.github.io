/**
 * Snowman Lava Hop – leaderboard backend for a Google Sheet.
 *
 * Setup / update:
 *  1. Open the sheet → Extensions → Apps Script, replace everything with this file, Save.
 *  2. Deploy → Manage deployments → ✏️ → Version: New version → Deploy
 *     (first time: Deploy → New deployment → Web app, Execute as: Me, Who has access: Anyone)
 *  3. The Web app URL (…/exec) goes in SCORES_URL in snowman-lava/index.html.
 *
 * One row per player (their best run), on the first sheet:
 *   Date | Name | Score | Gifts | Seconds | PlayerId
 * Each browser sends a random PlayerId. A name belongs to the first PlayerId that
 * used it, so nobody else can post under that name.
 */
const MAX_SCORE = 100000;
const HEAD = ['Date', 'Name', 'Score', 'Gifts', 'Seconds', 'PlayerId'];

function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(HEAD);
  else if (sh.getRange(1, 6).getValue() !== 'PlayerId') sh.getRange(1, 1, 1, 6).setValues([HEAD]);
  return sh;
}

function rows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 6).getValues().map((r, k) => ({
    row: k + 2, name: String(r[1]), score: Number(r[2]) || 0, gifts: Number(r[3]) || 0, secs: Number(r[4]) || 0, id: String(r[5] || '')
  }));
}

function cleanName_(n) {
  n = String(n || '').replace(/[\u0000-\u001f]/g, '').replace(/\s+/g, ' ').trim().slice(0, 16);
  n = n.replace(/^[=+\-@\t\r]+/, '');           // no spreadsheet formulas
  return n || 'Snowman';
}

function top_(rows, n) {
  return rows.slice().sort((a, b) => b.score - a.score).slice(0, n)
    .map(r => ({ name: r.name, score: r.score, gifts: r.gifts, secs: r.secs }));
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, top: top_(rows_(sheet_()), 10) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const id = String(d.id || '');
    if (!/^[A-Za-z0-9-]{8,40}$/.test(id)) return json_({ ok: false, error: 'bad_id' });
    const name = cleanName_(d.name);
    const score = Math.max(0, Math.min(MAX_SCORE, Math.floor(Number(d.score) || 0)));
    const gifts = Math.max(0, Math.min(9999, Math.floor(Number(d.gifts) || 0)));
    const secs = Math.max(0, Math.min(36000, Math.floor(Number(d.secs) || 0)));

    const sh = sheet_();
    let rows = rows_(sh);
    const key = name.toLowerCase();
    if (rows.some(r => r.name.toLowerCase() === key && r.id !== id)) {
      return json_({ ok: false, error: 'name_taken' });
    }
    const mine = rows.find(r => r.id === id);
    let best = score, improved = true;
    if (mine) {
      sh.getRange(mine.row, 2).setValue(name);               // allow renaming
      if (score > mine.score) sh.getRange(mine.row, 1, 1, 5).setValues([[new Date(), name, score, gifts, secs]]);
      else { best = mine.score; improved = false; }
    } else {
      sh.appendRow([new Date(), name, score, gifts, secs, id]);
    }
    rows = rows_(sh);
    const rank = 1 + rows.filter(r => r.score > best).length;
    return json_({ ok: true, name, best, improved, rank, top: top_(rows, 10) });
  } finally {
    lock.releaseLock();
  }
}
