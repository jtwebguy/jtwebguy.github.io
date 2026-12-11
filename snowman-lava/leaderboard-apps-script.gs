/**
 * Snowman Lava Hop – leaderboard backend for a Google Sheet.
 *
 * Setup (one time):
 *  1. Open the sheet → Extensions → Apps Script, paste this whole file, Save.
 *  2. Deploy → New deployment → type "Web app"
 *       Execute as: Me      Who has access: Anyone
 *  3. Authorize, copy the Web app URL (ends in /exec) and put it in
 *     SCORES_URL near the top of snowman-lava/index.html.
 *
 * Rows written to the first sheet: Date | Name | Score | Gifts | Seconds
 */
const MAX_SCORE = 100000;

function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheets()[0];
  if (sh.getLastRow() === 0) sh.appendRow(['Date', 'Name', 'Score', 'Gifts', 'Seconds']);
  return sh;
}

function cleanName_(n) {
  n = String(n || '').replace(/[\u0000-\u001f]/g, '').trim().slice(0, 16);
  n = n.replace(/^[=+\-@\t\r]+/, '');           // no spreadsheet formulas
  return n || 'Snowman';
}

function top_(n) {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 5).getValues()
    .map(r => ({ name: String(r[1]), score: Number(r[2]) || 0, gifts: Number(r[3]) || 0, secs: Number(r[4]) || 0 }));
  rows.sort((a, b) => b.score - a.score);
  return rows.slice(0, n);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, top: top_(10) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const score = Math.max(0, Math.min(MAX_SCORE, Math.floor(Number(d.score) || 0)));
    const gifts = Math.max(0, Math.min(9999, Math.floor(Number(d.gifts) || 0)));
    const secs = Math.max(0, Math.min(36000, Math.floor(Number(d.secs) || 0)));
    const sh = sheet_();
    sh.appendRow([new Date(), cleanName_(d.name), score, gifts, secs]);
    const all = sh.getRange(2, 3, sh.getLastRow() - 1, 1).getValues().map(r => Number(r[0]) || 0);
    const rank = 1 + all.filter(s => s > score).length;
    return json_({ ok: true, rank, top: top_(10) });
  } finally {
    lock.releaseLock();
  }
}
