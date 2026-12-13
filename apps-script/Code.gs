/**
 * Expenses app -> Google Sheet bridge.
 * In your tracker sheet: Extensions > Apps Script > + (Add a file) > Script, name it Expenses, paste this.
 * It can sit next to an existing Code.gs (e.g. an onEdit sort); no function names clash.
 * Change SECRET below to any password-like text, and type the same text into the app's Settings.
 */
const SECRET = 'change-me-to-something-long';
const SHEET_ID_GID = 986994929;   // the tab the app writes to (from the sheet's URL: #gid=...)

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.secret !== SECRET) return out({ok: false, error: 'Wrong secret'});
    const sh = targetSheet();
    if (body.action === 'ping') return out({ok: true, sheet: sh.getParent().getName() + ' / ' + sh.getName()});
    if (body.action !== 'append') return out({ok: false, error: 'Unknown action'});

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const props = PropertiesService.getScriptProperties();
      const seen = JSON.parse(props.getProperty('pushedIds') || '[]');
      const seenSet = new Set(seen);
      const rows = [], ids = [];
      (body.entries || []).forEach(en => {
        ids.push(en.id);                 // already-pushed ids are acknowledged, not re-added
        if (seenSet.has(en.id)) return;
        en.rows.forEach(r => rows.push(toCells(r)));
        seen.push(en.id); seenSet.add(en.id);
      });
      if (rows.length) {
        const start = lastDataRow(sh) + 1;
        sh.getRange(start, 1, rows.length, 11).setValues(rows);
        // Keep the sheet in date order (onEdit sorting does not run for script-added rows).
        const last = lastDataRow(sh);
        if (last > 2) sh.getRange(2, 1, last - 1, 11).sort({column: 1, ascending: true});
        // Same date look as the rest of the sheet, e.g. 08-Dec-2026.
        if (last > 1) sh.getRange(2, 1, last - 1, 1).setNumberFormat('dd-mmm-yyyy');
      }
      props.setProperty('pushedIds', JSON.stringify(seen.slice(-5000)));
      return out({ok: true, added: rows.length, ids: ids});
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return out({ok: false, error: String(err && err.message || err)});
  }
}

function doGet() {
  return out({ok: true, note: 'Expenses bridge is running. The app talks to it with POST.'});
}

function targetSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheets().find(s => s.getSheetId() === SHEET_ID_GID) || ss.getSheets()[0];
}

// Last row that has a date in column A (dropdowns further down don't count).
function lastDataRow(sh) {
  const n = Math.max(sh.getLastRow(), 1);
  const a = sh.getRange(1, 1, n, 1).getValues();
  for (let i = a.length - 1; i >= 0; i--) if (a[i][0] !== '' && a[i][0] !== null) return i + 1;
  return 1;
}

function toCells(r) {
  const [y, m, d] = String(r[0]).split('-').map(Number);
  const cells = r.slice(0, 11);
  cells[0] = new Date(y, m - 1, d);
  cells[3] = Number(cells[3]);
  while (cells.length < 11) cells.push('');
  return cells;
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
