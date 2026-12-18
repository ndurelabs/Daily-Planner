// Sync backend for the offline Planner app.
// 1) Change TOKEN to your own long random text (same text goes in the app settings).
// 2) Deploy as Web app: Execute as "Me", Who has access "Anyone".

const TOKEN = 'CHANGE-ME-TO-A-LONG-RANDOM-TEXT';
const SHEET_NAME = 'Planner';

function doGet() {
  return ContentService.createTextOutput('Planner sync is running');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.token !== TOKEN) throw new Error('Wrong token');
    out = { ok: true, months: sync_(req.months || {}) };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange('A:A').setNumberFormat('@');
    sh.appendRow(['Month', 'Data (JSON)', 'Updated (ms)', 'Updated']);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Last-write-wins per month. Returns every month stored in the sheet.
function sync_(incoming) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const last = sh.getLastRow();
    const rows = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    const rowOf = {};
    const all = {};
    rows.forEach((r, i) => {
      const k = String(r[0]);
      const u = r[2] instanceof Date ? r[2].getTime() : Number(r[2]) || 0;
      rowOf[k] = i + 2;
      all[k] = { d: r[1], u: u }; // d stays a JSON string for now
    });

    Object.keys(incoming).forEach(k => {
      const inc = incoming[k];
      if (!inc || !inc.d) return;
      if (!all[k] || inc.u > all[k].u) {
        const json = typeof inc.d === 'string' ? inc.d : JSON.stringify(inc.d);
        let row = rowOf[k];
        if (!row) {
          row = sh.getLastRow() + 1;
          rowOf[k] = row;
          sh.getRange(row, 1).setNumberFormat('@').setValue(k);
        }
        sh.getRange(row, 2, 1, 3).setValues([[json, inc.u, new Date(inc.u)]]);
        all[k] = { d: json, u: inc.u };
      }
    });

    const result = {};
    Object.keys(all).forEach(k => {
      let d = all[k].d;
      try { d = typeof d === 'string' ? JSON.parse(d) : d; } catch (e) { return; }
      result[k] = { d: d, u: all[k].u };
    });
    return result;
  } finally {
    lock.releaseLock();
  }
}
