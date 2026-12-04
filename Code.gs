// طلبات البيت - Google Apps Script backend
// الكود ده بيتحط في Google Sheet (Extensions > Apps Script) وبيتنشر Web app
const SHEET = 'Items';
const COLS = ['id','name','qty','place','note','urgent','done','addedBy','addedAt','doneBy','doneAt'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.getRange(1, 1, 1000, COLS.length).setNumberFormat('@');
    s.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

function rows_(s) {
  const last = s.getLastRow();
  if (last < 2) return [];
  return s.getRange(2, 1, last - 1, COLS.length).getValues().filter(r => r[0] !== '');
}

function toItems_(rows) {
  return rows.map(r => {
    const o = {};
    COLS.forEach((c, i) => o[c] = String(r[i]));
    return o;
  });
}

function writeAll_(s, rows) {
  const last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, COLS.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, COLS.length).setNumberFormat('@').setValues(rows);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, items: toItems_(rows_(sheet_())) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const op = JSON.parse(e.postData.contents);
    const s = sheet_();
    let rows = rows_(s);
    const idx = id => rows.findIndex(r => String(r[0]) === String(id));
    let changed = true;

    if (op.action === 'add') {
      if (idx(op.item.id) < 0) rows.push(COLS.map(c => op.item[c] === undefined ? '' : String(op.item[c])));
    } else if (op.action === 'update') {
      const i = idx(op.id);
      if (i >= 0) Object.keys(op.fields).forEach(k => {
        const c = COLS.indexOf(k);
        if (c > 0) rows[i][c] = String(op.fields[k]);
      });
    } else if (op.action === 'remove') {
      rows = rows.filter(r => String(r[0]) !== String(op.id));
    } else if (op.action === 'clearDone') {
      rows = rows.filter(r => String(r[6]) !== 'true');
    } else {
      changed = false; // list
    }

    if (changed) writeAll_(s, rows);
    return out_({ ok: true, items: toItems_(rows) });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
