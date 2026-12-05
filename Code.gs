// طلبات البيت - Google Apps Script backend (v5)
// الكود ده بيتحط في Google Sheet (Extensions > Apps Script) وبيتنشر Web app
const SHEET = 'Items';
const COLS = ['id','name','qty','place','note','urgent','done','addedBy','addedAt','doneBy','doneAt','shop','photo','kind'];
const SHOPS = 'Shops';
const SCOLS = ['name','place','usedAt'];
const HIST = 'History';
const HCOLS = ['id','name','qty','place','shop','note','addedBy','addedAt','doneBy','doneAt','photo'];
const HIST_MAX = 1500;

function getSheet_(name, cols) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1000, cols.length).setNumberFormat('@');
    s.setFrozenRows(1);
  }
  const head = s.getRange(1, 1, 1, cols.length);
  if (head.getValues()[0].join() !== cols.join()) head.setValues([cols]).setFontWeight('bold');
  return s;
}

function rows_(s, n) {
  const last = s.getLastRow();
  if (last < 2) return [];
  return s.getRange(2, 1, last - 1, n).getValues().filter(r => r[0] !== '');
}

function toObjs_(rows, cols) {
  return rows.map(r => {
    const o = {};
    cols.forEach((c, i) => o[c] = String(r[i]));
    return o;
  });
}

function writeAll_(s, rows, n) {
  const last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, n).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, n).setNumberFormat('@').setValues(rows);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('photoFolder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('طلبات البيت - صور');
  props.setProperty('photoFolder', f.getId());
  return f;
}

const key_ = s => String(s || '').trim().toLowerCase();

function doGet() {
  const s = getSheet_(SHEET, COLS), sh = getSheet_(SHOPS, SCOLS);
  return out_({ ok: true, items: toObjs_(rows_(s, COLS.length), COLS), shops: toObjs_(rows_(sh, SCOLS.length), SCOLS) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const op = JSON.parse(e.postData.contents);
    if (op.action === 'upload') {
      const bytes = Utilities.base64Decode(String(op.data).split(',').pop());
      const file = folder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', 'img_' + Date.now() + '.jpg'));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return out_({ ok: true, id: file.getId() });
    }
    const s = getSheet_(SHEET, COLS), sh = getSheet_(SHOPS, SCOLS);
    let rows = rows_(s, COLS.length);
    let shops = rows_(sh, SCOLS.length);
    const idx = id => rows.findIndex(r => String(r[0]) === String(id));
    let changed = true, shopsChanged = false;

    const touchShop = (name, place) => {
      name = String(name || '').trim();
      if (!name) return;
      shops = shops.filter(r => key_(r[0]) !== key_(name));
      shops.push([name, String(place || ''), String(Date.now())]);
      shopsChanged = true;
    };

    if (op.action === 'add') {
      if (idx(op.item.id) < 0) rows.push(COLS.map(c => op.item[c] === undefined ? '' : String(op.item[c])));
      touchShop(op.item.shop, op.item.place);
    } else if (op.action === 'update') {
      const i = idx(op.id);
      if (i >= 0) Object.keys(op.fields).forEach(k => {
        const c = COLS.indexOf(k);
        if (c > 0) rows[i][c] = String(op.fields[k]);
      });
      if (op.fields.shop) touchShop(op.fields.shop, op.fields.place);
    } else if (op.action === 'remove') {
      rows = rows.filter(r => String(r[0]) !== String(op.id));
    } else if (op.action === 'clearDone') {
      const done = rows.filter(r => String(r[6]) === 'true');
      if (done.length) {
        const hs = getSheet_(HIST, HCOLS);
        const h = done.map(r => HCOLS.map(c => String(r[COLS.indexOf(c)])));
        hs.getRange(hs.getLastRow() + 1, 1, h.length, HCOLS.length).setNumberFormat('@').setValues(h);
      }
      rows = rows.filter(r => String(r[6]) !== 'true');
    } else if (op.action === 'history') {
      const hs = getSheet_(HIST, HCOLS);
      let h = rows_(hs, HCOLS.length);
      if (h.length > HIST_MAX) h = h.slice(-HIST_MAX);
      return out_({ ok: true, items: toObjs_(rows, COLS), shops: toObjs_(shops, SCOLS), history: toObjs_(h, HCOLS) });
    } else if (op.action === 'removeShop') {
      changed = false;
      shops = shops.filter(r => key_(r[0]) !== key_(op.name));
      shopsChanged = true;
    } else {
      changed = false; // list
    }

    if (changed) writeAll_(s, rows, COLS.length);
    if (shopsChanged) writeAll_(sh, shops, SCOLS.length);
    return out_({ ok: true, items: toObjs_(rows, COLS), shops: toObjs_(shops, SCOLS) });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// شغّل الدالة دي مرة واحدة من المحرر عشان توافق على صلاحية Drive للصور
function setupPhotos() {
  Logger.log(folder_().getUrl());
}
