// طلبات البيت - Google Apps Script backend (v17)
// الكود ده بيتحط في Google Sheet (Extensions > Apps Script) وبيتنشر Web app
const SHEET = 'Items';
const COLS = ['id','name','qty','place','note','urgent','done','addedBy','addedAt','doneBy','doneAt','shop','photo','kind'];
const SHOPS = 'Shops';
const SCOLS = ['name','place','usedAt','lat','lng'];
const NOTES = 'Notes';
const NCOLS = ['id','item','brand','verdict','text','by','at'];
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
    if (op.action === 'resolve') return out_({ ok: true, url: resolveLink_(op.url) });
    if (op.action === 'upload') {
      const bytes = Utilities.base64Decode(String(op.data).split(',').pop());
      const file = folder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', 'img_' + Date.now() + '.jpg'));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return out_({ ok: true, id: file.getId() });
    }
    const s = getSheet_(SHEET, COLS), sh = getSheet_(SHOPS, SCOLS), ns = getSheet_(NOTES, NCOLS);
    let rows = rows_(s, COLS.length);
    let shops = rows_(sh, SCOLS.length);
    let notes = rows_(ns, NCOLS.length);
    let notesChanged = false;
    const props = PropertiesService.getScriptProperties();
    let ev = {}; try { ev = JSON.parse(props.getProperty('ev') || '{}'); } catch (x) {}
    const res_ = extra => Object.assign({ ok: true, items: toObjs_(rows, COLS), shops: toObjs_(shops, SCOLS), notes: toObjs_(notes, NCOLS), ev: ev }, extra || {});
    const idx = id => rows.findIndex(r => String(r[0]) === String(id));
    let changed = true, shopsChanged = false;

    const touchShop = (name, place) => {
      name = String(name || '').trim();
      if (!name) return;
      const old = shops.find(r => key_(r[0]) === key_(name));
      shops = shops.filter(r => key_(r[0]) !== key_(name));
      shops.push([name, String(place || (old ? old[1] : '')), String(Date.now()), old ? String(old[3]) : '', old ? String(old[4]) : '']);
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
      return out_(res_({ history: toObjs_(h, HCOLS) }));
    } else if (op.action === 'shopLoc') {
      changed = false;
      const name = String(op.name || '').trim();
      if (name) {
        const old = shops.find(r => key_(r[0]) === key_(name));
        shops = shops.filter(r => key_(r[0]) !== key_(name));
        shops.push([name, old ? String(old[1]) : String(op.place || ''), old ? String(old[2]) : String(Date.now()), String(op.lat || ''), String(op.lng || '')]);
        shopsChanged = true;
      }
    } else if (op.action === 'noteAdd') {
      changed = false;
      const n = op.note || {};
      if (!notes.some(r => String(r[0]) === String(n.id))) { notes.push(NCOLS.map(c => n[c] === undefined ? '' : String(n[c]))); notesChanged = true; }
    } else if (op.action === 'noteRemove') {
      changed = false;
      notes = notes.filter(r => String(r[0]) !== String(op.id));
      notesChanged = true;
    } else if (op.action === 'event') {
      changed = false;
      const t = String(op.type || '');
      if (['allDone', 'thanks'].indexOf(t) >= 0) { ev[t] = { by: String(op.by || ''), at: Date.now() }; props.setProperty('ev', JSON.stringify(ev)); }
    } else if (op.action === 'removeShop') {
      changed = false;
      shops = shops.filter(r => key_(r[0]) !== key_(op.name));
      shopsChanged = true;
    } else {
      changed = false; // list
    }

    if (changed) writeAll_(s, rows, COLS.length);
    if (shopsChanged) writeAll_(sh, shops, SCOLS.length);
    if (notesChanged) writeAll_(ns, notes, NCOLS.length);
    return out_(res_());
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// يفك لينك خرايط جوجل المختصر (maps.app.goo.gl) لحد ما يوصل للينك فيه الإحداثيات
function resolveLink_(url) {
  let u = String(url || '').trim();
  const ok = x => /^https?:\/\/([a-z0-9-]+\.)*(goo\.gl|google\.[a-z.]+|g\.co)(\/|$)/i.test(x);
  const hasCoords = x => /@-?\d+\.\d+,-?\d+\.\d+|!3d-?\d+\.\d+!4d|[?&](q|query|ll|destination)=-?\d+\.\d+,|\/(search|place|dir)\/-?\d+\.\d+,/.test(decodeURIComponent(x));
  if (!ok(u)) return u;
  for (let i = 0; i < 6 && !hasCoords(u); i++) {
    const r = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true });
    const h = r.getHeaders(); const loc = h['Location'] || h['location'];
    if (loc) { u = /^https?:/.test(loc) ? loc : u.replace(/^(https?:\/\/[^\/]+).*/, '$1') + loc; if (!ok(u)) break; continue; }
    // last resort: a maps link written inside the page (never the default map centre)
    const body = r.getContentText().slice(0, 300000);
    const m = body.match(/google\.[a-z.]+\/maps\/[^"'\s]*?!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)/) || body.match(/google\.[a-z.]+\/maps\/[^"'\s]*?@(-?\d+\.\d+),(-?\d+\.\d+)/);
    if (m && !(Math.abs(+m[1] - 37.0625) < 0.01 && Math.abs(+m[2] + 95.677) < 0.01)) u += ' @' + m[1] + ',' + m[2];
    break;
  }
  return u;
}

// شغّل الدالة دي مرة واحدة من المحرر عشان توافق على صلاحية فتح اللينكات
function setupLinks() {
  Logger.log(resolveLink_('https://maps.app.goo.gl/'));
}

// شغّل الدالة دي مرة واحدة من المحرر عشان توافق على صلاحية Drive للصور
function setupPhotos() {
  Logger.log(folder_().getUrl());
}
