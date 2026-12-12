// தாஸ் ஆப் டாஷ்போர்டு - Google Sheet ஒத்திசைவு
// Google Sheet-ல்: Extensions > Apps Script > இந்த கோடை ஒட்டவும் > Deploy > Web app
// (Execute as: Me, Who has access: Anyone)

const KEY = '';            // விருப்பம்: ஒரு ரகசிய கீ கொடுங்கள் (டாஷ்போர்டிலும் இதே கீ போடவும்)
const SHEET = 'Apps';
const COLS = ['id', 'name', 'url', 'cat', 'icon', 'desc', 'pin', 'del', 'u', 'img'];

function sh_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(COLS);
    s.setFrozenRows(1);
  }
  s.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  return s;
}

function bool_(v) { return v === true || v === 'TRUE' || v === 'true' || v === 1; }

function read_() {
  const v = sh_().getDataRange().getValues();
  v.shift();
  return v.filter(r => r[0]).map(r => {
    const o = {};
    COLS.forEach((c, i) => o[c] = r[i]);
    o.pin = bool_(o.pin);
    o.del = bool_(o.del);
    o.u = Number(o.u) || 0;
    o.img = o.img || '';
    return o;
  });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (KEY && (e.parameter.key || '') !== KEY) return out_({ ok: false, error: 'கீ தவறு' });
  return out_({ ok: true, apps: read_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (KEY && (b.key || '') !== KEY) return out_({ ok: false, error: 'கீ தவறு' });

    const s = sh_();
    const data = s.getDataRange().getValues();
    const idx = {};
    for (let i = 1; i < data.length; i++) idx[data[i][0]] = i + 1;

    const adds = [];
    (b.apps || []).forEach(a => {
      if (!a || !a.id) return;
      const row = COLS.map(c => (c === 'pin' || c === 'del') ? !!a[c] : (a[c] === undefined || a[c] === null ? '' : a[c]));
      const r = idx[a.id];
      if (r) {
        const stored = Number(data[r - 1][8]) || 0;
        if ((Number(a.u) || 0) > stored) s.getRange(r, 1, 1, COLS.length).setValues([row]);
      } else {
        adds.push(row);
      }
    });
    if (adds.length) s.getRange(s.getLastRow() + 1, 1, adds.length, COLS.length).setValues(adds);

    return out_({ ok: true, apps: read_() });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
