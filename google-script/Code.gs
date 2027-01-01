/** @OnlyCurrentDoc */
// شارع المهارات: السكريبت ده بيحفظ المحلات في الشيت وبيبعتها للصفحة.
// لإخفاء محل: احذف صفه من شيت "المحلات". لو حد نسي كود التعديل هتلاقيه في عمود "كود التعديل".
const SHEET = 'المحلات';
const HEAD = ['id', 'التاريخ', 'كود التعديل', 'الاسم', 'الشغلانة', 'المجالات والمهارات', 'البيانات'];

function doGet() {
  return reply_(function () { return { shops: JSON.parse(listShops()) }; });
}

function doPost(e) {
  return reply_(function () {
    const d = JSON.parse(e.postData.contents);
    if (d.op) return own_(d.op, d.id, d.key);
    return JSON.parse(saveShop(JSON.stringify(d.shop), d.id || '', d.key || ''));
  });
}

function reply_(work) {
  let out;
  try { out = work(); } catch (err) { out = { error: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sh = book.getSheetByName(SHEET);
  if (!sh) {
    sh = book.insertSheet(SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    if (FIRST) add_(sh, clean_(FIRST)); // أول محل في الشارع
  }
  return sh;
}

function listShops() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const out = [];
  rows.forEach(function (r) {
    try {
      const s = JSON.parse(r[6]);
      s.id = String(r[0]);
      out.push(s);
    } catch (e) {}
  });
  return JSON.stringify(out);
}

// صاحب المحل بس: لازم كود التعديل يكون مطابق
function find_(sh, id, key) {
  const rows = sh.getDataRange().getValues();
  const i = rows.findIndex(function (r, n) { return n > 0 && String(r[0]) === String(id); });
  if (i < 0 || !key || String(rows[i][2]) !== String(key).trim().toUpperCase()) throw new Error('KEY');
  return { line: i + 1, row: rows[i] };
}

function own_(op, id, key) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(), mine = find_(sh, id, key);
    if (op === 'delete') sh.deleteRow(mine.line);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function saveShop(json, id, key) {
  const s = clean_(JSON.parse(json));
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    if (id) {
      const mine = find_(sh, id, key);
      s.at = JSON.parse(mine.row[6]).at;
      sh.getRange(mine.line, 4, 1, 4).setValues([cells_(s)]);
      return JSON.stringify({ id: String(id), key: String(mine.row[2]), at: s.at });
    }
    if (sh.getLastRow() > 500) throw new Error('FULL');
    return add_(sh, s);
  } finally {
    lock.releaseLock();
  }
}

function add_(sh, s) {
  s.at = Date.now();
  const id = 's' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
  // الحرف K في الأول عشان الشيت مايحوّلش الكود لرقم
  const key = 'K' + Utilities.getUuid().replace(/-/g, '').slice(0, 7).toUpperCase();
  sh.appendRow([id, new Date(), key].concat(cells_(s)));
  return JSON.stringify({ id: id, key: key, at: s.at });
}

function cells_(s) {
  // العلامة ' بتمنع الشيت إنه ينفّذ أي نص كمعادلة
  const safe = function (t) { return /^[=+\-@']/.test(t) ? "'" + t : t; };
  const data = JSON.stringify(s);
  if (data.length > 49000) throw new Error('BIG');
  return [safe(s.name), safe(s.title), safe(s.fields.map(function (f) { return f.n + ': ' + f.k.join('، '); }).join('\n')), data];
}

function clean_(d) {
  const t = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n); };
  const u = function (v) { v = t(v, 300); return /^https:\/\//i.test(v) ? v : ''; };
  const n = function (v, max) { v = Number(v); return v >= 0 && v <= max ? Math.floor(v) : 0; };
  const s = {
    name: t(d.name, 40), title: t(d.title, 60), bio: t(d.bio, 500), exp: t(d.exp, 1500),
    color: n(d.color, 5), open: n(d.open, 2),
    mode: ['both', 'solo', 'team'].indexOf(d.mode) >= 0 ? d.mode : 'both',
    fields: (Array.isArray(d.fields) ? d.fields : []).slice(0, 10).map(function (f) {
      return { n: t(f && f.n, 40), k: (f && Array.isArray(f.k) ? f.k : []).slice(0, 15).map(function (k) { return t(k, 40); }).filter(Boolean) };
    }).filter(function (f) { return f.n; }),
    links: (Array.isArray(d.links) ? d.links : []).slice(0, 8).map(function (l) { return { t: t(l && l.t, 50), u: u(l && l.u) }; }).filter(function (l) { return l.u; }),
    wa: t(d.wa, 20), mail: t(d.mail, 80), li: u(d.li),
    photo: /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(d.photo || '') && d.photo.length < 40000 ? d.photo : ''
  };
  if (d.en && typeof d.en === 'object') {
    const e = { name: t(d.en.name, 40), title: t(d.en.title, 60), bio: t(d.en.bio, 500), exp: t(d.en.exp, 1500) };
    Object.keys(e).forEach(function (k) { if (!e[k]) delete e[k]; });
    if (Object.keys(e).length) s.en = e;
  }
  if (!s.name || !s.title || !s.fields.length) throw new Error('MISSING');
  return s;
}

// محل يتضاف لوحده أول ما الشيت يتعمل (اختياري)
const FIRST = null;
