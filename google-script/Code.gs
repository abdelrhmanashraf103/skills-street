/** @OnlyCurrentDoc */
// شارع المهارات: السكريبت ده بيحفظ المحلات في الشيت وبيبعتها للصفحة.
// لإخفاء محل: احذف صفه من شيت "المحلات". لو حد ضاع منه لينكه الخاص، ابعتهوله من عمود "لينك التعديل الخاص".
const SHEET = 'المحلات';
const HEAD = ['id', 'التاريخ', 'كود التعديل', 'الاسم', 'الشغلانة', 'المجالات والمهارات', 'البيانات', 'رقم المحاولة', 'لينك التعديل الخاص', 'حساب جوجل'];
// رقم تطبيق الدخول بجوجل. مش سر، وهو نفسه الموجود في config.js
const GOOGLE_ID = '352174919714-tob467j9i73qavsrfu528l3eqv0pji0b.apps.googleusercontent.com';
const SITE = 'https://skills-street-beta.vercel.app/';
// كود الجروب في شيت "الإعدادات" خانة B1. غيّره من هناك في أي وقت. لو الخانة فاضية، أي حد يقدر يضيف محل.
const SETTINGS = 'الإعدادات';

function doGet() {
  return reply_(function () { return { shops: JSON.parse(listShops()) }; });
}

function doPost(e) {
  return reply_(function () {
    const d = JSON.parse(e.postData.contents);
    limit_('dev:' + String(d.dev || 'none').slice(0, 40), 15, 60); // لكل جهاز: 15 طلب في الدقيقة
    if (d.op === 'login') return login_(d.cred);
    if (d.op === 'link') return linkGoogle_(d.id, d.key, d.cred);
    if (d.op) return own_(d.op, d.id, d.key);
    return JSON.parse(saveShop(JSON.stringify(d.shop), d.id || '', d.key || '', String(d.req || ''), d.code));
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
    if (FIRST) add_(sh, clean_(FIRST), ''); // أول محل في الشارع
  } else if (!sh.getRange(1, 10).getValue()) {
    // شيت قديم: كمّل العناوين ولينكات المحلات الموجودة
    sh.getRange(1, 8, 1, 3).setValues([[HEAD[7], HEAD[8], HEAD[9]]]);
    sh.getDataRange().getValues().forEach(function (r, n) { if (n > 0 && r[0]) sh.getRange(n + 1, 9).setValue(link_(r[0], r[2])); });
  }
  return sh;
}

function link_(id, key) {
  return SITE + '#me-' + id + '-' + key;
}

function group_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sh = book.getSheetByName(SETTINGS);
  if (!sh) {
    sh = book.insertSheet(SETTINGS);
    sh.setRightToLeft(true);
    sh.getRange(1, 2).setNumberFormat('@');
    sh.getRange(1, 1, 1, 3).setValues([['كود الجروب', 'street-' + Utilities.getUuid().replace(/-/g, '').slice(0, 6), 'غيّره من هنا. لو سبته فاضي، أي حد يقدر يضيف محل.']]);
  }
  return plain_(sh.getRange(1, 2).getValue());
}

function plain_(v) {
  return String(v == null ? '' : v).replace(/[٠-٩]/g, function (c) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(c); }).replace(/\s+/g, '').toLowerCase();
}

// Google مابيدّيش السكريبت عنوان IP، فالحد بالجهاز وبالعدد الكلي
function limit_(name, max, seconds) {
  const c = CacheService.getScriptCache(), k = name + ':' + Math.floor(Date.now() / 1000 / seconds);
  const n = Number(c.get(k) || 0) + 1;
  c.put(k, String(n), seconds + 5);
  if (n > max) throw new Error('SLOW');
}

function checkGroup_(code) {
  const want = group_();
  if (!want) return;
  const c = CacheService.getScriptCache();
  if (Number(c.get('wrong') || 0) >= 100) throw new Error('SLOW'); // تخمين كتير: الإضافة بتقف 10 دقايق، والتعديل شغال
  if (plain_(code) === want) return;
  c.put('wrong', String(Number(c.get('wrong') || 0) + 1), 600);
  throw new Error('CODE');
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

// شغّلها مرة واحدة من المحرر عشان تدّي السكريبت إذن سؤال جوجل
function allowLogin() {
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=x', { muteHttpExceptions: true });
}

// بيتأكد من جوجل نفسها إن الدخول حقيقي ومعمول للموقع ده
function google_(cred) {
  if (!GOOGLE_ID || !/^[\w-]+\.[\w-]+\.[\w-]+$/.test(String(cred || '')) || cred.length > 4000) throw new Error('GOOGLE');
  const x = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + cred, { muteHttpExceptions: true });
  if (x.getResponseCode() !== 200) throw new Error('GOOGLE');
  const g = JSON.parse(x.getContentText());
  if (g.aud !== GOOGLE_ID || !/^(https:\/\/)?accounts\.google\.com$/.test(g.iss) || Number(g.exp) * 1000 < Date.now() || !g.sub) throw new Error('GOOGLE');
  return { sub: 'g' + g.sub, email: String(g.email_verified) === 'true' ? String(g.email || '').toLowerCase() : '' };
}

// محلات صاحب الحساب. أول مرة: المحل اللي إيميله المكتوب هو نفس إيميل جوجل بيتربط لوحده
function login_(cred) {
  const g = google_(cred);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(), out = [];
    sh.getDataRange().getValues().forEach(function (r, n) {
      if (!n || !r[0]) return;
      let mine = String(r[9] || '') === g.sub;
      if (!mine && !r[9] && g.email) {
        try { mine = String(JSON.parse(r[6]).mail || '').trim().toLowerCase() === g.email; } catch (e) {}
        if (mine) sh.getRange(n + 1, 10).setValue(g.sub);
      }
      if (mine) out.push({ id: String(r[0]), key: String(r[2]) });
    });
    return { mine: out };
  } finally {
    lock.releaseLock();
  }
}

function linkGoogle_(id, key, cred) {
  const g = google_(cred);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(), mine = find_(sh, id, key);
    sh.getRange(mine.line, 10).setValue(g.sub);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function own_(op, id, key) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    // المحل اتمسح قبل كده (الطلب اتكرر)
    if (op === 'delete' && !sh.getDataRange().getValues().some(function (r, n) { return n > 0 && String(r[0]) === String(id); })) return { ok: true };
    const mine = find_(sh, id, key);
    if (op === 'delete') sh.deleteRow(mine.line);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function saveShop(json, id, key, req, code) {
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
    // نفس رقم المحاولة = نفس المحل: بنحدّثه ونرجّع نفس الكود بدل ما نضيف محل تاني
    if (!/^[\w-]{20,60}$/.test(req)) throw new Error('OLD');
    const rows = sh.getDataRange().getValues();
    const i = rows.findIndex(function (r, n) { return n > 0 && String(r[7] || '') === req; });
    if (i > 0) {
      s.at = JSON.parse(rows[i][6]).at;
      sh.getRange(i + 1, 4, 1, 4).setValues([cells_(s)]);
      return JSON.stringify({ id: String(rows[i][0]), key: String(rows[i][2]), at: s.at });
    }
    checkGroup_(code);
    if (rows.length > 500) throw new Error('FULL');
    limit_('new-minute', 20, 60);
    limit_('new-hour', 120, 3600);
    return add_(sh, s, req);
  } finally {
    lock.releaseLock();
  }
}

function add_(sh, s, req) {
  s.at = Date.now();
  const id = 's' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
  // الحرف K في الأول عشان الشيت مايحوّلش الكود لرقم
  const key = 'K' + Utilities.getUuid().replace(/-/g, '').slice(0, 7).toUpperCase();
  sh.appendRow([id, new Date(), key].concat(cells_(s), [req, link_(id, key), '']));
  return JSON.stringify({ id: id, key: key, at: s.at });
}

function cells_(s) {
  // العلامة ' بتمنع الشيت إنه ينفّذ أي نص كمعادلة
  const safe = function (t) { return /^[=+\-@']/.test(t) ? "'" + t : t; };
  const data = JSON.stringify(s);
  if (data.length > 49000) throw new Error('BIG');
  return [safe(s.name), safe(s.title), safe(s.fields.map(function (f) { return f.n + ': ' + f.k.join('، '); }).join('\n')), data];
}

// مصري: 01xxxxxxxxx أو 201xxxxxxxxx. أي دولة تانية: لازم يبدأ بـ + أو 00
function phone_(v) {
  const t = plain_(v).replace(/[()\-.]/g, '');
  return /^(\+?20|0020|0)1[0125]\d{8}$/.test(t) || (/^(\+|00)[1-9]\d{7,14}$/.test(t) && !/^(\+|00)20/.test(t));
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
  if (s.wa && !phone_(s.wa)) throw new Error('WA');
  if (s.mail && !/^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"'.]{2,}$/.test(s.mail)) throw new Error('MAIL');
  if (!s.name || !s.title || !s.fields.length) throw new Error('MISSING');
  return s;
}

// محل يتضاف لوحده أول ما الشيت يتعمل (اختياري)
const FIRST = null;
