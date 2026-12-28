// אחזקה – שרת. הקוד של המנהל לא נשמר כאן ולא בגיליון: נשמרת רק טביעת אצבע שלו (hash).
var SHEET = '1Zt3-a0g2a0X2NA2uy5DUUa4uSyVgmkHykaWU6k_Wli8', BOOK = null;
var TZ = 'Asia/Jerusalem', OUT = 'צריך להיכנס מחדש.';
var CODE = 'קוד מנהל', CODE_CELL = 'B3', STATUS_CELL = 'B4', NAME_CELL = 'B5';
var APP = 'https://givotolamai-bit.github.io/ahzaka/';

function doGet() {
  return HtmlService.createHtmlOutput('<p dir="rtl" style="font:20px sans-serif;text-align:center;margin-top:40px"><a target="_top" href="' + APP + '">לאפליקציית האחזקה · เปิดแอป</a></p>')
    .setTitle('אחזקה').addMetaTag('viewport', 'width=device-width,initial-scale=1');
}
function doPost(e) {
  var out;
  try {
    var r = JSON.parse(e.postData.contents), q = r.q || {};
    var F = {data: apiData, preview: apiPreview, send: apiSend, report: apiReport, cancel: apiCancel, reopen: apiReopen, sub: apiSub, photo: apiPhoto, pics: apiPics};
    if (r.f === 'login') out = {ok: apiLogin(q)};
    else if (F.hasOwnProperty(r.f)) out = {ok: F[r.f](who(r.t), q)};
    else throw new Error('בקשה לא מוכרת.');
  } catch (x) { out = {err: x.message, out: x.message === OUT}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- גיליון
function tab(n) { BOOK = BOOK || SpreadsheetApp.openById(SHEET); return BOOK.getSheetByName(n); }
function rows(n) {
  var v = tab(n).getDataRange().getValues(), h = v.shift();
  return v.map(function (r, i) { var o = {row: i + 2}; h.forEach(function (k, j) { o[k] = r[j]; }); return o; });
}
function str(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v === null || v === undefined ? '' : v); }
function safe(v) { v = str(v); return v ? "'" + v : ''; } // always text: never a formula, a date or a number
function now() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function put(name, rec) { var s = tab(name), h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0]; s.appendRow(h.map(function (k) { return k in rec ? safe(rec[k]) : ''; })); }
function fill(name, row, rec) { var s = tab(name), h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0]; for (var k in rec) s.getRange(row, h.indexOf(k) + 1).setValue(safe(rec[k])); }
function locked(f) { var L = LockService.getScriptLock(); L.waitLock(15000); try { return f(); } finally { SpreadsheetApp.flush(); L.releaseLock(); } }

// ---------- קוד מנהל
function props() { return PropertiesService.getScriptProperties(); }
function secret() {
  var p = props(), s = p.getProperty('secret');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('secret', s); }
  return s;
}
function sign(x) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(x, secret(), Utilities.Charset.UTF_8)).slice(0, 32); }
function setup() { // run once from the editor: approves access and connects the code cell
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'codeTyped') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('codeTyped').forSpreadsheet(SHEET).onEdit().create();
  secret(); absorb(); keys();
  UrlFetchApp.getRequest('https://fcm.googleapis.com/'); // asks for the permission to send notifications
  if (!props().getProperty('code')) tab(CODE).getRange(STATUS_CELL).setValue('מוכן. אפשר לכתוב קוד במשבצת הצהובה');
}
function codeTyped(e) { // runs by itself the moment the code is typed in the sheet
  if (e && e.range && e.range.getSheet().getName() === CODE) locked(absorb);
}
function absorb() { // takes the code out of the sheet and keeps only its fingerprint
  var s = tab(CODE), c = s.getRange(CODE_CELL), k = String(c.getValue()).trim();
  if (!k) return;
  c.setNumberFormat('@').clearContent();
  if (k.length < 4) { s.getRange(STATUS_CELL).setValue('✗ הקוד קצר מדי. צריך לפחות 4 תווים'); }
  else {
    props().setProperty('code', sign('code|' + k)); dropSubs('m'); CacheService.getScriptCache().remove('bad');
    s.getRange(STATUS_CELL).setValue('✓ הקוד נשמר ונמחק מהגיליון, ' + now());
  }
  SpreadsheetApp.flush();
}
function check(code) {
  locked(absorb);
  var c = CacheService.getScriptCache(), n = +c.get('bad') || 0, k = props().getProperty('code');
  if (!k) throw new Error('עוד לא הוגדר קוד מנהל בגיליון.');
  if (n >= 10) throw new Error('יותר מדי ניסיונות. נסו שוב בעוד 10 דקות.');
  if (sign('code|' + String(code).trim()) !== k) { c.put('bad', String(n + 1), 600); throw new Error('הקוד לא נכון.'); }
}

// ---------- כניסה
function token(id) { return id + '.' + sign('t|' + id + (id === 'm' ? '|' + props().getProperty('code') : '')); } // a new code signs the manager out
function people() {
  return rows('עובדים').filter(function (r) { return +r['מספר'] && str(r['פעיל']).trim() !== 'לא'; })
    .map(function (r) { return {n: +r['מספר'], he: str(r['שם']), th: str(r['שם בתאילנדית'])}; });
}
function apiLogin(q) {
  if (q.code !== undefined) { check(q.code); return {t: token('m')}; }
  var p = people().filter(function (x) { return x.n === +q.n; })[0];
  if (!p) throw new Error('המספר לא מוכר.');
  return {t: token(String(p.n))};
}
function who(t) {
  t = String(t || ''); var id = t.split('.')[0];
  if (!id || token(id) !== t) throw new Error(OUT);
  if (id === 'm') return {m: true, n: 0, he: str(tab(CODE).getRange(NAME_CELL).getValue()) || 'מנהל', th: ''};
  var p = people().filter(function (x) { return x.n === +id; })[0];
  if (!p) throw new Error(OUT);
  return p;
}
function need(u, m) { if (!!u.m !== m) throw new Error('אין הרשאה לפעולה הזאת.'); }

// ---------- משימות
function tasks() {
  return rows('משימות').filter(function (r) { return r['מזהה']; }).map(function (r) {
    return {row: r.row, id: str(r['מזהה']), at: str(r['נשלח']), n: +r['עובד'], urgent: r['דחוף'] === 'כן',
      place: str(r['איפה']), fault: str(r['מה התקלה']), todo: str(r['מה לעשות']),
      placeTh: str(r['איפה (ไทย)']), faultTh: str(r['מה התקלה (ไทย)']), todoTh: str(r['מה לעשות (ไทย)']),
      state: str(r['מצב']), upd: str(r['עודכן']), note: str(r['הערת העובד']), noteHe: str(r['הערת העובד בעברית']), pm: ids(r['תמונות מנהל']), pw: ids(r['תמונות עובד']), rep: str(r['מי דיווח']), repTh: str(r['מי דיווח (ไทย)'])};
  });
}
function reporters() { // who told the manager about the fault, and where each one works
  return rows('מדווחים').filter(function (r) { return str(r['שם']).trim() && str(r['פעיל']).trim() !== 'לא'; })
    .map(function (r) { return {he: str(r['שם']).trim(), th: str(r['שם בתאילנדית']).trim(), at: str(r['מקום']).split(',').map(norm).filter(String)}; });
}
function dict() {
  return rows('מילון').filter(function (r) { return r['עברית'] && r['תאילנדית']; })
    .map(function (r) { return {kind: str(r['סוג']).trim(), he: norm(r['עברית']), th: str(r['תאילנדית']).trim()}; });
}
function apiData(u) {
  var T = tasks(), o = {m: !!u.m, n: u.n, he: u.he, th: u.th, now: now()};
  if (!u.m) T = T.filter(function (t) { return t.n === u.n && t.state !== 'בוטל'; });
  var open = T.filter(function (t) { return t.state === 'פתוח' || t.state === 'תקוע'; }), rest = T.filter(function (t) { return open.indexOf(t) < 0; });
  o.open = open; o.done = rest.sort(function (a, b) { return a.upd < b.upd ? 1 : -1; }).slice(0, u.m ? 100 : 15);
  o.open.concat(o.done).forEach(function (t) { delete t.row; });
  o.key = keys().pub;
  if (u.m) { o.people = people(); o.reps = reporters(); o.words = dict().map(function (d) { return [d.kind, d.he]; }); }
  return o;
}
function clean(q) {
  var o = {}; ['place', 'fault', 'todo'].forEach(function (k) { o[k] = String(q[k] || '').trim().slice(0, 800); });
  if (!o.place) throw new Error('חסר איפה התקלה.');
  if (!o.fault && !o.todo) throw new Error('צריך לכתוב מה התקלה או מה לעשות.');
  return o;
}
function apiPreview(u, q) { // the Thai, and the Thai turned back into Hebrew so that the manager can see what the worker will understand
  need(u, true); var o = clean(q), D = dict(), r = {};
  ['place', 'fault', 'todo'].forEach(function (k) { var t = toThai(o[k], D); r[k] = {he: o[k], th: t, back: t ? tr(t, 'th', 'iw') : ''}; });
  return r;
}
function apiSend(u, q) {
  need(u, true); var o = clean(q), id = String(q.id || ''), D = dict();
  if (!/^a[a-z0-9]{6,20}$/.test(id)) throw new Error('בקשה לא תקינה.');
  if (!people().some(function (p) { return p.n === +q.n; })) throw new Error('צריך לבחור עובד.');
  var rep = reporters().filter(function (x) { return x.he === String(q.rep || ''); })[0] || {he: '', th: ''};
  var th = {}; ['place', 'fault', 'todo'].forEach(function (k) { th[k] = toThai(o[k], D); });
  locked(function () {
    if (tasks().some(function (t) { return t.id === id; })) return; // sent twice
    put('משימות', {'מזהה': id, 'נשלח': now(), 'עובד': +q.n, 'דחוף': q.urgent ? 'כן' : '', 'איפה': o.place, 'מה התקלה': o.fault, 'מה לעשות': o.todo,
      'איפה (ไทย)': th.place, 'מה התקלה (ไทย)': th.fault, 'מה לעשות (ไทย)': th.todo, 'מצב': 'פתוח', 'עודכן': now(), 'מי דיווח': rep.he, 'מי דיווח (ไทย)': rep.th, 'תמונות מנהל': kept(q.photos, u).join(',')});
  });
  notify(String(+q.n));
  return apiData(u);
}
function change(id, from, rec, n, pics) {
  locked(function () {
    var t = tasks().filter(function (x) { return x.id === String(id) && (!n || x.n === n); })[0];
    if (!t) throw new Error('המשימה לא נמצאה.');
    if (from.indexOf(t.state) < 0) return; // already changed
    if (pics && pics.length) rec['תמונות עובד'] = t.pw.concat(pics).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(',');
    rec['עודכן'] = now(); fill('משימות', t.row, rec);
  });
}
function apiReport(u, q) { // the worker: done, or stuck
  need(u, false); var note = String(q.note || '').trim().slice(0, 800);
  if (!q.done && !note && !(q.photos || []).length) throw new Error('צריך לכתוב מה הבעיה.');
  change(q.id, ['פתוח', 'תקוע'], {'מצב': q.done ? 'בוצע' : 'תקוע', 'הערת העובד': note, 'הערת העובד בעברית': note ? toHebrew(note) : ''}, u.n, kept(q.photos, u));
  notify('m');
  return apiData(u);
}
function apiCancel(u, q) { need(u, true); change(q.id, ['פתוח', 'תקוע'], {'מצב': 'בוטל'}); return apiData(u); }
function apiReopen(u, q) { need(u, true); change(q.id, ['בוצע', 'תקוע', 'בוטל'], {'מצב': 'פתוח'}); return apiData(u); }

// ---------- תמונות (בקובץ נפרד, שורה לכל תמונה, חתוכה לתאים שמתחילים ב-"x:")
var PICS = '1-kMtvIuRH2oEJk-OGWM5aGXmw6CbY2nKBjOSHnba_uE', PIC_ID = /^p[a-z0-9]{8,24}$/;
function ids(v) { return str(v).split(',').filter(function (x) { return PIC_ID.test(x); }); }
function picTab() { return SpreadsheetApp.openById(PICS).getSheetByName('תמונות'); }
function picIndex(s) { var n = s.getLastRow() - 1, o = {}; if (n > 0) s.getRange(2, 1, n, 2).getValues().forEach(function (r, i) { o[r[0]] = {row: i + 2, by: str(r[1])}; }); return o; }
function apiPhoto(u, q) {
  var id = String(q.id || ''), b = q.b, by = u.m ? 'מנהל' : String(u.n);
  if (!PIC_ID.test(id) || typeof b !== 'string' || b.length < 200 || b.length > 445000 || b.slice(0, 4) !== '/9j/' || !/^[A-Za-z0-9+\/=]+$/.test(b)) throw new Error('התמונה לא תקינה.');
  locked(function () {
    var s = picTab(); if (picIndex(s)[id]) return; // sent twice
    s.appendRow([id, "'" + by, "'" + now()].concat(b.match(/.{1,45000}/g).map(function (x) { return 'x:' + x; })));
  });
  return {id: id};
}
function kept(a, u) { // only photos that this person really uploaded
  a = (Array.isArray(a) ? a : []).map(String).slice(0, 6); if (!a.length) return [];
  var o = picIndex(picTab()), by = u.m ? 'מנהל' : String(u.n);
  return a.filter(function (x) { return o[x] && o[x].by === by; });
}
function apiPics(u, q) { // the worker gets only photos of his own tasks
  var want = (Array.isArray(q.ids) ? q.ids : []).map(String).slice(0, 6), ok = {}, out = {};
  tasks().forEach(function (t) { if (u.m || t.n === u.n && t.state !== 'בוטל') t.pm.concat(t.pw).forEach(function (x) { ok[x] = 1; }); });
  want = want.filter(function (x) { return ok[x]; }); if (!want.length) return out;
  var s = picTab(), o = picIndex(s);
  want.forEach(function (x) { if (o[x]) out[x] = s.getRange(o[x].row, 4, 1, 10).getValues()[0].filter(String).map(function (c) { return String(c).slice(2); }).join(''); });
  return out;
}

// ---------- תרגום
function tr(x, a, b) { try { return LanguageApp.translate(x, a, b); } catch (e) { return ''; } }
function norm(s) { return str(s).replace(/[\u0591-\u05C7]/g, '').replace(/[״“”]/g, '"').replace(/[׳’`]/g, "'").replace(/\s+/g, ' ').trim(); }
function toHebrew(x) { return /[\u0E00-\u0E7F]/.test(x) ? tr(x, 'th', 'iw') : x; }
// Each piece between commas, full stops and new lines: a phrase that is in the dictionary is taken from it as it is. The rest goes to Google,
// with the farm's own place names already in Thai, and then the formal words are swapped for spoken ones.
function toThai(x, D) {
  if (!x) return '';
  var failed = false;
  var lines = String(x).split('\n').map(function (line) {
    return line.split(/\s*[,;]\s*|\.\s+|\.$/).map(norm).filter(String).map(function (p) {
      var hit = D.filter(function (d) { return d.he === p || bare(d.he) === p; })[0];
      if (hit) return hit.th;
      if (!/[\u0590-\u05FF]/.test(p)) return p;
      var t = tr(names(p, D), 'iw', 'th'); if (!t) failed = true;
      return spoken(t);
    }).join(' ');
  }).filter(String);
  return failed ? '' : lines.join('\n');
}
function bare(x) { return x.replace(/ \d{4}$/, ''); } // the place without the house number
function names(p, D) {
  var at = {'': '', 'ב': 'ที่', 'ל': 'ไปที่', 'מ': 'จาก', 'ה': '', 'ו': 'และ'};
  D.filter(function (d) { return d.kind === 'מקום' || d.kind === 'מילה'; }).sort(function (a, b) { return b.he.length - a.he.length; }).forEach(function (d) {
    var re = new RegExp('(^|[^\\u0590-\\u05FF])([בלמהו]?)' + bare(d.he).replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + (/ \d{4}$/.test(d.he) ? '(?: ?' + d.he.slice(-4) + ')?' : '') + '(?![\\u0590-\\u05FF])', 'g');
    p = p.replace(re, function (m, a, b) { return a + ' ' + at[b] + d.th + ' '; });
  });
  return p.replace(/\s+/g, ' ').trim();
}
function spoken(t) {
  [[/ไม่สามารถ(\S{1,25}?)ได้/g, '$1ไม่ได้'], [/(โปรด|กรุณา)(ช่วย)?/g, 'ช่วย'], [/ทำการ(?=[\u0E00-\u0E7F])/g, ''], [/ดำเนินการ/g, 'ทำ'], [/ตรวจสอบ/g, 'เช็ค'], [/ซ่อมแซม/g, 'ซ่อม'],
    [/ชำรุด(เสียหาย)?/g, 'เสีย'], [/รั่วไหล/g, 'รั่ว'], [/เนื่องจาก/g, 'เพราะ'], [/จำเป็นต้อง/g, 'ต้อง'], [/ขณะนี้/g, 'ตอนนี้'], [/ทันที/g, 'เลย'], [/อย่างไรก็ตาม/g, 'แต่'],
    [/ดังกล่าว/g, 'นั้น'], [/บริเวณ/g, 'แถว'], [/ท่าน/g, 'คุณ'], [/หากว่า|หาก/g, 'ถ้า'], [/และ\/หรือ/g, 'หรือ'], [/อย่างไร/g, 'ยังไง']].forEach(function (r) { t = t.replace(r[0], r[1]); });
  return t.replace(/\s+/g, ' ').trim();
}

// ---------- התראות (Web Push, בלי תוכן: הטלפון רק מציג שיש חדש)
var HOSTS = /^https:\/\/(fcm\.googleapis\.com|updates\.push\.services\.mozilla\.com|[a-z0-9.-]+\.push\.apple\.com|[a-z0-9.-]+\.notify\.windows\.com)\//;
function apiSub(u, q) {
  var e = String(q.endpoint || ''), id = u.m ? 'm' : String(u.n);
  if (!HOSTS.test(e) || e.length > 2000) throw new Error('הטלפון הזה לא תומך בהתראות.');
  locked(function () {
    var h = sign(e).slice(0, 16), P = props(), all = P.getProperties();
    Object.keys(all).forEach(function (k) { if (k.indexOf('sub|') === 0 && k.split('|')[2] === h) P.deleteProperty(k); }); // one phone, one person
    if (q.off) return;
    var mine = Object.keys(all).filter(function (k) { return k.indexOf('sub|' + id + '|') === 0; });
    if (mine.length >= 6) P.deleteProperty(mine[0]);
    P.setProperty('sub|' + id + '|' + h, e);
  });
  return {on: !q.off};
}
function dropSubs(id) { var P = props(); Object.keys(P.getProperties()).forEach(function (k) { if (k.indexOf('sub|' + id + '|') === 0) P.deleteProperty(k); }); }
function notify(id) { // a notification that fails never stops the task itself
  try {
    var P = props(), all = P.getProperties();
    Object.keys(all).filter(function (k) { return k.indexOf('sub|' + id + '|') === 0; }).forEach(function (k) {
      try {
        var c = UrlFetchApp.fetch(all[k], {method: 'post', payload: '', headers: {TTL: '86400', Urgency: 'high', Authorization: vapid(all[k].split('/').slice(0, 3).join('/'))}, muteHttpExceptions: true}).getResponseCode();
        if (c === 404 || c === 410) P.deleteProperty(k); else if (c >= 300) console.warn('push ' + c);
      } catch (e) { console.warn('push ' + e.message); }
    });
  } catch (e) { console.warn('push ' + e.message); }
}
// P-256, for signing the notifications
var EP = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'), EN = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
var EG = [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')];
function mod(a, m) { a %= m; return a < 0 ? a + m : a; }
function inv(a, m) { var r = m, n = mod(a, m), t = BigInt(0), u = BigInt(1); while (n) { var q = r / n, x = r - q * n, y = t - q * u; r = n; n = x; t = u; u = y; } return mod(t, m); }
function add(a, b) {
  if (!a) return b; if (!b) return a;
  if (a[0] === b[0] && a[1] !== b[1]) return null;
  var l = a[0] === b[0] ? (BigInt(3) * a[0] * a[0] - BigInt(3)) * inv(BigInt(2) * a[1], EP) : (b[1] - a[1]) * inv(b[0] - a[0], EP);
  l = mod(l, EP); var x = mod(l * l - a[0] - b[0], EP); return [x, mod(l * (a[0] - x) - a[1], EP)];
}
function mul(k) { var r = null, g = EG; while (k) { if (k & BigInt(1)) r = add(r, g); g = add(g, g); k >>= BigInt(1); } return r; }
function hex(n) { return n.toString(16).padStart(64, '0'); }
function bytesHex(b) { return b.map(function (x) { return ((x + 256) % 256).toString(16).padStart(2, '0'); }).join(''); }
function b64hex(h) { return Utilities.base64EncodeWebSafe(h.match(/../g).map(function (x) { var n = parseInt(x, 16); return n > 127 ? n - 256 : n; })).replace(/=+$/, ''); }
function b64str(s) { return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function sha(s) { return bytesHex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function keys() {
  var P = props(), d = P.getProperty('vapid'), pub = P.getProperty('vapidPub');
  if (!d || !pub) {
    d = hex(mod(BigInt('0x' + sha(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid())), EN - BigInt(1)) + BigInt(1));
    var q = mul(BigInt('0x' + d)); pub = b64hex('04' + hex(q[0]) + hex(q[1]));
    P.setProperties({vapid: d, vapidPub: pub});
  }
  return {d: d, pub: pub};
}
function vapid(aud) {
  var c = CacheService.getScriptCache(), hit = c.get('jwt|' + aud); if (hit) return hit;
  var K = keys(), d = BigInt('0x' + K.d), m = b64str('{"typ":"JWT","alg":"ES256"}') + '.' + b64str(JSON.stringify({aud: aud, exp: Math.floor(Date.now() / 1000) + 43200, sub: APP}));
  var z = BigInt('0x' + sha(m)), k = mod(BigInt('0x' + bytesHex(Utilities.computeHmacSha256Signature(m, K.d, Utilities.Charset.UTF_8))), EN - BigInt(1)) + BigInt(1);
  var r = mod(mul(k)[0], EN), s = mod(inv(k, EN) * (z + r * d), EN);
  var out = 'vapid t=' + m + '.' + b64hex(hex(r) + hex(s)) + ', k=' + K.pub; c.put('jwt|' + aud, out, 21600); return out;
}
