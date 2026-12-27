/*CORE-OK*/
/**
 * سجلات الأفراد — الخادم (أونلاين)
 * الدخول باسم المستخدم وكلمة السر. الصلاحيات: مدير / معدل / مشاهد. كلمات السر محفوظة مشفرة (hash) في تاب «المستخدمين».
 * كل تعديل يتسجل في تاب «سجل التعديلات».
 */
var API_VER = 1;
var T_MAIN = 'الأفراد', T_PH = 'الصور', T_USR = 'المستخدمين', T_LOG = 'سجل التعديلات';
var SYS = [T_PH, T_USR, T_LOG];
var OLD = ['الإعدادات', 'أكواد مؤقتة', 'سجل الدخول', 'أكواد دائمة', 'تعليمات'];
var RANK = { 'مشاهد': 1, 'معدل': 2, 'مدير': 3 };
var ROLE_EN = { 'مشاهد': 'viewer', 'معدل': 'editor', 'مدير': 'admin' };
var ROLE_AR = { viewer: 'مشاهد', editor: 'معدل', admin: 'مدير' };
var CHUNK = 45000, SESSION_SEC = 21600, MAX_FAIL = 10, BLOCK_SEC = 900;

function route_(b) {
  switch (b.action) {
    case 'status': return { ok: true, api: API_VER, hasUsers: users_().length > 0 };
    case 'setup': return locked_(function () { return setup_(b); });
    case 'login': return login_(b);
    case 'logout': CacheService.getScriptCache().remove('t_' + b.token); return { ok: true };
    case 'ver': return auth_(b, 1, function () { return { ok: true, ver: ver_() }; });
    case 'pull': return auth_(b, 1, function () { return pull_(); });
    case 'photos': return auth_(b, 1, function () { return { ok: true, photos: getPhotos_(b.ids || []) }; });
    case 'apply': return auth_(b, 2, function (u) { return locked_(function () { return apply_(u, b); }); });
    case 'myPass': return auth_(b, 1, function (u) { return locked_(function () { return myPass_(u, b); }); });
    case 'replaceAll': return auth_(b, 3, function (u) { return locked_(function () { return replaceAll_(u, b); }); });
    case 'putPhotos': return auth_(b, 3, function (u) { return locked_(function () { var p = b.photos || {}; Object.keys(p).forEach(function (id) { setPhoto_(id, p[id]); }); bump_(); return { ok: true, ver: ver_(), ph: photoIndex_() }; }); });
    case 'users': return auth_(b, 3, function () { return { ok: true, users: users_().map(function (x) { return { name: x.name, role: ROLE_EN[x.role] || 'viewer', active: x.active, last: x.last }; }) }; });
    case 'userSave': return auth_(b, 3, function (u) { return locked_(function () { return userSave_(u, b); }); });
    case 'userDel': return auth_(b, 3, function (u) { return locked_(function () { return userDel_(u, b); }); });
    case 'log': return auth_(b, 3, function () { return { ok: true, log: log_read_(200) }; });
  }
  return { ok: false, msg: 'طلب غير معروف.' };
}

/* ---------- أدوات ---------- */
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function locked_(fn) { var l = LockService.getScriptLock(); l.waitLock(25000); try { return fn(); } finally { l.releaseLock(); } }
/* رقم الإصدار = عداد التعديلات + عدد سطور سجل التعديلات، فأي تعديل مسجل في السجل (حتى لو مباشرة في الشيت) يوصل للأجهزة */
function ver_() { return String(PropertiesService.getScriptProperties().getProperty('ver') || '0') + '.' + logSheet_().getLastRow(); }
function bump_() { var p = PropertiesService.getScriptProperties(); p.setProperty('ver', String((+p.getProperty('ver') || 0) + 1)); }
function now_() { return Utilities.formatDate(new Date(), 'Africa/Cairo', 'dd/MM/yyyy HH:mm'); }
function rand_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''); }
function hash_(salt, pw) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8)); }
function s_(v) { return v == null ? '' : String(v); }
function ser_(v) { return s_(v).replace(/[٠-٩]/g, function (d) { return String('٠١٢٣٤٥٦٧٨٩'.indexOf(d)); }).replace(/\.0+$/, '').trim(); }
function key_(r, full) { return (r || []).map(function (x, i) { return (!full && (i === 1 || i === 2)) ? '' : s_(x).trim(); }).join('|').replace(/\|+$/, ''); }

/* ---------- المستخدمين ---------- */
function usrSheet_() {
  var sh = ss_().getSheetByName(T_USR);
  if (!sh) { sh = ss_().insertSheet(T_USR); sh.appendRow(['الاسم', 'الصلاحية', 'مفعل', 'آخر دخول', 'salt', 'hash']); sh.setRightToLeft(true); }
  return sh;
}
function users_() {
  var v = usrSheet_().getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) { if (!s_(v[i][0]).trim()) continue;
    out.push({ row: i + 1, name: s_(v[i][0]).trim(), role: s_(v[i][1]).trim(), active: s_(v[i][2]).trim() !== 'لا', last: s_(v[i][3]), salt: s_(v[i][4]), hash: s_(v[i][5]) }); }
  return out;
}
function findByPass_(pw, list) { list = list || users_(); for (var i = 0; i < list.length; i++) if (list[i].hash && hash_(list[i].salt, pw) === list[i].hash) return list[i]; return null; }
function setup_(b) {
  if (users_().length) return { ok: false, msg: 'الخادم مُجهز بالفعل.' };
  var pw = s_(b.password); if (pw.length < 6) return { ok: false, msg: 'كلمة السر 6 حروف أو أرقام على الأقل.' };
  var salt = rand_().slice(0, 16), name = s_(b.name).trim() || 'المدير';
  usrSheet_().appendRow([name, 'مدير', 'نعم', now_(), salt, hash_(salt, pw)]);
  OLD.forEach(function (t) { var sh = ss_().getSheetByName(t); if (sh && ss_().getSheets().length > 1) ss_().deleteSheet(sh); });
  log_(name, 'تجهيز الخادم', '', '', '');
  return startSession_({ name: name, role: 'مدير' });
}
function startSession_(u) {
  var tok = rand_(); CacheService.getScriptCache().put('t_' + tok, JSON.stringify({ name: u.name }), SESSION_SEC);
  return { ok: true, token: tok, name: u.name, role: ROLE_EN[u.role] || 'viewer', ver: ver_() };
}
function login_(b) {
  var c = CacheService.getScriptCache();
  if (c.get('blocked')) return { ok: false, code: 'blocked', msg: 'تم إيقاف الدخول مؤقتًا بسبب محاولات خاطئة كثيرة. حاول بعد 15 دقيقة.' };
  var list = users_(); if (!list.length) return { ok: false, code: 'nosetup', msg: 'لم يتم تجهيز الخادم بعد. يجب أن يفتح المدير البرنامج على جهازه ويختار «تشغيل البرنامج أونلاين».' };
  var nm = s_(b.name).replace(/\s+/g, ' ').trim(), u = null;
  list.forEach(function (x) { if (x.name.replace(/\s+/g, ' ') === nm && x.hash && hash_(x.salt, s_(b.password)) === x.hash) u = x; });
  if (!u || !u.active) {
    var n = (+c.get('fails') || 0) + 1; c.put('fails', String(n), BLOCK_SEC);
    if (n >= MAX_FAIL) { c.put('blocked', '1', BLOCK_SEC); c.remove('fails'); }
    return { ok: false, code: 'bad', msg: 'اسم المستخدم أو كلمة السر غير صحيح.' };
  }
  c.remove('fails'); usrSheet_().getRange(u.row, 4).setValue(now_());
  return startSession_(u);
}
function auth_(b, need, fn) {
  var c = CacheService.getScriptCache(), t = b.token && c.get('t_' + b.token);
  if (!t) return { ok: false, code: 'auth', msg: 'انتهت الجلسة، ادخل بكلمة السر مرة أخرى.' };
  var nm = JSON.parse(t).name, u = null; users_().forEach(function (x) { if (x.name === nm) u = x; });
  if (!u || !u.active) { c.remove('t_' + b.token); return { ok: false, code: 'auth', msg: 'هذا الحساب لم يعد مفعلًا.' }; }
  if ((RANK[u.role] || 1) < need) return { ok: false, code: 'perm', msg: 'ليس لديك صلاحية لهذا الإجراء.' };
  c.put('t_' + b.token, t, SESSION_SEC);
  var out = fn(u); if (out && out.ok) out.role = ROLE_EN[u.role] || 'viewer'; return out;
}
function myPass_(u, b) {
  if (hash_(u.salt, s_(b.old)) !== u.hash) return { ok: false, msg: 'كلمة السر الحالية غير صحيحة.' };
  var pw = s_(b.password); if (pw.length < 6) return { ok: false, msg: 'كلمة السر 6 حروف أو أرقام على الأقل.' };
  var salt = rand_().slice(0, 16); usrSheet_().getRange(u.row, 5, 1, 2).setValues([[salt, hash_(salt, pw)]]);
  log_(u.name, 'تغيير كلمة السر', '', '', ''); return { ok: true };
}
function userSave_(u, b) {
  var list = users_(), name = s_(b.name).trim(), old = s_(b.oldName).trim(), role = ROLE_AR[b.role] || 'مشاهد', pw = s_(b.password);
  if (!name) return { ok: false, msg: 'اكتب اسم المستخدم.' };
  var cur = null; list.forEach(function (x) { if (x.name === (old || name)) cur = x; });
  if (!old && cur) return { ok: false, msg: 'يوجد مستخدم بنفس الاسم.' };
  if (old && name !== old && list.some(function (x) { return x.name === name; })) return { ok: false, msg: 'يوجد مستخدم بنفس الاسم.' };
  if (!cur && pw.length < 6) return { ok: false, msg: 'كلمة السر 6 حروف أو أرقام على الأقل.' };
  if (pw && pw.length < 6) return { ok: false, msg: 'كلمة السر 6 حروف أو أرقام على الأقل.' };
  var active = b.active === false ? 'لا' : 'نعم';
  if (cur && cur.role === 'مدير' && (role !== 'مدير' || active === 'لا') && list.filter(function (x) { return x.role === 'مدير' && x.active; }).length < 2) return { ok: false, msg: 'يجب أن يبقى مدير واحد مفعل على الأقل.' };
  var sh = usrSheet_();
  if (cur) { sh.getRange(cur.row, 1, 1, 3).setValues([[name, role, active]]);
    if (pw) { var salt = rand_().slice(0, 16); sh.getRange(cur.row, 5, 1, 2).setValues([[salt, hash_(salt, pw)]]); } }
  else { var s2 = rand_().slice(0, 16); sh.appendRow([name, role, active, '', s2, hash_(s2, pw)]); }
  log_(u.name, cur ? 'تعديل مستخدم' : 'إضافة مستخدم', '', '', name + ' (' + role + ')' + (pw ? ' — كلمة سر جديدة' : ''));
  return { ok: true };
}
function userDel_(u, b) {
  var list = users_(), cur = null; list.forEach(function (x) { if (x.name === s_(b.name)) cur = x; });
  if (!cur) return { ok: false, msg: 'المستخدم غير موجود.' };
  if (cur.name === u.name) return { ok: false, msg: 'لا يمكنك حذف حسابك أنت.' };
  if (cur.role === 'مدير' && list.filter(function (x) { return x.role === 'مدير'; }).length < 2) return { ok: false, msg: 'يجب أن يبقى مدير واحد على الأقل.' };
  usrSheet_().deleteRow(cur.row); log_(u.name, 'حذف مستخدم', '', '', cur.name); return { ok: true };
}

/* ---------- البيانات ---------- */
function dataSheets_() { return ss_().getSheets().filter(function (sh) { var n = sh.getName(); return SYS.indexOf(n) < 0 && OLD.indexOf(n) < 0; }); }
function readTab_(sh) {
  var lr = sh.getLastRow(), lc = sh.getLastColumn(); if (lr < 1 || lc < 1) return { title: sh.getName(), head: [], rows: [] };
  var v = sh.getRange(1, 1, lr, lc).getDisplayValues(), head = v[0].map(function (x) { return s_(x).trim(); });
  while (head.length && !head[head.length - 1]) head.pop();
  var rows = [];
  for (var i = 1; i < v.length; i++) { var r = v[i].slice(0, head.length).map(s_); while (r.length < head.length) r.push('');
    if (r.some(function (x) { return x.trim(); })) rows.push(r); }
  return { title: sh.getName(), head: head, rows: rows };
}
function pull_() {
  var main = null, sheets = [];
  dataSheets_().forEach(function (sh) { var t = readTab_(sh); if (t.title === T_MAIN) main = t; else if (t.head.length) sheets.push(t); });
  if (!main) main = { title: T_MAIN, head: [], rows: [] };
  return { ok: true, ver: ver_(), main: main, sheets: sheets, ph: photoIndex_(), at: now_() };
}
function sheetFor_(title, head) {
  var sh = ss_().getSheetByName(title);
  if (!sh) { sh = ss_().insertSheet(title); sh.setRightToLeft(true); if (head && head.length) writeRows_(sh, 1, [head]); }
  return sh;
}
function writeRows_(sh, r0, rows) {
  if (!rows.length) return; var w = 0; rows.forEach(function (r) { if (r.length > w) w = r.length; }); if (!w) return;
  var v = rows.map(function (r) { var x = r.map(s_); while (x.length < w) x.push(''); return x; });
  var rg = sh.getRange(r0, 1, v.length, w); rg.setNumberFormat('@'); rg.setValues(v);
}
function writeTab_(t) {
  var sh = sheetFor_(t.title); sh.clear();
  writeRows_(sh, 1, [t.head].concat(t.rows || []));
  try { sh.getRange(1, 1, 1, Math.max(1, t.head.length)).setFontWeight('bold').setBackground('#0A1A52').setFontColor('#FFFFFF'); sh.setFrozenRows(1); } catch (e) {}
}
function findRow_(sh, row, full) {
  var lr = sh.getLastRow(), lc = Math.max(sh.getLastColumn(), row.length); if (lr < 2) return -1;
  var v = sh.getRange(2, 1, lr - 1, lc).getDisplayValues(), k = key_(row, full);
  for (var i = 0; i < v.length; i++) if (key_(v[i], full) === k) return i + 2;
  return -1;
}
function syncNames_(serial, mrow) {
  dataSheets_().forEach(function (sh) {
    if (sh.getName() === T_MAIN || sh.getLastRow() < 2) return;
    var lc = sh.getLastColumn(); if (lc < 3) return;
    var head = sh.getRange(1, 1, 1, lc).getDisplayValues()[0]; if (s_(head[1]).trim() || s_(head[2]).trim()) return;
    var v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
    v.forEach(function (r, i) { if (ser_(r[0]) === serial && (r[1] !== s_(mrow[1]) || r[2] !== s_(mrow[2]))) writeRows_(sh, i + 2, [[r[0], s_(mrow[1]), s_(mrow[2])]]); });
  });
}
function apply_(u, b) {
  var ops = b.ops || {}, conf = [], n = 0;
  (ops.sheets || []).forEach(function (o) { if (!ss_().getSheetByName(o.t)) { sheetFor_(o.t, o.head); log_(u.name, 'إضافة قسم', o.t, '', o.head.slice(3).join('، ')); n++; } });
  (ops.add || []).forEach(function (o) {
    var sh = ss_().getSheetByName(o.t); if (!sh) { conf.push('القسم «' + o.t + '» غير موجود.'); return; }
    if (o.t === T_MAIN && findSerial_(sh, ser_(o.row[0])) > 0) { conf.push('المسلسل ' + ser_(o.row[0]) + ' مستخدم بالفعل.'); return; }
    writeRows_(sh, sh.getLastRow() + 1, [o.row]); log_(u.name, o.t === T_MAIN ? 'إضافة فرد' : 'إضافة تسجيل', o.t, ser_(o.row[0]), brief_(o.row)); n++;
  });
  (ops.edit || []).forEach(function (o) {
    var sh = ss_().getSheetByName(o.t), full = o.t === T_MAIN; if (!sh) { conf.push('القسم «' + o.t + '» غير موجود.'); return; }
    var r = findRow_(sh, o.before, full), after = o.after;
    if (r < 0 && full) { r = findSerial_(sh, ser_(o.before[0]));
      if (r > 0) { var lc = Math.max(sh.getLastColumn(), after.length), cur = sh.getRange(r, 1, 1, lc).getDisplayValues()[0];
        after = cur.map(function (x, i) { return s_(o.before[i]) !== s_(o.after[i]) ? s_(o.after[i]) : x; }); } }
    if (r < 0) { conf.push('سجل في «' + o.t + '» للمسلسل ' + ser_(o.before[0]) + ' تم تغييره أو حذفه من مستخدم آخر.'); return; }
    writeRows_(sh, r, [after]); if (full) syncNames_(ser_(after[0]), after);
    log_(u.name, full ? 'تعديل بيانات فرد' : 'تعديل تسجيل', o.t, ser_(after[0]), diff_(o.before, o.after)); n++;
  });
  (ops.del || []).forEach(function (o) {
    var sh = ss_().getSheetByName(o.t); if (!sh) return;
    var r = findRow_(sh, o.row, o.t === T_MAIN); if (r < 0) return;
    sh.deleteRow(r); log_(u.name, o.t === T_MAIN ? 'حذف فرد' : 'حذف تسجيل', o.t, ser_(o.row[0]), brief_(o.row)); n++;
  });
  var ph = b.photos || {}; Object.keys(ph).forEach(function (id) { setPhoto_(id, ph[id]); log_(u.name, 'تغيير صورة', T_MAIN, id, ''); n++; });
  (b.delPh || []).forEach(function (id) { delPhoto_(id); });
  if (n) bump_();
  return { ok: true, ver: ver_(), conflicts: conf, ph: photoIndex_() };
}
function findSerial_(sh, serial) { var lr = sh.getLastRow(); if (lr < 2) return -1; var v = sh.getRange(2, 1, lr - 1, 1).getDisplayValues(); for (var i = 0; i < v.length; i++) if (ser_(v[i][0]) === serial) return i + 2; return -1; }
function brief_(r) { return (r || []).slice(1).map(s_).filter(function (x) { return x.trim(); }).join(' · ').slice(0, 300); }
function diff_(a, b) { var out = []; for (var i = 0; i < Math.max(a.length, b.length); i++) if (s_(a[i]) !== s_(b[i])) out.push(s_(a[i]) + ' ← ' + s_(b[i])); return out.join(' | ').slice(0, 300); }
function replaceAll_(u, b) {
  var keep = {}; keep[T_MAIN] = 1; (b.sheets || []).forEach(function (t) { keep[t.title] = 1; });
  writeTab_(b.main); (b.sheets || []).forEach(writeTab_);
  dataSheets_().forEach(function (sh) { if (!keep[sh.getName()]) ss_().deleteSheet(sh); });
  OLD.forEach(function (t) { var sh = ss_().getSheetByName(t); if (sh) ss_().deleteSheet(sh); });
  var ph = ss_().getSheetByName(T_PH); if (ph) ph.clear();
  try { ss_().setActiveSheet(ss_().getSheetByName(T_MAIN)); ss_().moveActiveSheet(1); } catch (e) {}
  bump_(); log_(u.name, 'رفع كل البيانات', '', '', (b.main.rows || []).length + ' فرد'); return { ok: true, ver: ver_() };
}

/* ---------- الصور ---------- */
function phSheet_() { var sh = ss_().getSheetByName(T_PH); if (!sh) { sh = ss_().insertSheet(T_PH); try { sh.hideSheet(); } catch (e) {} } return sh; }
function photoIndex_() { var sh = phSheet_(), lr = sh.getLastRow(), m = {}; if (lr < 1) return m; sh.getRange(1, 1, lr, 2).getDisplayValues().forEach(function (r) { if (ser_(r[0])) m[ser_(r[0])] = r[1]; }); return m; }
function phRow_(sh, id) { var lr = sh.getLastRow(); if (lr < 1) return -1; var v = sh.getRange(1, 1, lr, 1).getDisplayValues(); for (var i = 0; i < v.length; i++) if (ser_(v[i][0]) === id) return i + 1; return -1; }
function setPhoto_(id, data) {
  id = ser_(id); data = s_(data); if (!id || !/^data:image\//.test(data) || data.length > 600000) return;
  var sh = phSheet_(), r = phRow_(sh, id), parts = [];
  for (var i = 0; i < data.length; i += CHUNK) parts.push(data.slice(i, i + CHUNK));
  if (r < 0) r = sh.getLastRow() + 1; else sh.getRange(r, 1, 1, Math.max(sh.getLastColumn(), 1)).clearContent();
  writeRows_(sh, r, [[id, String(Date.now())].concat(parts)]);
}
function delPhoto_(id) { var sh = phSheet_(), r = phRow_(sh, ser_(id)); if (r > 0) sh.deleteRow(r); }
function getPhotos_(ids) {
  var sh = phSheet_(), lr = sh.getLastRow(), lc = sh.getLastColumn(), out = {}; if (lr < 1 || lc < 3) return out;
  var want = {}; ids.slice(0, 40).forEach(function (x) { want[ser_(x)] = 1; });
  sh.getRange(1, 1, lr, lc).getValues().forEach(function (r) { var id = ser_(r[0]); if (want[id]) out[id] = r.slice(2).map(s_).join(''); });
  return out;
}

/* ---------- سجل التعديلات ---------- */
function logSheet_() { var sh = ss_().getSheetByName(T_LOG); if (!sh) { sh = ss_().insertSheet(T_LOG); sh.appendRow(['الوقت', 'المستخدم', 'العملية', 'القسم', 'المسلسل', 'التفاصيل']); sh.setRightToLeft(true); } return sh; }
function log_(user, op, tab, serial, det) { try { writeRows_(logSheet_(), logSheet_().getLastRow() + 1, [[now_(), user, op, tab, serial, det]]); } catch (e) {} }
function log_read_(n) { var sh = logSheet_(), lr = sh.getLastRow(); if (lr < 2) return []; var s = Math.max(2, lr - n + 1); return sh.getRange(s, 1, lr - s + 1, 6).getDisplayValues().reverse(); }

/*CORE-END*/
