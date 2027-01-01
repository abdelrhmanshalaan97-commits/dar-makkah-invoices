/**
 * @OnlyCurrentDoc
 * فواتير جملة دار مكة: خادم البيانات. يُلصق في Extensions > Apps Script داخل شيت جوجل.
 */
var SEED = null; /*SEED*/
/** كشف مخزون يُملأ مرة واحدة من «تجهيز الشيت»: [المعرّف، الاسم، نسخ الكرتونة، العدد]. لا يمس عددًا مسجلًا. */
var STOCK = null; /*STOCK*/

var T_INV = 'الفواتير', T_SET = 'الإعدادات', T_USERS = 'المستخدمون', T_LOG = 'سجل التعديلات', T_BOOK = 'الكتب والمخزون';
var HEAD = {};
HEAD[T_INV] = ['المعرّف', 'رقم الفاتورة', 'التاريخ', 'العميل', 'الحالة', 'الكتب', 'الإجمالي $', 'المدفوع $', 'المتبقي $', 'بيانات التطبيق (لا تعدّلها)'];
HEAD[T_SET] = ['الاسم', 'القيمة'];
HEAD[T_USERS] = ['الاسم', 'الصلاحية', 'مفعّل', 'بصمة الرمز', 'تاريخ الإضافة'];
HEAD[T_LOG] = ['الوقت', 'المستخدم', 'الإجراء', 'المعرّف', 'قبل', 'بعد'];
HEAD[T_BOOK] = ['المعرّف', 'الكتاب', 'تفاصيل', 'المؤلف', 'سعر الجملة $', 'المخزون', 'النوع', 'نسخ الكرتونة'];
var ADDED = 'مضاف', REMOVED = 'محذوف';
var EDITOR = 'محرر', VIEWER = 'مشاهد', YES = 'نعم', NO = 'لا', FIRST = 239385;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('فواتير الجملة')
    .addItem('1. تجهيز الشيت', 'setup')
    .addItem('2. إضافة مستخدم', 'addUser')
    .addItem('إيقاف مستخدم', 'disableUser')
    .addToUi();
}

function setup() {
  Object.keys(HEAD).forEach(make_);
  var n = 0;
  if (SEED && sheet_(T_INV).getLastRow() < 2) {
    SEED.forEach(function (v) { append_(T_INV, [row_(valid_(v))]); n++; });
  }
  var k = STOCK ? fillStock_() : 0;
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert('تم تجهيز الشيت.' + (n ? ' نُقلت ' + n + ' فاتورة.' : '') + (k ? ' حُدّث مخزون ' + k + ' كتابًا.' : '') + '\nالخطوة التالية: إضافة مستخدم.');
}

function fillStock_() {
  var lock = LockService.getScriptLock(), n = 0;
  lock.waitLock(20000);
  try {
    STOCK.forEach(function (x) {
      var b = books_().filter(function (y) { return y.id === x[0]; })[0] || { id: x[0], n: x[1], s: '', a: '', p: 0, q: null, k: '', c: null };
      if (b.q != null && b.c != null) return;
      if (b.q == null) b.q = x[3];
      if (b.c == null) b.c = x[2];
      putBook_(b); n++;
    });
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return n;
}
function make_(name) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (sh && sh.getLastColumn() >= HEAD[name].length) return;
  if (!sh) sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
}

function addUser() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('إضافة مستخدم', 'اسم المستخدم:', ui.ButtonSet.OK_CANCEL);
  var name = r.getResponseText().trim();
  if (r.getSelectedButton() !== ui.Button.OK || !name) return;
  if (rows_(T_USERS).some(function (u) { return text_(u[0]) === name && u[2] === YES; })) {
    ui.alert('يوجد مستخدم مفعّل بهذا الاسم. أوقفه أولًا لإصدار رمز جديد.');
    return;
  }
  var a = ui.alert('صلاحية ' + name, 'هل يُسمح له بالإضافة والتعديل والحذف؟\nنعم = محرر، لا = مشاهد فقط', ui.ButtonSet.YES_NO_CANCEL);
  if (a !== ui.Button.YES && a !== ui.Button.NO) return;
  var code = newCode_();
  append_(T_USERS, [[name, a === ui.Button.YES ? EDITOR : VIEWER, YES, hash_(clean_(code)), new Date().toISOString()]]);
  SpreadsheetApp.flush();
  ui.alert('رمز دخول ' + name, code + '\n\nانسخه الآن وأرسله له وحده. لن يظهر مرة أخرى.', ui.ButtonSet.OK);
}

function disableUser() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('إيقاف مستخدم', 'اسم المستخدم:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = r.getResponseText().trim(), n = 0;
  rows_(T_USERS).forEach(function (u, i) {
    if (text_(u[0]) === name && u[2] === YES) { sheet_(T_USERS).getRange(i + 2, 3).setValue(NO); n++; }
  });
  ui.alert(n ? 'تم إيقاف ' + name + '.' : 'لا يوجد مستخدم مفعّل بهذا الاسم.');
}

function doGet() { return out_({ ok: true, service: 'dar-makkah-invoices' }); }

function doPost(e) {
  try {
    var req = JSON.parse(e.postData.contents);
    var user = auth_(req.code);
    if (!user) return out_({ ok: false, error: 'unauthorized' });
    if (req.action !== 'list' && user.role !== EDITOR) return out_({ ok: false, error: 'forbidden' });
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return out_({ ok: false, error: 'busy' });
    try {
      make_(T_BOOK);
      if (req.action === 'save') save_(req, user);
      else if (req.action === 'delete') remove_(req, user);
      else if (req.action === 'prices') prices_(req, user);
      else if (req.action === 'book') book_(req, user);
      else if (req.action === 'stock' || req.action === 'pack') stock_(req, user);
      else if (req.action !== 'list') fail_('bad_request');
      SpreadsheetApp.flush();
      return out_({ ok: true, user: user, invoices: read_().map(function (x) { return x.v; }), prices: getPrices_(), books: books_() });
    } finally { lock.releaseLock(); }
  } catch (err) {
    if (err && err.code) return out_({ ok: false, error: err.code });
    console.error(err);
    return out_({ ok: false, error: 'server' });
  }
}

function save_(req, user) {
  var v = valid_(req.invoice), all = read_(), cur = null, max = FIRST - 1, taken = false;
  all.forEach(function (x) {
    if (x.v.id === v.id) { cur = x; return; }
    if (x.v.num === v.num) taken = true;
    if (x.v.num > max) max = x.v.num;
  });
  if (!cur) {
    if (req.rev) fail_('conflict'); // حُذفت أثناء التعديل
    if (taken) { if (!req.auto) fail_('dup_num'); v.num = max + 1; }
    append_(T_INV, [row_(v)]);
    move_([], v.lines);
    log_(user, 'إضافة', v.id, '', v);
    return;
  }
  if (!req.rev) { // إعادة إرسال بعد انقطاع: لا تُكرَّر الفاتورة
    if (req.auto) v.num = cur.v.num;
    if (rev_(v) === cur.v.rev) return;
    fail_('conflict');
  }
  if (req.rev !== cur.v.rev) fail_('conflict');
  if (taken) fail_('dup_num');
  write_(T_INV, cur.row, [row_(v)]);
  move_(cur.v.lines, v.lines);
  log_(user, 'تعديل', v.id, cur.v, v);
}

function remove_(req, user) {
  var cur = read_().filter(function (x) { return x.v.id === req.id; })[0];
  if (!cur) return;
  if (req.rev !== cur.v.rev) fail_('conflict');
  sheet_(T_INV).deleteRow(cur.row);
  move_(cur.v.lines, []);
  log_(user, 'حذف', cur.v.id, cur.v, '');
}

var BOOK_ID = /^(\d{1,3}[ab]?|c\d{1,6})$/;
/** كتب مضافة من التطبيق، ومخزون أي كتاب. خانة المخزون الفارغة تعني أن الكتاب بلا متابعة مخزون. */
function books_() {
  return rows_(T_BOOK).map(function (r, i) {
    var q = r[5] === '' || isNaN(Number(r[5])) ? null : Number(r[5]);
    return { id: text_(r[0]), n: text_(r[1]), s: text_(r[2]), a: text_(r[3]), p: Number(r[4]) || 0, q: q, k: text_(r[6]), c: Number(r[7]) > 0 ? Number(r[7]) : null, row: i + 2 };
  }).filter(function (b) { return b.id; });
}
function putBook_(b) {
  var row = [b.id, b.n, b.s, b.a, b.p || '', b.q == null ? '' : b.q, b.k, b.c || ''];
  if (b.row) write_(T_BOOK, b.row, [row]); else append_(T_BOOK, [row]);
}
/** يرجع كميات الفاتورة القديمة إلى المخزون ويخصم الجديدة. */
function move_(before, after) {
  var d = {};
  before.forEach(function (l) { d[l.id] = (d[l.id] || 0) + l.q; });
  after.forEach(function (l) { d[l.id] = (d[l.id] || 0) - l.q; });
  books_().forEach(function (b) {
    if (b.q == null || b.k === REMOVED || !d[b.id]) return;
    sheet_(T_BOOK).getRange(b.row, 6).setValue(b.q + d[b.id]);
  });
}
function count_(n) { if (typeof n !== 'number' || n % 1 || Math.abs(n) > 1e7) fail_('bad_request'); return n; }
function pack_(n) { if (n == null) return null; if (!(count_(n) > 0 && n <= 1e5)) fail_('bad_request'); return n; }
function book_(req, user) {
  var all = books_(), t = req.book || {}, s = function (v) { return String(v == null ? '' : v).trim().replace(/\s+/g, ' ').slice(0, 200); };
  var cur = all.filter(function (b) { return b.id === t.id && b.k === ADDED; })[0], before = cur ? JSON.stringify(cur) : '';
  if (t.id && !cur) fail_('no_book');
  if (req.del) {
    if (!cur) fail_('no_book');
    cur.k = REMOVED; putBook_(cur);
    return log_(user, 'حذف كتاب', cur.id, before, '');
  }
  var n = s(t.n), sub = s(t.s), a = s(t.a);
  if (!n) fail_('bad_request');
  var same = all.filter(function (b) { return b.k === ADDED && b.n === n && b.s === sub && b.id !== t.id; })[0];
  if (same) {
    if (!cur && same.a === a && same.p === t.p && same.q === (t.q == null ? null : t.q) && same.c === (t.c || null)) return; // إعادة إرسال بعد انقطاع
    fail_('dup_book');
  }
  if (cur) { cur.n = n; cur.s = sub; cur.a = a; } else {
    if (!(t.p > 0 && t.p < 1e6)) fail_('bad_request');
    var max = all.reduce(function (m, b) { return b.id.charAt(0) === 'c' ? Math.max(m, Number(b.id.slice(1)) || 0) : m; }, 0);
    cur = { id: 'c' + (max + 1), n: n, s: sub, a: a, p: r2_(t.p), q: t.q == null ? null : count_(t.q), k: ADDED, c: pack_(t.c) };
  }
  putBook_(cur);
  log_(user, before ? 'تعديل كتاب' : 'إضافة كتاب', cur.id, before, JSON.stringify(cur));
}
/** المخزون أو نسخ الكرتونة. was هو العدد الذي رآه المستخدم، فلا يمحو خصمًا حدث من جهاز آخر. */
function stock_(req, user) {
  if (!BOOK_ID.test(req.id)) fail_('bad_request');
  var cur = books_().filter(function (b) { return b.id === req.id; })[0];
  if (cur ? cur.k === REMOVED : req.id.charAt(0) === 'c') fail_('no_book');
  cur = cur || { id: req.id, n: String(req.n || '').slice(0, 200), s: '', a: '', p: 0, q: null, k: '', c: null };
  var isPack = req.action === 'pack', old = isPack ? cur.c : cur.q;
  if (isPack) cur.c = pack_(req.set);
  else {
    if ((req.was == null ? null : req.was) !== old) fail_('stock_changed');
    cur.q = req.set == null ? null : count_(req.set);
  }
  putBook_(cur);
  log_(user, isPack ? 'نسخ الكرتونة' : 'مخزون', cur.id, String(old == null ? '-' : old), String(req.set == null ? '-' : req.set));
}

/** يغيّر النسبة أو سعر كتاب واحد، فلا يمسح مستخدم أسعار غيره. */
function prices_(req, user) {
  var p = getPrices_(), before = JSON.stringify(p);
  if (req.rate != null) {
    if (!(req.rate > 0 && req.rate <= 200)) fail_('bad_request');
    p.rate = Number(req.rate);
  }
  if (req.book != null) {
    if (!BOOK_ID.test(req.book)) fail_('bad_request');
    if (req.price == null) delete p.ov[req.book];
    else { if (!(req.price > 0 && req.price < 1e6)) fail_('bad_request'); p.ov[req.book] = r2_(req.price); }
  }
  var i = rows_(T_SET).map(function (r) { return text_(r[0]); }).indexOf('prices'), row = ['prices', JSON.stringify(p)];
  if (i < 0) append_(T_SET, [row]); else write_(T_SET, i + 2, [row]);
  log_(user, 'أسعار', String(req.book || 'النسبة'), before, JSON.stringify(p));
}
function getPrices_() {
  var r = rows_(T_SET).filter(function (x) { return text_(x[0]) === 'prices'; })[0], p = {};
  try { p = r ? JSON.parse(r[1]) : {}; } catch (e) { fail_('server'); }
  return { rate: p.rate || 65, ov: p.ov || {} };
}

function read_() {
  var out = [];
  rows_(T_INV).forEach(function (r, i) {
    if (!r[9]) return;
    var v = JSON.parse(r[9]);
    v.rev = rev_(v);
    out.push({ row: i + 2, v: v });
  });
  return out;
}

function valid_(t) {
  t = t || {};
  var s = function (v, max) { return String(v == null ? '' : v).trim().slice(0, max); };
  var pos = function (n, max) { n = Number(n); if (!(n > 0 && n <= max)) fail_('bad_request'); return n; };
  var day = function (d) { d = s(d, 10); if (!/^\d{4}-\d\d-\d\d$/.test(d)) fail_('bad_request'); return d; };
  if (!Array.isArray(t.lines) || !t.lines.length || t.lines.length > 200 || !Array.isArray(t.pays || [])) fail_('bad_request');
  var v = {
    id: s(t.id, 81), num: Math.floor(pos(t.num, 1e12)), date: day(t.date), cust: s(t.cust, 200).replace(/\s+/g, ' '), note: s(t.note, 500),
    disc: Math.min(100, Math.max(0, Number(t.disc) || 0)),
    lines: t.lines.map(function (l) { return { id: s(l.id, 10), n: s(l.n, 200), s: s(l.s, 200), q: Math.floor(pos(l.q, 1e6)), p: r2_(pos(l.p, 1e6)) }; }),
    pays: (t.pays || []).map(function (p) { return { a: r2_(pos(p.a, 1e9)), d: day(p.d) }; })
  };
  if (!/^[\w-]{1,80}$/.test(v.id) || !v.cust || v.lines.some(function (l) { return !l.n || !l.q; })) fail_('bad_request');
  if (JSON.stringify(v).length > 45000) fail_('too_big');
  return v;
}

function row_(v) {
  var sub = r2_(v.lines.reduce(function (t, l) { return t + r2_(l.q * l.p); }, 0)), tot = r2_(sub - r2_(sub * v.disc / 100));
  var paid = r2_(v.pays.reduce(function (t, p) { return t + p.a; }, 0));
  var books = v.lines.map(function (l) { return l.q + ' × ' + l.n + ' @ ' + l.p; }).join('\n');
  return [v.id, v.num, v.date, v.cust, v.note, books, tot, paid, r2_(tot - paid), JSON.stringify(v)];
}
function rev_(v) {
  return hash_(JSON.stringify([v.id, v.num, v.date, v.cust, v.note, v.disc, v.lines.map(function (l) { return [l.id, l.n, l.s, l.q, l.p]; }), v.pays.map(function (p) { return [p.a, p.d]; })])).slice(0, 16);
}
function r2_(n) { return Math.round((Number(n) + 2.220446049250313e-16) * 100) / 100; }

function auth_(code) {
  code = clean_(code);
  if (code.length < 16) return null;
  var h = hash_(code);
  var u = rows_(T_USERS).filter(function (r) { return r[3] === h && r[2] === YES; })[0];
  return u ? { name: text_(u[0]), role: u[1] === EDITOR ? EDITOR : VIEWER } : null;
}
function newCode_() {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  var abc = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = '';
  for (var i = 0; i < 20; i++) s += (i && i % 5 === 0 ? '-' : '') + abc[(b[i] + 256) % 32];
  return s;
}
function clean_(c) { return String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name) { return ss_().getSheetByName(name) || fail_('not_ready'); }
function rows_(name) {
  var sh = sheet_(name), n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, HEAD[name].length).getValues() : [];
}
/** الأرقام تُكتب أرقامًا ليمكن جمعها، وكل ما عداها نص صريح. */
function write_(name, row, values) {
  sheet_(name).getRange(row, 1, values.length, values[0].length)
    .setNumberFormats(values.map(function (r) { return r.map(function (v, i) { return typeof v !== 'number' ? '@' : (name === T_BOOK ? i > 4 : i === 1) ? '0' : '0.00'; }); }))
    .setValues(values.map(function (r) { return r.map(safe_); }));
}
function append_(name, values) {
  var sh = sheet_(name), row = sh.getLastRow() + 1, need = row + values.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
  write_(name, row, values);
}
function log_(user, action, id, before, after) {
  var j = function (v) { return !v ? '' : (typeof v === 'string' ? v : JSON.stringify(v)).slice(0, 45000); };
  append_(T_LOG, [[new Date().toISOString(), user.name, action, id, j(before), j(after)]]);
}
/** يمنع تفسير النص كمعادلة. */
function safe_(v) { if (typeof v === 'number') return v; v = String(v == null ? '' : v); return /^[=+]/.test(v) ? '\u200B' + v : v; }
function text_(v) { return String(v == null ? '' : v).replace(/^\u200B/, '').trim(); }
function fail_(code) { var e = new Error(code); e.code = code; throw e; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
