/**
 * شهادات الحضور المباشر وشهادات الشكر والتقدير – إضافة إلى السجل المركزي للدورة.
 * ملف مستقل: لا يغيّر بيانات المتدربين الحالية، ويحفظ في ورقة جديدة باسم «الحضور المباشر».
 *
 * التركيب (مرة واحدة):
 * 1) في مشروع Apps Script: + ← Script، سمّه Attendance، والصق هذا الملف كاملًا.
 * 2) في الملف القديم، أضف سطرًا واحدًا في أول كل دالة:
 *      function doGet(e) {
 *        var att = attGet_(e); if (att) return att;
 *        ...
 *      function doPost(e) {
 *        var att = attPost_(e); if (att) return att;
 *        ...
 * 3) Deploy ← Manage deployments ← ✎ ← Version: New version ← Deploy (ليبقى الرابط نفسه).
 */
var ATT_SHEET = 'الحضور المباشر';
var ATT_COLS = ['id', 'nameAr', 'nameEn', 'mobile', 'dept', 'courseAr', 'courseEn', 'eventDate', 'hours', 'cid', 'issuedAt', 'updatedAt', 'revokedAt', 'type'];
// type: فارغ = حضور مباشر، thanks = شكر وتقدير (courseAr عنوان البحث، courseEn المجلة، eventDate تاريخ النشر: سنة أو سنة-شهر أو تاريخ كامل)
var ATT_EDITABLE = ['nameAr', 'nameEn', 'mobile', 'dept', 'courseAr', 'courseEn', 'eventDate', 'hours'];
var ATT_MAX = 300;

/** التحقق العام من شهادة حضور. يعيد null لأي طلب آخر فيكمل الكود القديم عمله. */
function attGet_(e) {
  var p = (e && e.parameter) || {};
  if (p.action !== 'verify' || !/^KSMC-R[AT]-/i.test(String(p.cid || '').trim())) return null;
  var cid = String(p.cid).trim().toUpperCase();
  var r = attRead_(attSheet_()).filter(function (x) { return x.cid === cid; })[0];
  var out = !r ? { ok: true, valid: false }
    : r.revokedAt ? { ok: true, valid: false, revoked: true, type: r.type || 'att' }
    : { ok: true, valid: true, type: r.type || 'att', cid: r.cid, nameAr: r.nameAr, nameEn: r.nameEn, courseAr: r.courseAr, courseEn: r.courseEn, eventDate: r.eventDate, hours: r.hours };
  var cb = /^[A-Za-z_$][\w$]{0,60}$/.test(p.callback || '') ? p.callback : '';
  var s = JSON.stringify(out);
  return ContentService.createTextOutput(cb ? cb + '(' + s + ')' : s)
    .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

/** عمليات المسؤول: att_list / att_issue / att_update / att_revoke. */
function attPost_(e) {
  var b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return null; }
  if (!b || !/^att_/.test(String(b.action || ''))) return null;
  var out;
  try {
    if (!attAuth_(b.key)) out = { ok: false, error: 'unauthorized' };
    else if (b.action === 'att_list') out = { ok: true, rows: attRead_(attSheet_()) };
    else {
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        out = b.action === 'att_issue' ? attIssue_(b)
          : b.action === 'att_update' ? attUpdate_(b)
          : b.action === 'att_revoke' ? attRevoke_(b)
          : { ok: false, error: 'bad_action' };
        SpreadsheetApp.flush();
      } finally { lock.releaseLock(); }
    }
  } catch (err) {
    console.error(err);
    out = { ok: false, error: 'server' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** كلمة المرور نفسها المستخدمة في لوحة التحكم: نسأل الكود القديم فلا تُكتب هنا. */
function attAuth_(key) {
  key = String(key || '');
  if (!key) return false;
  var t = doGet({ parameter: { action: 'list', key: key } }).getContent();
  try { return JSON.parse(t.slice(t.indexOf('{'), t.lastIndexOf('}') + 1)).ok === true; } catch (err) { return false; }
}

function attSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) { // مشروع غير مرتبط بجدول: ننشئ جدولًا خاصًا بالحضور مرة واحدة
    var props = PropertiesService.getScriptProperties(), id = props.getProperty('ATT_SPREADSHEET_ID');
    if (id) ss = SpreadsheetApp.openById(id);
    else { ss = SpreadsheetApp.create('سجل شهادات الحضور المباشر'); props.setProperty('ATT_SPREADSHEET_ID', ss.getId()); }
  }
  var sh = ss.getSheetByName(ATT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ATT_SHEET);
    sh.getRange(1, 1, sh.getMaxRows(), ATT_COLS.length).setNumberFormat('@'); // نص: يحفظ صفر الجوال ويمنع الصيغ
    sh.getRange(1, 1, 1, ATT_COLS.length).setValues([ATT_COLS]);
    sh.setFrozenRows(1);
  } else if (sh.getRange(1, ATT_COLS.length, 1, 1).getDisplayValues()[0][0] !== 'type') { // ورقة من الإصدار الأول
    sh.getRange(1, 1, 1, ATT_COLS.length).setNumberFormat('@').setValues([ATT_COLS]);
  }
  return sh;
}

function attRead_(sh) {
  var n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, ATT_COLS.length).getDisplayValues().map(function (v) {
    var r = {};
    ATT_COLS.forEach(function (c, i) { r[c] = v[i]; });
    return r;
  });
}

function attWrite_(sh, row, recs) {
  sh.getRange(row, 1, recs.length, ATT_COLS.length).setNumberFormat('@')
    .setValues(recs.map(function (r) { return ATT_COLS.map(function (c) { return r[c] || ''; }); }));
}

function attClean_(x) {
  var r = {};
  ATT_EDITABLE.forEach(function (c) {
    r[c] = String(x && x[c] != null ? x[c] : '').replace(/\s+/g, ' ').trim().replace(/^[=+@-]+(?!\d)/, '').slice(0, c === 'courseAr' ? 400 : 160);
  });
  r.type = x && x.type === 'thanks' ? 'thanks' : '';
  var full = r.type && /^\d{4}(-\d{2})?$/.test(r.eventDate) ? (r.eventDate + '-01-01').slice(0, 10) : r.eventDate;
  var d = /^(\d{4})-(\d{2})-(\d{2})$/.exec(full), dt = d && new Date(Date.UTC(+d[1], d[2] - 1, +d[3]));
  r.valid = !!(r.nameAr && r.courseAr && dt && !isNaN(dt) && dt.toISOString().slice(0, 10) === full);
  return r;
}

/** الشخص نفسه في الدورة نفسها واليوم نفسه = شهادة واحدة. */
function attKey_(r) { return [r.type || '', r.nameAr, r.mobile, r.courseAr, r.eventDate].join('|').toLowerCase(); }

function attIssue_(b) {
  var items = Array.isArray(b.items) ? b.items : [];
  if (!items.length || items.length > ATT_MAX) return { ok: false, error: 'bad_items' };
  var recs = items.map(attClean_);
  if (recs.some(function (r) { return !r.valid; })) return { ok: false, error: 'bad_items' };
  var sh = attSheet_(), rows = attRead_(sh), keys = {}, cids = {}, now = new Date().toISOString();
  rows.forEach(function (r) { keys[attKey_(r)] = 1; cids[r.cid] = 1; });
  var add = [];
  recs.forEach(function (r) {
    var k = attKey_(r);
    if (keys[k]) return;
    keys[k] = 1;
    do { r.cid = (r.type ? 'KSMC-RT-' : 'KSMC-RA-') + (r.type ? now : r.eventDate).slice(0, 4) + '-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase(); } while (cids[r.cid]);
    cids[r.cid] = 1;
    r.id = Utilities.getUuid(); r.issuedAt = now; r.updatedAt = now; r.revokedAt = '';
    add.push(r);
  });
  if (add.length) attWrite_(sh, sh.getLastRow() + 1, add);
  return { ok: true, added: add.length, skipped: recs.length - add.length, rows: attRead_(sh) };
}

function attEdit_(id, fn) {
  var sh = attSheet_(), rows = attRead_(sh);
  for (var i = 0; i < rows.length; i++) if (rows[i].id && rows[i].id === id) {
    var err = fn(rows[i], rows);
    if (err) return { ok: false, error: err };
    rows[i].updatedAt = new Date().toISOString();
    attWrite_(sh, i + 2, [rows[i]]);
    return { ok: true, rows: rows };
  }
  return { ok: false, error: 'not_found' };
}

function attUpdate_(b) {
  return attEdit_(b.id, function (r, rows) {
    var item = b.item || {};
    item.type = r.type; // النوع ورقم الشهادة لا يتغيران بالتعديل
    var c = attClean_(item);
    if (!c.valid) return 'bad_items';
    var k = attKey_(c);
    if (rows.some(function (x) { return x.id !== r.id && attKey_(x) === k; })) return 'duplicate';
    ATT_EDITABLE.forEach(function (f) { r[f] = c[f]; });
  });
}

function attRevoke_(b) {
  return attEdit_(b.id, function (r) { r.revokedAt = b.revoked ? new Date().toISOString() : ''; });
}
