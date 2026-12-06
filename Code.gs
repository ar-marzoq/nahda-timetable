/**
 * نظام حضور وانصراف المعلمين — أكاديمية نهضة العالمية
 * Nahda Academy — Staff Attendance System
 * النسخة 1.1 (ثنائية اللغة) — Google Apps Script + Google Sheets
 *
 * طريقة التركيب (مرة واحدة) | Setup (once):
 *  1) أنشئ ملف Google Sheets بحساب المدرسة وسمّه «حضور المعلمين».
 *  2) الإضافات (Extensions) ← Apps Script.
 *  3) الصق هذا الملف في Code.gs، وأضف ملف HTML باسم Index والصق فيه Index.html.
 *  4) إعدادات المشروع ← فعّل «Show appsscript.json» والصق محتوى appsscript.json.
 *  5) اختر الدالة setup واضغط Run ووافق على الصلاحيات.
 *  6) عبّئ ورقة «الموظفون»: البريد، الاسم، القسم، الدور، بريد المعتمِد.
 *  7) Deploy ← New deployment ← Web app:
 *       Execute as: Me   |   Who has access: Anyone within nahda-academy.edu.sa
 *  8) أرسل رابط التطبيق للمعلمين.
 *
 * طريقة التحقق الافتراضية: رمز QR متغيّر يُعرض على شاشة البوابة.
 *  - أضف في «الموظفون» حسابًا للشاشة بدور «بوابة» (مثل gate@nahda-academy.edu.sa)
 *    وافتح به رابط التطبيق على التابلت عند المدخل، فتظهر شاشة QR تلقائيًا.
 *  - يمكن للمدير أيضًا فتح الشاشة بإضافة ?gate=1 إلى رابط التطبيق.
 *  - لاحقًا يمكن تغيير verify في الإعدادات إلى IP أو QR+IP بعد معرفة عنوان IP المدرسة.
 */

const SH = { SET: 'الإعدادات', STAFF: 'الموظفون', LOG: 'سجل الحضور', PERM: 'الاستئذانات' };
const TZ = 'Asia/Riyadh';

const STAFF_HEAD = ['البريد Email', 'الاسم Name', 'القسم Department', 'الدور Role', 'بريد المعتمِد Approver email', 'معرّف الجهاز Device ID', 'نشط Active'];
const LOG_HEAD = ['المعرف ID', 'التاريخ Date', 'البريد Email', 'الاسم Name', 'النوع Type', 'الوقت Time', 'الحالة Status', 'الدقائق Minutes', 'عنوان IP', 'الشبكة Network', 'الجهاز Device', 'ملاحظة Note', 'خط العرض Lat', 'خط الطول Lng', 'دقة الموقع Accuracy (m)', 'البعد عن المدرسة Distance (m)', 'الموقع Location'];
const PERM_HEAD = ['المعرف ID', 'تاريخ الطلب Requested', 'البريد Email', 'الاسم Name', 'التاريخ Date', 'النوع Type', 'من From', 'إلى To', 'السبب Reason', 'الحالة Status', 'المعتمِد Approver', 'قرار بواسطة Decided by', 'وقت القرار Decided at', 'تعليق Comment'];
const SET_ROWS = [
  ['schoolName', 'أكاديمية نهضة العالمية', 'اسم المدرسة بالعربية'],
  ['schoolNameEn', 'Nahda International Academy', 'School name in English'],
  ['domain', 'nahda-academy.edu.sa', 'نطاق حسابات المدرسة | School account domain'],
  ['start', '07:40', 'بداية الدوام الافتراضية | Default start (HH:MM)'],
  ['end', '16:00', 'نهاية الدوام الافتراضية | Default end (HH:MM)'],
  ['hours', '0=07:40-16:00, 1=07:40-16:00, 2=07:40-16:00, 3=07:40-15:30, 4=07:40-15:30', 'الدوام لكل يوم: رقم اليوم=البداية-النهاية (0=الأحد … 4=الخميس) | Hours per day'],
  ['grace', '10', 'مهلة التأخير بالدقائق | Grace minutes'],
  ['earliest', '05:30', 'أقرب وقت لتسجيل الحضور | Earliest check-in'],
  ['workdays', '0,1,2,3,4', 'أيام العمل | Workdays: 0=Sun 1=Mon 2=Tue 3=Wed 4=Thu 5=Fri 6=Sat'],
  ['verify', 'QR', 'طريقة التحقق | Verification: QR أو IP أو QR+IP'],
  ['qrSeconds', '30', 'مدة تغيّر رمز QR بالثواني | QR refresh seconds'],
  ['passMinutes', '3', 'مهلة التسجيل بعد مسح الرمز بالدقائق | Minutes to record after scanning'],
  ['allowedIPs', '', 'عناوين IP العامة للمدرسة، يفصل بينها فاصلة | School public IPs, comma separated'],
  ['emails', 'نعم', 'إشعارات البريد | Email notifications (نعم / لا)'],
  ['geo', 'إلزامي', 'موقع الجوال عند التسجيل | Phone location on record: إلزامي (required) / اختياري (optional) / معطّل (off)'],
  ['schoolLat', '', 'خط عرض المدرسة (يُضبط من زر «تحديد موقع المدرسة») | School latitude'],
  ['schoolLng', '', 'خط طول المدرسة | School longitude'],
  ['radius', '150', 'نطاق المدرسة بالأمتار | School radius in metres'],
  ['terms', '1=2026-09-01..2027-01-07, 2=2027-01-17..2027-06-29', 'الفصول الدراسية: رقم=من..إلى | Terms: n=from..to'],
  ['holidays', '2026-09-23..2026-09-24, 2026-10-30..2026-11-07, 2027-01-08..2027-01-16, 2027-02-19..2027-02-22, 2027-02-26..2027-03-13, 2027-05-13..2027-05-22', 'الإجازات (لا تُحسب أيام عمل) من..إلى | Holidays (not counted): from..to'],
  ['notifyEmails', 'jmcaleese@nahda-academy.edu.sa, balsuhaymi@nahda-academy.edu.sa, amarzouq@nahda-academy.edu.sa', 'من يصله بريد طلبات الاستئذان (مفصولة بفواصل) | Who receives permission-request emails (comma-separated)'],
  ['gateEmails', 'yalhanbali@nahda-academy.edu.sa', 'من يحق له فتح شاشة البوابة (?gate=1) غير المديرين | Non-admins allowed to open the gate screen'],
  ['editorEmails', 'amarzouq@nahda-academy.edu.sa', 'من يحق له تعديل أو حذف أو إضافة الحضور والانصراف | Who may edit, delete or add attendance records'],
  ['outGrace', '0=10, 1=10', 'سماحية الانصراف قبل نهاية الدوام بالدقائق لكل يوم (0=الأحد … 4=الخميس) | Early check-out tolerance in minutes per weekday'],
  ['launchDate', '2026-11-27', 'تاريخ بدء التشغيل، لا تُحسب الأيام قبله (YYYY-MM-DD) | Launch date: earlier days are not counted']
];

const TYPES = { IN: 'حضور', OUT: 'انصراف', EXIT: 'خروج مؤقت', BACK: 'عودة' };
const PTYPES = { LATE: 'تأخر صباحي', EARLY: 'انصراف مبكر', TEMP: 'خروج مؤقت' };
const PST = { PENDING: 'قيد المراجعة', OK: 'مقبول', NO: 'مرفوض', CANCEL: 'ملغى' };
const ROLES = { T: 'معلم', A: 'معتمِد', M: 'مدير', G: 'بوابة' };
const EN = {
  'حضور': 'Check-in', 'انصراف': 'Check-out', 'خروج مؤقت': 'Temporary exit', 'عودة': 'Return',
  'تأخر صباحي': 'Late arrival', 'انصراف مبكر': 'Early leave',
  'قيد المراجعة': 'Pending', 'مقبول': 'Approved', 'مرفوض': 'Rejected', 'ملغى': 'Cancelled'
};

/** رسالة خطأ ثنائية اللغة — الواجهة تعرض الجزء المناسب */
function E(ar, en) { return new Error(ar + ' || ' + en); }

/* ===================== الواجهة ===================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('حضور المعلمين | Staff Attendance — Nahda')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ===================== التهيئة ===================== */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Run setup from the Apps Script editor bound to the Sheet.');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SSID', ss.getId());
  if (!props.getProperty('QR_SECRET')) props.setProperty('QR_SECRET', Utilities.getUuid() + Utilities.getUuid());
  ss.setSpreadsheetTimeZone(TZ);
  mk_(ss, SH.SET, ['المفتاح Key', 'القيمة Value', 'الوصف Description'], SET_ROWS);
  const me = (Session.getActiveUser().getEmail() || '').toLowerCase();
  mk_(ss, SH.STAFF, STAFF_HEAD, [[me, 'مدير النظام', 'الإدارة', ROLES.M, '', '', 'نعم']]);
  mk_(ss, SH.LOG, LOG_HEAD, []);
  mk_(ss, SH.PERM, PERM_HEAD, []);
  const st = ss.getSheetByName(SH.STAFF);
  st.getRange('D2:D1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([ROLES.T, ROLES.A, ROLES.M, ROLES.G]).build());
  st.getRange('G2:G1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['نعم', 'لا']).build());
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
}

function mk_(ss, name, head, rows) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, head.length).setValues([head])
    .setFontWeight('bold').setBackground('#812146').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  return sh;
}

/* ===================== أدوات ===================== */
function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SSID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}
function sheet_(n) { return ss_().getSheetByName(n); }
function rows_(n) {
  const sh = sheet_(n);
  const v = sh.getDataRange().getDisplayValues();
  return { sh: sh, data: v.slice(1) };
}
function cfg_() {
  const o = {};
  const R = rows_(SH.SET);
  R.data.forEach(function (r) { o[r[0]] = String(r[1]).trim(); });
  const miss = SET_ROWS.filter(function (r) { return !(r[0] in o); });
  if (miss.length) { // إضافة الإعدادات الجديدة تلقائيًا دون المساس بالقائم
    R.sh.getRange(R.data.length + 2, 1, miss.length, 3).setNumberFormat('@').setValues(miss);
    miss.forEach(function (r) { o[r[0]] = r[1]; });
  }
  const gm = String(o.geo || 'إلزامي');
  o.geoMode = /معطل|معطّل|off/i.test(gm) ? 'off' : (/اختياري|optional/i.test(gm) ? 'opt' : 'req');
  o.sLat = parseFloat(o.schoolLat); o.sLng = parseFloat(o.schoolLng);
  o.hasSchool = isFinite(o.sLat) && isFinite(o.sLng) && Math.abs(o.sLat) <= 90 && Math.abs(o.sLng) <= 180;
  o.radiusN = Math.max(30, parseInt(o.radius, 10) || 150);
  const rng = function (x) { const m = String(x).match(/(\d{4}-\d{2}-\d{2})\s*\.\.\s*(\d{4}-\d{2}-\d{2})/); return m ? [m[1], m[2]] : null; };
  o.termList = [];
  String(o.terms || '').split(',').forEach(function (part) { const m = part.match(/^\s*(\d+)\s*=(.+)$/); const r = m && rng(m[2]); if (r) o.termList.push({ n: +m[1], from: r[0], to: r[1] }); });
  o.termList.sort(function (a, b) { return a.n - b.n; });
  o.hol = [];
  String(o.holidays || '').split(',').forEach(function (part) { const r = rng(part); if (r) o.hol.push(r); else { const d = String(part).trim(); if (/^\d{4}-\d{2}-\d{2}$/.test(d)) o.hol.push([d, d]); } });
  o.graceN = parseInt(o.grace, 10) || 0;
  o.verify = String(o.verify || 'QR').toUpperCase().replace(/\s/g, '');
  o.qrOn = o.verify.indexOf('QR') > -1;
  o.ipOn = o.verify.indexOf('IP') > -1;
  o.qrSec = Math.max(15, parseInt(o.qrSeconds, 10) || 30);
  o.passMin = Math.max(1, parseInt(o.passMinutes, 10) || 3);
  o.ips = (o.allowedIPs || '').split(',').map(function (s) { return s.trim(); }).filter(String);
  o.days = (o.workdays || '0,1,2,3,4').split(',').map(function (s) { return parseInt(s, 10); });
  const ld = String(o.launchDate || '').replace(/^'/, '').trim();
  const lm = ld.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  o.launch = lm ? lm[1] + '-' + ('0' + lm[2]).slice(-2) + '-' + ('0' + lm[3]).slice(-2) : '';
  o.hoursMap = {};
  String(o.hours || '').split(',').forEach(function (p) {
    const m = p.trim().match(/^(\d)\s*=\s*(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})$/);
    if (m) o.hoursMap[+m[1]] = { start: pad5_(m[2]), end: pad5_(m[3]) };
  });
  o.ogMap = {};
  String(o.outGrace || '').split(',').forEach(function (p) {
    const m = p.trim().match(/^(\d)\s*=\s*(\d{1,3})$/);
    if (m) o.ogMap[+m[1]] = Math.min(120, +m[2]);
  });
  return o;
}
/** إضافة صف كنص صريح حتى لا يحوّل Sheets الأوقات والتواريخ تلقائيًا */
function append_(sh, row) {
  const r = sh.getLastRow() + 1;
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500);
  sh.getRange(r, 1, 1, row.length).setNumberFormat('@').setValues([row]);
}
function pad5_(s) { return s.length === 4 ? '0' + s : s; }
/** دوام يوم محدد (حسب إعداد hours) */
function isHol_(c, ds) { return c.hol.some(function (h) { return ds >= h[0] && ds <= h[1]; }); }
function addDay_(ds) { const p = ds.split('-'); return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + 1)).toISOString().slice(0, 10); }
/** الفترة: m:YYYY-MM | t:رقم الفصل | y (العام الدراسي) */
function period_(c, spec, today) {
  spec = String(spec || '');
  if (/^\d{4}-\d{2}$/.test(spec)) spec = 'm:' + spec;
  const T = c.termList;
  if (spec.indexOf('t:') === 0 && T.length) {
    const t = T.filter(function (x) { return String(x.n) === spec.slice(2); })[0] || T[0];
    return { k: 't', v: String(t.n), from: t.from, to: t.to };
  }
  if (spec === 'y' && T.length) return { k: 'y', v: '', from: T[0].from, to: T[T.length - 1].to };
  const ym = /^m:\d{4}-\d{2}$/.test(spec) ? spec.slice(2) : today.slice(0, 7);
  const p = ym.split('-'), last = new Date(+p[0], +p[1], 0).getDate();
  return { k: 'm', v: ym, from: ym + '-01', to: ym + '-' + ('0' + last).slice(-2) };
}
function hours_(c, dateStr) {
  const h = c.hoursMap[dow_(dateStr)] || { start: c.start, end: c.end };
  return { start: h.start, end: h.end, og: (c.ogMap && c.ogMap[dow_(dateStr)]) || 0 };
}
function dStr_(dt) { return Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'); }
function tStr_(dt) { return Utilities.formatDate(dt, TZ, 'HH:mm:ss'); }
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function mins_(s) { const p = String(s).split(':'); return (+p[0]) * 60 + (+p[1] || 0) + (+p[2] || 0) / 60; }
function isTime_(s) { return /^([01]\d|2[0-3]):[0-5]\d$/.test(String(s)); }
function uid_() { return Utilities.getUuid().slice(0, 8); }
function clean_(s, n) { return String(s || '').replace(/[<>]/g, '').trim().slice(0, n || 300); }
function dow_(dateStr) { const p = dateStr.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]).getDay(); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function me_() {
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!email) throw E('تعذّر التعرف على حسابك. ادخل بحساب المدرسة.', 'Could not identify your account. Sign in with your school account.');
  const c = cfg_();
  if (c.domain && !email.endsWith('@' + c.domain)) throw E('هذا النظام لحسابات المدرسة فقط.', 'This system is for school accounts only.');
  const data = rows_(SH.STAFF).data;
  const i = data.findIndex(function (r) { return r[0].trim().toLowerCase() === email; });
  if (i < 0) throw E('حسابك (' + email + ') غير مسجّل في النظام. تواصل مع الإدارة.', 'Your account (' + email + ') is not registered. Please contact the administration.');
  const r = data[i];
  if (r[6] === 'لا') throw E('حسابك موقوف في النظام. تواصل مع الإدارة.', 'Your account is deactivated. Please contact the administration.');
  return { email: email, name: r[1], section: r[2], role: r[3] || ROLES.T, approver: (r[4] || '').trim().toLowerCase(), deviceId: r[5], row: i + 2 };
}
function staff_() {
  return rows_(SH.STAFF).data.filter(function (r) { return r[0] && r[6] !== 'لا'; }).map(function (r) {
    return { email: r[0].trim().toLowerCase(), name: r[1], section: r[2], role: r[3] || ROLES.T, approver: (r[4] || '').trim().toLowerCase(), deviceId: r[5] };
  });
}
function logObj_(r) { return { id: r[0], date: r[1], email: r[2], name: r[3], type: r[4], time: r[5], status: r[6], minutes: r[7], ip: r[8], net: r[9], device: r[10], note: r[11], lat: r[12] || '', lng: r[13] || '', acc: r[14] || '', dist: r[15] || '', loc: r[16] || '' }; }
/* ===================== الموقع الجغرافي ===================== */
const LOC = { IN: 'داخل المدرسة', OUT: 'خارج المدرسة', WEAK: 'دقة ضعيفة', NOSCHOOL: 'موقع المدرسة غير محدد', NONE: 'بلا موقع' };
function distM_(a1, o1, a2, o2) {
  const R = 6371000, r = Math.PI / 180;
  const dA = (a2 - a1) * r, dO = (o2 - o1) * r;
  const h = Math.sin(dA / 2) * Math.sin(dA / 2) + Math.cos(a1 * r) * Math.cos(a2 * r) * Math.sin(dO / 2) * Math.sin(dO / 2);
  return Math.round(2 * R * Math.asin(Math.sqrt(h)));
}
function geo_(c, g) {
  const lat = g ? parseFloat(g.lat) : NaN, lng = g ? parseFloat(g.lng) : NaN, acc = g ? Math.round(parseFloat(g.acc) || 0) : 0;
  if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180 || (lat === 0 && lng === 0)) return null;
  const o = { lat: lat.toFixed(6), lng: lng.toFixed(6), acc: String(acc), dist: '', loc: LOC.NOSCHOOL };
  if (c.hasSchool) {
    const d = distM_(c.sLat, c.sLng, lat, lng);
    o.dist = String(d);
    if (d <= c.radiusN + Math.min(acc, 100)) o.loc = LOC.IN;
    else if (acc > 1000 && d <= acc) o.loc = LOC.WEAK; // الدقة لا تسمح بالحكم
    else o.loc = LOC.OUT;
  }
  return o;
}
/** يعيد حساب البعد والحالة بالإعدادات الحالية (لو حُدّد موقع المدرسة أو تغيّر النطاق لاحقًا) */
function relo_(c, l) {
  if (l.lat && l.lng) { const g = geo_(c, { lat: l.lat, lng: l.lng, acc: l.acc }); if (g) { l.dist = g.dist; l.loc = g.loc; } }
  return l;
}
function km_(m) { m = parseInt(m, 10) || 0; return m >= 1000 ? (m / 1000).toFixed(1) + ' كم' : m + ' م'; }
function ensureLogHead_(sh) {
  if (sh.getLastColumn() < LOG_HEAD.length) {
    sh.getRange(1, 1, sh.getMaxRows(), LOG_HEAD.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]).setFontWeight('bold').setBackground('#812146').setFontColor('#ffffff');
  }
}
/** يضبطه المدير وهو داخل المدرسة: يحفظ موقعه الحالي نقطةً للمدرسة */
function setSchoolLocation(g) {
  const me = me_();
  if (!isAdmin_(me)) throw E('هذه الصلاحية للإدارة فقط.', 'Administrators only.');
  const lat = parseFloat(g && g.lat), lng = parseFloat(g && g.lng), acc = Math.round(parseFloat(g && g.acc) || 0);
  if (!isFinite(lat) || !isFinite(lng)) throw E('تعذّر قراءة الموقع.', 'Could not read the location.');
  if (acc > 150) throw E('دقة الموقع ضعيفة (' + acc + ' م). اقترب من نافذة أو ساحة مفتوحة وأعد المحاولة.', 'Location accuracy is low (' + acc + ' m). Move near a window or open area and try again.');
  cfg_(); // يضمن وجود صفوف الإعدادات
  const R = rows_(SH.SET);
  const set = function (k, v) { const i = R.data.findIndex(function (r) { return r[0] === k; }); if (i > -1) R.sh.getRange(i + 2, 2).setNumberFormat('@').setValue(v); };
  set('schoolLat', lat.toFixed(6)); set('schoolLng', lng.toFixed(6));
  return { lat: lat.toFixed(6), lng: lng.toFixed(6), acc: acc };
}
function permObj_(r) { return { id: r[0], created: r[1], email: r[2], name: r[3], date: r[4], type: r[5], from: r[6], to: r[7], reason: r[8], status: r[9], approver: r[10], decidedBy: r[11], decidedAt: r[12], comment: r[13] }; }
function logs_(f) { return rows_(SH.LOG).data.map(logObj_).filter(f || function () { return true; }); }
function perms_(f) { return rows_(SH.PERM).data.map(permObj_).filter(f || function () { return true; }); }
function myPerms_(me) { return perms_(function (x) { return x.email === me.email; }).reverse().slice(0, 40); }
function isAdmin_(me) { return me.role === ROLES.M; }
function isApprover_(me) { return me.role === ROLES.A || me.role === ROLES.M; }
function needApprover_(me) { if (!isApprover_(me)) throw E('هذه الصفحة للمعتمِدين والإدارة فقط.', 'This page is for approvers and administrators only.'); }
/** المدير يرى الجميع، والمعتمِد فريقه فقط */
function team_(me) {
  const all = staff_().filter(function (s) { return s.role !== ROLES.G && s.role !== ROLES.M; }); // المديرون لا يظهرون في اللوحة والتقرير
  if (isAdmin_(me)) return all;
  if (me.role === ROLES.A) return all.filter(function (s) { return s.approver === me.email; });
  return [];
}

/* ===================== رمز QR المتغيّر ===================== */
function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('QR_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('QR_SECRET', s); }
  return s;
}
function tok_(win) {
  const sig = Utilities.computeHmacSha256Signature('nahda-gate-' + win, secret_());
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 14);
}
function passKey_(email) { return 'pass_' + email; }
/** ثواني صلاحية التحقق المتبقية بعد مسح الرمز */
function passLeft_(email) {
  const v = CacheService.getScriptCache().get(passKey_(email));
  if (!v) return 0;
  return Math.max(0, Math.round((+v - Date.now()) / 1000));
}

/** لشاشة البوابة: الرمز الحالي + آخر التسجيلات */
function canGate_(me) {
  if (me.role === ROLES.G || isAdmin_(me)) return true;
  return String(cfg_().gateEmails || '').toLowerCase().split(/[,;\s]+/).indexOf(String(me.email).toLowerCase()) > -1;
}
function getGateToken() {
  const me = me_();
  if (!canGate_(me)) throw E('شاشة البوابة لحساب البوابة أو الإدارة فقط.', 'The gate screen is for the gate account or administrators only.');
  const c = cfg_();
  const now = Date.now();
  const win = Math.floor(now / (c.qrSec * 1000));
  const token = tok_(win);
  const today = dStr_(new Date());
  const recent = logs_(function (l) { return l.date === today; }).slice(-6).reverse()
    .map(function (l) { return { name: l.name, type: l.type, time: l.time.slice(0, 5), status: l.status }; });
  return { token: token, url: appUrl_() + '?t=' + token, serverTime: now, windowEnd: (win + 1) * c.qrSec * 1000, qrSec: c.qrSec, recent: recent, schoolName: c.schoolName, schoolNameEn: c.schoolNameEn };
}

/** يستدعيه جوال المعلم بعد مسح الرمز */
function scan(token) {
  const me = me_();
  const c = cfg_();
  token = String(token || '').replace(/[^A-Za-z0-9_-]/g, '');
  const win = Math.floor(Date.now() / (c.qrSec * 1000));
  if (!token || (token !== tok_(win) && token !== tok_(win - 1))) {
    throw E('انتهت صلاحية الرمز. امسح الرمز الظاهر على شاشة البوابة الآن.', 'This code has expired. Scan the code currently shown on the gate screen.');
  }
  const until = Date.now() + c.passMin * 60 * 1000;
  CacheService.getScriptCache().put(passKey_(me.email), String(until), c.passMin * 60 + 5);
  return { ok: true, seconds: c.passMin * 60 };
}

/* ===================== بيانات البداية ===================== */
function getInitData() {
  const me = me_();
  const c = cfg_();
  const now = new Date();
  const today = dStr_(now);
  const ym = today.slice(0, 7);
  const mine = logs_(function (l) { return l.email === me.email && l.date.slice(0, 7) === ym; });
  return {
    me: { email: me.email, name: me.name, section: me.section, role: me.role, hasDevice: !!me.deviceId, canGate: canGate_(me) },
    cfg: { schoolName: c.schoolName, schoolNameEn: c.schoolNameEn, start: hours_(c, today).start, end: hours_(c, today).end, outGrace: hours_(c, today).og, grace: c.graceN, ipOn: c.ipOn, qrOn: c.qrOn, passMin: c.passMin, geo: c.geoMode, hasSchool: c.hasSchool, workday: c.days.indexOf(dow_(today)) > -1 && !isHol_(c, today) },
    passLeft: passLeft_(me.email),
    today: today,
    serverTime: now.getTime(),
    todayLog: mine.filter(function (l) { return l.date === today; }),
    monthLog: mine,
    myPerms: myPerms_(me),
    pending: isApprover_(me) ? pendingFor_(me).length : 0
  };
}

/* ===================== التسجيل ===================== */
function record(type, ip, deviceId, note, geo) {
  return withLock_(function () {
    const me = me_();
    const c = cfg_();
    if ([TYPES.IN, TYPES.OUT, TYPES.EXIT, TYPES.BACK].indexOf(type) < 0) throw E('نوع تسجيل غير صحيح.', 'Invalid record type.');
    ip = clean_(ip, 60);
    deviceId = clean_(deviceId, 60);

    if (c.qrOn && !passLeft_(me.email)) throw E('امسح رمز QR الظاهر على شاشة البوابة أولًا، ثم سجّل خلال ' + c.passMin + ' دقائق.', 'Scan the QR code on the gate screen first, then record within ' + c.passMin + ' minutes.');
    let net = c.qrOn ? 'QR' : 'غير مفعّل';
    if (c.ipOn) {
      if (!ip || c.ips.indexOf(ip) < 0) throw E('يجب أن تكون متصلًا بشبكة المدرسة (Wi-Fi) للتسجيل.', 'You must be connected to the school Wi-Fi to record.');
      net = c.qrOn ? 'QR + شبكة المدرسة' : 'شبكة المدرسة';
    }

    const gp = c.geoMode === 'off' ? null : geo_(c, geo);
    if (c.geoMode === 'req' && !gp) throw E('فعّل خدمة الموقع (GPS) في جوالك واسمح للمتصفح بالوصول إلى الموقع، ثم أعد المحاولة.', 'Turn on location (GPS) on your phone and allow the browser to access it, then try again.');
    let device = 'مطابق';
    if (!me.deviceId) {
      if (deviceId) { sheet_(SH.STAFF).getRange(me.row, 6).setValue(deviceId); device = 'تم ربط الجهاز'; }
      else device = 'غير معروف';
    } else if (me.deviceId !== deviceId) device = 'جهاز مختلف';

    const now = new Date();
    const today = dStr_(now);
    const time = tStr_(now);
    const hh = hours_(c, today); c.start = hh.start; c.end = hh.end; c.og = hh.og;
    const t = mins_(time);
    const todays = logs_(function (l) { return l.email === me.email && l.date === today; });
    const has = function (tp) { return todays.some(function (l) { return l.type === tp; }); };
    const exits = todays.filter(function (l) { return l.type === TYPES.EXIT; }).length;
    const backs = todays.filter(function (l) { return l.type === TYPES.BACK; }).length;
    const openExit = exits > backs;
    const okPerm = function (pt) { return perms_(function (p) { return p.email === me.email && p.date === today && p.type === pt && p.status === PST.OK; }); };
    let status = '', minutes = '';
    const notes = [];
    if (c.days.indexOf(dow_(today)) < 0) notes.push('خارج أيام العمل');

    if (type === TYPES.IN) {
      if (has(TYPES.IN)) throw E('سجّلت حضورك اليوم مسبقًا.', 'You have already checked in today.');
      if (t < mins_(c.earliest)) throw E('لا يمكن تسجيل الحضور قبل ' + c.earliest + '.', 'Check-in is not allowed before ' + c.earliest + '.');
      if (t <= mins_(c.start) + c.graceN) status = 'في الوقت';
      else {
        minutes = Math.round(t - mins_(c.start));
        const p = okPerm(PTYPES.LATE)[0];
        if (p && t <= mins_(p.to) + c.graceN) status = 'متأخر بإذن';
        else status = p ? 'متأخر (تجاوز الإذن)' : 'متأخر';
      }
    } else if (type === TYPES.OUT) {
      if (!has(TYPES.IN)) throw E('لم تسجّل حضورك اليوم، لا يمكن تسجيل الانصراف.', 'You have not checked in today, so you cannot check out.');
      if (has(TYPES.OUT)) throw E('سجّلت انصرافك اليوم مسبقًا.', 'You have already checked out today.');
      if (openExit) notes.push('انصرف أثناء خروج مؤقت');
      if (t >= mins_(c.end) - (c.og || 0)) status = 'في الوقت';
      else {
        minutes = Math.round(mins_(c.end) - t);
        const p = okPerm(PTYPES.EARLY)[0];
        status = (p && t >= mins_(p.from) - 5) ? 'انصراف مبكر بإذن' : 'انصراف مبكر';
      }
    } else if (type === TYPES.EXIT) {
      if (!has(TYPES.IN) || has(TYPES.OUT)) throw E('الخروج المؤقت يكون بعد تسجيل الحضور وقبل الانصراف.', 'A temporary exit must be after check-in and before check-out.');
      if (openExit) throw E('لديك خروج مؤقت مفتوح، سجّل العودة أولًا.', 'You have an open temporary exit. Record your return first.');
      const ps = okPerm(PTYPES.TEMP);
      if (!ps.length) throw E('لا يوجد لديك إذن خروج مؤقت مقبول لهذا اليوم.', 'You have no approved temporary-exit permission today.');
      if (exits >= ps.length) throw E('استخدمت كل أذونات الخروج المؤقت المقبولة لهذا اليوم.', 'You have used all approved temporary exits for today.');
      const p = ps[exits];
      status = (t >= mins_(p.from) - 10) ? 'خروج بإذن' : 'خروج قبل وقت الإذن';
      notes.push('الإذن ' + p.from + ' – ' + p.to);
    } else if (type === TYPES.BACK) {
      if (!openExit) throw E('لا يوجد خروج مؤقت مفتوح لتسجيل العودة.', 'There is no open temporary exit to return from.');
      const p = okPerm(PTYPES.TEMP)[exits - 1];
      if (p && t > mins_(p.to) + c.graceN) { status = 'عودة متأخرة'; minutes = Math.round(t - mins_(p.to)); }
      else status = 'عودة في الوقت';
    }

    if (note) notes.push(clean_(note, 200));
    if (device === 'جهاز مختلف') notes.push('⚠ تسجيل من جهاز غير المسجّل');
    if (gp && gp.loc === LOC.OUT) notes.push('📍 خارج المدرسة (' + km_(gp.dist) + ')');
    const lsh = sheet_(SH.LOG);
    ensureLogHead_(lsh);
    append_(lsh, [uid_(), today, me.email, me.name, type, time, status, String(minutes), ip, net, device, notes.join(' | '),
      gp ? gp.lat : '', gp ? gp.lng : '', gp ? gp.acc : '', gp ? gp.dist : '', gp ? gp.loc : LOC.NONE]);
    if (c.qrOn) CacheService.getScriptCache().remove(passKey_(me.email)); // كل تسجيل يحتاج مسحًا جديدًا
    return { ok: true, type: type, time: time, status: status, minutes: minutes, device: device, loc: gp ? gp.loc : LOC.NONE, dist: gp ? gp.dist : '', todayLog: logs_(function (l) { return l.email === me.email && l.date === today; }) };
  });
}

/* ===================== الاستئذان ===================== */
function requestPermission(p) {
  return withLock_(function () {
    const me = me_();
    const c = cfg_();
    const today = dStr_(new Date());
    const type = p && p.type;
    if ([PTYPES.LATE, PTYPES.EARLY, PTYPES.TEMP].indexOf(type) < 0) throw E('نوع الاستئذان غير صحيح.', 'Invalid permission type.');
    const date = String(p.date || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw E('التاريخ غير صحيح.', 'Invalid date.');
    if (date < today) throw E('لا يمكن طلب استئذان لتاريخ سابق.', 'You cannot request permission for a past date.');
    const hh = hours_(c, date); c.start = hh.start; c.end = hh.end;
    let from = '', to = '';
    if (type === PTYPES.LATE) { to = p.to; if (!isTime_(to)) throw E('حدّد وقت الحضور المتوقع.', 'Set the expected arrival time.'); from = c.start; }
    if (type === PTYPES.EARLY) { from = p.from; if (!isTime_(from)) throw E('حدّد وقت الانصراف.', 'Set the leaving time.'); to = c.end; }
    if (type === PTYPES.TEMP) {
      from = p.from; to = p.to;
      if (!isTime_(from) || !isTime_(to)) throw E('حدّد وقتي الخروج والعودة.', 'Set the exit and return times.');
      if (mins_(to) <= mins_(from)) throw E('وقت العودة يجب أن يكون بعد وقت الخروج.', 'Return time must be after exit time.');
    }
    const reason = clean_(p.reason, 300);
    if (reason.length < 3) throw E('اكتب سبب الاستئذان.', 'Please write the reason.');
    const dup = perms_(function (x) { return x.email === me.email && x.date === date && x.type === type && (x.status === PST.PENDING || x.status === PST.OK) && x.from === from && x.to === to; });
    if (dup.length) throw E('يوجد طلب مماثل لهذا اليوم.', 'A similar request already exists for this day.');
    append_(sheet_(SH.PERM), [uid_(), stamp_(), me.email, me.name, date, type, from, to, reason, PST.PENDING, me.approver, '', '', '']);
    notifyApprover_(me, { date: date, type: type, from: from, to: to, reason: reason });
    return myPerms_(me);
  });
}

function cancelPermission(id) {
  return withLock_(function () {
    const me = me_();
    const r = rows_(SH.PERM);
    const i = r.data.findIndex(function (x) { return x[0] === id; });
    if (i < 0) throw E('الطلب غير موجود.', 'Request not found.');
    const p = permObj_(r.data[i]);
    if (p.email !== me.email) throw E('لا يمكنك إلغاء طلب غيرك.', 'You cannot cancel someone else’s request.');
    if (p.status !== PST.PENDING) throw E('لا يمكن إلغاء طلب تمت مراجعته.', 'A reviewed request cannot be cancelled.');
    r.sh.getRange(i + 2, 10).setValue(PST.CANCEL);
    return myPerms_(me);
  });
}

function pendingFor_(me) {
  return perms_(function (p) {
    if (p.status !== PST.PENDING || p.email === me.email) return false;
    return isAdmin_(me) || p.approver === me.email;
  });
}

function getRequests() {
  const me = me_();
  needApprover_(me);
  const decided = perms_(function (p) {
    if (p.status !== PST.OK && p.status !== PST.NO) return false;
    return isAdmin_(me) || p.approver === me.email || p.decidedBy === me.email;
  }).reverse().slice(0, 30);
  return { pending: pendingFor_(me), decided: decided };
}

function decide(id, approve, comment) {
  return withLock_(function () {
    const me = me_();
    needApprover_(me);
    const r = rows_(SH.PERM);
    const i = r.data.findIndex(function (x) { return x[0] === id; });
    if (i < 0) throw E('الطلب غير موجود.', 'Request not found.');
    const p = permObj_(r.data[i]);
    if (p.email === me.email) throw E('لا يمكنك اعتماد طلبك بنفسك.', 'You cannot approve your own request.');
    if (!isAdmin_(me) && p.approver !== me.email) throw E('هذا الطلب ليس ضمن صلاحيتك.', 'This request is not assigned to you.');
    if (p.status !== PST.PENDING) throw E('تمت مراجعة هذا الطلب مسبقًا.', 'This request has already been reviewed.');
    const st = approve ? PST.OK : PST.NO;
    const cm = clean_(comment, 200);
    if (!approve && cm.length < 2) throw E('اكتب سبب الرفض.', 'Please write the reason for rejection.');
    r.sh.getRange(i + 2, 10, 1, 5).setValues([[st, p.approver, me.email, stamp_(), cm]]);
    notifyTeacher_(p, st, cm, me.name);
    return getRequests();
  });
}

/* ===================== لوحة المتابعة ===================== */
function getDashboard(date) {
  const me = me_();
  needApprover_(me);
  date = /^\d{4}-\d{2}-\d{2}$/.test(String(date)) ? date : dStr_(new Date());
  const team = team_(me);
  const emails = team.map(function (s) { return s.email; });
  const cg = cfg_();
  const L = logs_(function (l) { return l.date === date && emails.indexOf(l.email) > -1; }).map(function (l) { return relo_(cg, l); });
  const P = perms_(function (p) { return p.date === date && emails.indexOf(p.email) > -1 && (p.status === PST.OK || p.status === PST.PENDING); });
  const rows = team.map(function (s) {
    const mine = L.filter(function (l) { return l.email === s.email; });
    const g = function (tp) { return mine.filter(function (l) { return l.type === tp; }); };
    const inn = g(TYPES.IN)[0], out = g(TYPES.OUT)[0];
    return {
      name: s.name, email: s.email, section: s.section,
      inId: inn ? inn.id : '', outId: out ? out.id : '',
      inTime: inn ? inn.time.slice(0, 5) : '', inStatus: inn ? inn.status : '', inMin: inn ? inn.minutes : '',
      outTime: out ? out.time.slice(0, 5) : '', outStatus: out ? out.status : '', outMin: out ? out.minutes : '',
      inLoc: inn ? inn.loc : '', inDist: inn ? inn.dist : '', outLoc: out ? out.loc : '', outDist: out ? out.dist : '',
      exits: g(TYPES.EXIT).map(function (e, k) { const b = g(TYPES.BACK)[k]; return { out: e.time.slice(0, 5), back: b ? b.time.slice(0, 5) : '', late: !!(b && b.status === 'عودة متأخرة') }; }),
      flag: mine.some(function (l) { return l.device === 'جهاز مختلف'; }),
      far: mine.some(function (l) { return l.loc === LOC.OUT; }),
      perms: P.filter(function (p) { return p.email === s.email; }).map(function (p) { return { type: p.type, status: p.status }; })
    };
  });
  const cnt = {
    total: rows.length,
    present: rows.filter(function (r) { return r.inTime; }).length,
    late: rows.filter(function (r) { return r.inStatus === 'متأخر' || r.inStatus === 'متأخر (تجاوز الإذن)'; }).length,
    early: rows.filter(function (r) { return r.outStatus === 'انصراف مبكر'; }).length,
    out: rows.filter(function (r) { return r.outTime; }).length,
    far: rows.filter(function (r) { return r.far; }).length
  };
  cnt.absent = cnt.total - cnt.present;
  return { date: date, rows: rows, cnt: cnt, canEdit: canEdit_(me), workday: (function (c) { return c.days.indexOf(dow_(date)) > -1 && !isHol_(c, date); })(cfg_()) };
}

/* ===================== التعديل الإداري | Admin edits ===================== */
function canEdit_(me) {
  return String(cfg_().editorEmails || '').toLowerCase().split(/[,;\s]+/).indexOf(String(me.email).toLowerCase()) > -1;
}
function needEditor_(me) { if (!canEdit_(me)) throw E('تعديل السجلات مسموح لصاحب الصلاحية فقط.', 'Only the authorised editor can change records.'); }
/** يحسب حالة الحضور/الانصراف لوقت معيّن في تاريخ معيّن (بالدوام والأذونات المقبولة) */
function statusFor_(c, email, date, type, time) {
  const hh = hours_(c, date), t = mins_(time);
  const okPerm = function (pt) { return perms_(function (p) { return p.email === email && p.date === date && p.type === pt && p.status === PST.OK; })[0]; };
  if (type === TYPES.IN) {
    if (t <= mins_(hh.start) + c.graceN) return { status: 'في الوقت', minutes: '' };
    const m = Math.round(t - mins_(hh.start)), p = okPerm(PTYPES.LATE);
    if (p && t <= mins_(p.to) + c.graceN) return { status: 'متأخر بإذن', minutes: String(m) };
    return { status: p ? 'متأخر (تجاوز الإذن)' : 'متأخر', minutes: String(m) };
  }
  if (t >= mins_(hh.end) - (hh.og || 0)) return { status: 'في الوقت', minutes: '' };
  const m2 = Math.round(mins_(hh.end) - t), p2 = okPerm(PTYPES.EARLY);
  return { status: (p2 && t >= mins_(p2.from) - 5) ? 'انصراف مبكر بإذن' : 'انصراف مبكر', minutes: String(m2) };
}
/** إضافة أو تعديل حضور/انصراف معلم في يوم محدد */
const MOVE = 'انتقال للمبنى الآخر';
function adminSetLog(email, date, type, time, move, noDash) {
  return withLock_(function () {
    const me = me_(); needEditor_(me);
    email = String(email || '').trim().toLowerCase();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) throw E('تاريخ غير صحيح.', 'Invalid date.');
    if (type !== TYPES.IN && type !== TYPES.OUT) throw E('نوع غير صحيح.', 'Invalid type.');
    if (!isTime_(time)) throw E('اكتب الوقت بصيغة صحيحة.', 'Enter a valid time.');
    time = time.length === 5 ? time + ':00' : time;
    const s = staff_().filter(function (x) { return x.email === email; })[0];
    if (!s) throw E('الموظف غير موجود.', 'Staff member not found.');
    const c = cfg_(), st = (move && type === TYPES.OUT) ? { status: MOVE, minutes: '' } : statusFor_(c, email, date, type, time);
    const R = rows_(SH.LOG);
    const others = R.data.filter(function (r) { return r[2] === email && r[1] === date; }).map(logObj_);
    const inn = others.filter(function (l) { return l.type === TYPES.IN; })[0], out = others.filter(function (l) { return l.type === TYPES.OUT; })[0];
    if (type === TYPES.OUT && inn && mins_(time) < mins_(inn.time)) throw E('وقت الانصراف قبل وقت الحضور.', 'Check-out is earlier than check-in.');
    if (type === TYPES.IN && out && mins_(time) > mins_(out.time)) throw E('وقت الحضور بعد وقت الانصراف.', 'Check-in is later than check-out.');
    const stamp = tStr_(new Date()).slice(0, 5) + ' ' + dStr_(new Date());
    const i = R.data.findIndex(function (r) { return r[2] === email && r[1] === date && r[4] === type; });
    if (i > -1) {
      const old = R.data[i];
      const note = (old[11] ? old[11] + ' | ' : '') + (st.status === MOVE ? '🏢 انتقال للمبنى الآخر' : '✎ عُدّل من ' + String(old[5]).slice(0, 5)) + ' بواسطة ' + me.name + ' (' + stamp + ')';
      R.sh.getRange(i + 2, 6, 1, 3).setNumberFormat('@').setValues([[time, st.status, st.minutes]]);
      R.sh.getRange(i + 2, 12).setNumberFormat('@').setValue(note);
    } else {
      const sh = R.sh; ensureLogHead_(sh);
      append_(sh, [uid_(), date, email, s.name, type, time, st.status, st.minutes, '', 'إداري', '', (st.status === MOVE ? '🏢 انتقال للمبنى الآخر' : '✎ أُضيف') + ' بواسطة ' + me.name + ' (' + stamp + ')', '', '', '', '', '']);
    }
    return noDash ? true : getDashboard(date);
  });
}
/** انتقال جميع الحاضرين إلى المبنى الآخر في يوم محدد (لمن لم ينصرف أو انصرف مبكرًا) */
function adminMoveAll(date, time) {
  const me = me_(); needEditor_(me);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) throw E('تاريخ غير صحيح.', 'Invalid date.');
  if (!isTime_(time)) throw E('اكتب الوقت بصيغة صحيحة.', 'Enter a valid time.');
  const L = logs_(function (l) { return l.date === date; });
  team_(me).forEach(function (s) {
    const mine = L.filter(function (l) { return l.email === s.email; });
    const inn = mine.filter(function (l) { return l.type === TYPES.IN; })[0], out = mine.filter(function (l) { return l.type === TYPES.OUT; })[0];
    if (!inn) return;
    if (out && out.status !== 'انصراف مبكر' && out.status !== 'انصراف مبكر بإذن') return;
    adminSetLog(s.email, date, TYPES.OUT, out ? String(out.time).slice(0, 5) : time, true, true);
  });
  return getDashboard(date);
}
/** حذف سجل حضور/انصراف */
function adminDeleteLog(id, date) {
  return withLock_(function () {
    const me = me_(); needEditor_(me);
    const R = rows_(SH.LOG);
    const i = R.data.findIndex(function (r) { return r[0] === id; });
    if (i < 0) throw E('السجل غير موجود.', 'Record not found.');
    const l = logObj_(R.data[i]);
    if (l.type === TYPES.IN && R.data.some(function (r) { return r[2] === l.email && r[1] === l.date && r[4] === TYPES.OUT; }))
      throw E('احذف الانصراف أولًا ثم الحضور.', 'Delete the check-out first, then the check-in.');
    R.sh.deleteRow(i + 2);
    return getDashboard(date || l.date);
  });
}

function getMonthly(ym) {
  const me = me_();
  needApprover_(me);
  const c = cfg_();
  const today = dStr_(new Date());
  ym = /^\d{4}-\d{2}$/.test(String(ym)) ? ym : today.slice(0, 7);
  const p = ym.split('-');
  const last = new Date(+p[0], +p[1], 0).getDate();
  const days = [];
  for (let d = 1; d <= last; d++) {
    const ds = ym + '-' + ('0' + d).slice(-2);
    if (ds > today) break;
    if (c.launch && ds < c.launch) continue;
    if (isHol_(c, ds)) continue;
    if (c.days.indexOf(dow_(ds)) > -1) days.push(ds);
  }
  const L = logs_(function (l) { return l.date.slice(0, 7) === ym; });
  const rows = team_(me).map(function (s) {
    const m = L.filter(function (l) { return l.email === s.email; });
    const ins = m.filter(function (l) { return l.type === TYPES.IN; });
    const outs = m.filter(function (l) { return l.type === TYPES.OUT; });
    const lateU = ins.filter(function (l) { return l.status === 'متأخر' || l.status === 'متأخر (تجاوز الإذن)'; });
    const earlyU = outs.filter(function (l) { return l.status === 'انصراف مبكر'; });
    const sum = function (a) { return a.reduce(function (t, l) { return t + (parseInt(l.minutes, 10) || 0); }, 0); };
    const presentDays = ins.map(function (l) { return l.date; });
    return {
      name: s.name, section: s.section,
      present: ins.length,
      absent: days.filter(function (d) { return presentDays.indexOf(d) < 0; }).length,
      late: lateU.length, lateMin: sum(lateU),
      lateEx: ins.filter(function (l) { return l.status === 'متأخر بإذن'; }).length,
      early: earlyU.length, earlyMin: sum(earlyU),
      earlyEx: outs.filter(function (l) { return l.status === 'انصراف مبكر بإذن'; }).length,
      noOut: ins.filter(function (i) { return i.date < today && !outs.some(function (o) { return o.date === i.date; }); }).length,
      flags: m.filter(function (l) { return l.device === 'جهاز مختلف'; }).length
    };
  });
  return { ym: ym, workdays: days.length, rows: rows };
}

/** بيانات لوحة التحليلات: سجل كل معلم لكل يوم عمل في الشهر */
function getAnalytics(spec) {
  const me = me_();
  needApprover_(me);
  const c = cfg_();
  const today = dStr_(new Date());
  const per = period_(c, spec, today);
  const ym = per.k === 'm' ? per.v : per.from.slice(0, 7);
  const days = [], hours = {};
  for (let ds = per.from, guard = 0; ds <= per.to && ds <= today && guard < 400; ds = addDay_(ds), guard++) {
    if (c.launch && ds < c.launch) continue;
    if (isHol_(c, ds)) continue;
    if (c.days.indexOf(dow_(ds)) > -1) { days.push(ds); hours[ds] = hours_(c, ds); }
  }
  const inP = function (d) { return d >= per.from && d <= per.to; };
  const team = team_(me);
  const emails = team.map(function (s) { return s.email; });
  const rec = {};
  logs_(function (l) { return inP(l.date) && emails.indexOf(l.email) > -1; }).forEach(function (l) {
    relo_(c, l);
    const r = (rec[l.email] = rec[l.email] || {});
    const d = (r[l.date] = r[l.date] || {});
    const g = l.lat && l.lng ? [+l.lat, +l.lng, parseInt(l.acc, 10) || 0, parseInt(l.dist, 10) || 0, l.loc] : null;
    if (l.type === TYPES.IN) { d.i = l.time.slice(0, 5); d.is = l.status; d.im = parseInt(l.minutes, 10) || 0; if (g) d.ig = g; }
    else if (l.type === TYPES.OUT) { d.o = l.time.slice(0, 5); d.os = l.status; d.om = parseInt(l.minutes, 10) || 0; if (g) d.og = g; }
    else if (l.type === TYPES.EXIT) d.x = (d.x || 0) + 1;
  });
  const perms = perms_(function (q) { return inP(q.date) && emails.indexOf(q.email) > -1; })
    .map(function (q) { return { e: q.email, d: q.date, t: q.type, s: q.status }; });
  const school = c.hasSchool ? { lat: c.sLat, lng: c.sLng, r: c.radiusN } : null;
  return { ym: ym, period: per, terms: c.termList, launch: c.launch, school: school, geo: c.geoMode, days: days, hours: hours, staff: team.map(function (s) { return { e: s.email, n: s.name, s: s.section }; }), rec: rec, perms: perms };
}

function resetDevice(email) {
  const me = me_();
  if (!isAdmin_(me)) throw E('هذه الصلاحية للإدارة فقط.', 'Administrators only.');
  const r = rows_(SH.STAFF);
  const i = r.data.findIndex(function (x) { return x[0].trim().toLowerCase() === String(email).toLowerCase(); });
  if (i < 0) throw E('الموظف غير موجود.', 'Staff member not found.');
  r.sh.getRange(i + 2, 6).setValue('');
  return true;
}

/* ===================== البريد (ثنائي اللغة) ===================== */
function mailOn_() { const v = cfg_().emails; return v === 'نعم' || /^yes$/i.test(v); }
function appUrl_() { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } }
function mail_(to, subject, ar, en) {
  if (!to || !mailOn_()) return;
  const url = appUrl_();
  const link = url ? '<p><a href="' + url + '" style="color:#812146;font-weight:bold">افتح النظام | Open the system</a></p>' : '';
  const html = '<div style="font-family:Tahoma,Arial;font-size:14px;line-height:1.8;max-width:560px">' +
    '<div style="background:#812146;color:#fff;padding:10px 14px;font-weight:bold">أكاديمية نهضة العالمية | Nahda International Academy</div>' +
    '<div dir="rtl" style="padding:12px 14px">' + ar + '</div>' +
    '<div dir="ltr" style="padding:12px 14px;border-top:1px solid #e3d2aa">' + en + '</div>' + link + '</div>';
  try { MailApp.sendEmail({ to: to, subject: subject, htmlBody: html, name: 'Nahda Attendance | حضور نهضة' }); } catch (e) { console.warn(e); }
}
function when_(p, en) {
  if (p.type === PTYPES.LATE) return (en ? 'Expected arrival ' : 'الحضور المتوقع ') + p.to;
  if (p.type === PTYPES.EARLY) return (en ? 'Leaving at ' : 'الانصراف ') + p.from;
  return p.from + ' – ' + p.to;
}
function notifyApprover_(me, p) {
  let to = me.approver;
  if (!to) to = String(cfg_().notifyEmails || '').split(/[,;\s]+/).filter(function (e) { return /@/.test(e) && e.toLowerCase() !== me.email.toLowerCase(); }).join(',');
  if (!to) to = staff_().filter(function (s) { return s.role === ROLES.M && s.email !== me.email; }).map(function (s) { return s.email; }).join(',');
  mail_(to, 'طلب استئذان جديد | New permission request: ' + me.name,
    '<b>' + me.name + '</b> يطلب <b>' + p.type + '</b><br>التاريخ: ' + p.date + '<br>الوقت: ' + when_(p) + '<br>السبب: ' + p.reason,
    '<b>' + me.name + '</b> requests <b>' + (EN[p.type] || p.type) + '</b><br>Date: ' + p.date + '<br>Time: ' + when_(p, true) + '<br>Reason: ' + p.reason);
}
function notifyTeacher_(p, st, cm, by) {
  mail_(p.email, 'نتيجة طلب الاستئذان | Permission request: ' + (EN[st] || st),
    'طلبك (<b>' + p.type + '</b> بتاريخ ' + p.date + ') <b>' + st + '</b> من ' + by + (cm ? '<br>التعليق: ' + cm : ''),
    'Your request (<b>' + (EN[p.type] || p.type) + '</b> on ' + p.date + ') was <b>' + (EN[st] || st) + '</b> by ' + by + (cm ? '<br>Comment: ' + cm : ''));
}
