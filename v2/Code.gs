/**
 * تسجيل المجاميع العملية — النسخة الثانية
 * يُلصق في Apps Script المفتوح من داخل Google Sheet جديد (Extensions > Apps Script).
 */
const CAPACITY = 35;                       // عدد الطلاب في كل كروب
const GROUPS = { A: ['A1', 'A2', 'A3'], B: ['B1', 'B2', 'B3'] };
const SHEET_NAME = 'التسجيل';
const SHEET_ID = '';                       // رقم الـ Sheet إذا كان المشروع مستقلاً
function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
const CACHE_KEY = 'counts';
const SETTINGS_SHEET = 'الإعدادات';        // فيه كلمة سر صفحة الإدارة

function settings_() {
  const p = PropertiesService.getScriptProperties();
  return { open: p.getProperty('open') !== '0', openAt: p.getProperty('openAt') || '', closeAt: p.getProperty('closeAt') || '' };
}

function state_(s) {
  const now = Date.now();
  if (!s.open) return 'stopped';
  if (s.openAt && now < Date.parse(s.openAt)) return 'soon';
  if (s.closeAt && now >= Date.parse(s.closeAt)) return 'ended';
  return 'open';
}

function closedMsg_(state) {
  return { stopped: 'التسجيل متوقف حالياً.', soon: 'التسجيل لم يبدأ بعد.', ended: 'انتهى وقت التسجيل.' }[state];
}

function publicData_(counts) {
  const s = settings_();
  return { counts: counts, capacity: CAPACITY, state: state_(s), openAt: s.openAt, closeAt: s.closeAt };
}

function allGroups_() { return [].concat(GROUPS.A, GROUPS.B); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// تنظيف الاسم: حذف الرموز المخفية والمسافات الزائدة
function clean_(s) {
  return String(s || '')
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

// توحيد الحروف حتى لا يتكرر الاسم بكتابة مختلفة
function normalize_(s) {
  return clean_(s)
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآٱ]/g, 'ا')
    .replace(/[ىیئ]/g, 'ي')
    .replace(/[ةہھە]/g, 'ه')
    .replace(/ک/g, 'ك')
    .replace(/ؤ/g, 'و')
    .toLowerCase();
}

// أجزاء الاسم مع دمج المركّب (عبد الله، أبو الحسن، صلاح الدين) كاسم واحد
function parts_(s) {
  const w = normalize_(s).split(' ').filter(String);
  const out = [];
  for (let i = 0; i < w.length; i++) {
    let p = w[i];
    while (/^(عبد|ابو|ال)$/.test(p) && i + 1 < w.length) p += w[++i];
    if (/^(الدين|الله)$/.test(p) && out.length) out[out.length - 1] += p;
    else out.push(p);
  }
  return out;
}

// مفتاح الطالب = أول أربعة أسماء (إضافة اللقب لا تنشئ تسجيلاً ثانياً)
function key_(s) { return parts_(s).slice(0, 4).join('|'); }

function validateName_(name) {
  if (name.length > 80) return 'الاسم طويل جداً.';
  if (!/^[\u0621-\u065F\u0670-\u06D3\u06D5A-Za-z ]+$/.test(name))
    return 'اكتب الاسم بالحروف فقط، بدون أرقام أو رموز.';
  const p = parts_(name);
  if (p.length < 4 || p.some(x => x.length < 2)) return 'يرجى كتابة الاسم الرباعي كاملاً.';
  return '';
}

function sheet_(create) {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh && create) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['وقت التسجيل', 'الاسم الرباعي', 'الكروب', 'رقم الطلب']);
    sh.setRightToLeft(true);
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(sh) {
  const last = sh ? sh.getLastRow() : 0;
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 4).getValues().map(r => ({
    at: r[0] instanceof Date ? r[0].getTime() : 0, name: String(r[1]), group: String(r[2]).trim().toUpperCase(), rid: String(r[3] || '')
  }));
}

function count_(rows) {
  const counts = {};
  allGroups_().forEach(g => counts[g] = 0);
  rows.forEach(r => { if (r.name.trim() && counts[r.group] !== undefined) counts[r.group]++; });
  return counts;
}

function getCounts_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(CACHE_KEY);
  if (hit) return JSON.parse(hit);
  const res = publicData_(count_(rows_(sheet_(false))));
  cache.put(CACHE_KEY, JSON.stringify(res), 5);
  return res;
}

function register_(d) {
  const name = clean_(d.name), confirmName = clean_(d.confirmName), group = String(d.group || '');
  const rid = String(d.rid || '').replace(/[^a-z0-9]/g, '').slice(0, 40);
  const bad = validateName_(name);
  if (bad) return { ok: false, msg: bad };
  if (normalize_(name) !== normalize_(confirmName)) return { ok: false, msg: 'الاسم غير مطابق لإعادة الكتابة.' };
  if (allGroups_().indexOf(group) < 0) return { ok: false, msg: 'الكروب غير صحيح.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { ok: false, busy: true, msg: 'الخادم مزدحم، حاول مرة أخرى.' };
  try {
    const sh = sheet_(true);
    const rows = rows_(sh);
    const counts = count_(rows);
    const key = key_(name);
    const dup = rows.filter(r => r.name.trim() && key_(r.name) === key)[0];
    // نفس الطلب أعيد إرساله لأن الرد ضاع: نعتبره ناجحاً
    if (dup && rid && dup.rid === 'r' + rid) return { ok: true, group: dup.group, counts: counts };
    if (dup) return { ok: false, dup: true, group: dup.group, counts: counts,
      msg: 'هذا الاسم مسجَّل مسبقاً في الكروب ' + dup.group + '.' };
    const state = state_(settings_());
    if (state !== 'open') return { ok: false, closed: true, msg: closedMsg_(state) };
    if (counts[group] >= CAPACITY)
      return { ok: false, full: true, counts: counts, msg: 'امتلأ الكروب ' + group + '، اختر كروباً آخر.' };

    sh.appendRow([new Date(), name, group, rid ? 'r' + rid : '']);
    SpreadsheetApp.flush();   // تثبيت الصف قبل فك القفل حتى لا يتجاوز العدد 35
    counts[group]++;
    CacheService.getScriptCache().put(CACHE_KEY, JSON.stringify(publicData_(counts)), 5);
    return { ok: true, group: group, counts: counts };
  } finally {
    lock.releaseLock();
  }
}

function password_() {
  const sh = ss_().getSheetByName(SETTINGS_SHEET);
  return sh ? String(sh.getRange(1, 2).getValue()).trim() : '';
}

function adminData_(sh) {
  const rows = rows_(sh), s = settings_();
  const students = rows.map((r, i) => ({ row: i + 2, name: r.name, group: r.group, at: r.at,
    k3: parts_(r.name).slice(0, 3).join('|') })).filter(x => x.name.trim());
  return { ok: true, students: students, counts: count_(rows), capacity: CAPACITY, groups: GROUPS,
    open: s.open, openAt: s.openAt, closeAt: s.closeAt, state: state_(s) };
}

function admin_(d) {
  const pass = password_();
  if (pass.length < 8 || String(d.pass || '') !== pass) {
    Utilities.sleep(1500);   // إبطاء محاولات التخمين
    return { ok: false, auth: true, msg: 'كلمة السر غير صحيحة.' };
  }
  if (d.op === 'list') return adminData_(sheet_(true));   // قراءة فقط: بدون قفل حتى لا يتأخر تسجيل الطلبة
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { ok: false, msg: 'الخادم مزدحم، حاول مرة أخرى.' };
  try {
    const sh = sheet_(true);
    if (d.op === 'settings') {
      const openAt = String(d.openAt || ''), closeAt = String(d.closeAt || '');
      if ((openAt && isNaN(Date.parse(openAt))) || (closeAt && isNaN(Date.parse(closeAt))))
        return { ok: false, msg: 'التاريخ غير صحيح.' };
      if (openAt && closeAt && Date.parse(closeAt) <= Date.parse(openAt))
        return { ok: false, msg: 'وقت الإغلاق يجب أن يكون بعد وقت الفتح.' };
      PropertiesService.getScriptProperties().setProperties({ open: d.open ? '1' : '0', openAt: openAt, closeAt: closeAt });
    } else if (d.op === 'move' || d.op === 'delete') {
      const rows = rows_(sh), r = rows[d.row - 2];
      // تأكد أن الصف لم يتغير منذ عرضه في الصفحة
      if (!r || r.name !== d.name || r.group !== d.from) {
        const res = adminData_(sh); res.ok = false; res.msg = 'تغيرت البيانات، حُدّثت القائمة. أعد المحاولة.';
        return res;
      }
      if (d.op === 'delete') sh.deleteRow(d.row);
      else {
        if (allGroups_().indexOf(d.to) < 0) return { ok: false, msg: 'الكروب غير صحيح.' };
        if (count_(rows)[d.to] >= CAPACITY && !d.force)
          return { ok: false, full: true, msg: 'الكروب ' + d.to + ' ممتلئ.' };
        sh.getRange(d.row, 3).setValue(d.to);
      }
    } else return { ok: false, msg: 'طلب غير معروف.' };
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove(CACHE_KEY);
    return adminData_(sh);
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_(getCounts_()); }

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    return json_(d.action === 'admin' ? admin_(d) : register_(d));
  } catch (err) {
    console.error(err);
    return json_({ ok: false, busy: true, msg: 'حدث خطأ، حاول مرة أخرى.' });
  }
}

// شغّلها مرة واحدة من المحرر: تنشئ التبويبات وكلمة سر الإدارة وتمنح الصلاحية
function setup() {
  sheet_(true);
  const ss = ss_();
  if (ss.getSheetByName(SETTINGS_SHEET)) return;
  const sh = ss.insertSheet(SETTINGS_SHEET);
  const pass = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  sh.appendRow(['كلمة سر الإدارة', 'p' + pass]);   // يمكن تغييرها من هنا (8 أحرف على الأقل)
}
