/* واجهة برنامج الأرشفة الإلكترونية — كود JavaScript المستخرج من Index.html (للقراءة والنسخ الاحتياطي) */
/* إنذار الأخطاء: إذا حدث خطأ في كود البرنامج يظهر شريط أحمر يوضح السبب بدل أن تتوقف الأزرار بصمت */
window.addEventListener('error', function (e) {
  if (!e.message || /^Script error/.test(e.message)) return;
  var b = document.getElementById('errBar');
  if (!b) { b = document.createElement('div'); b.id = 'errBar';
    b.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:9999;background:#dc2626;color:#fff;padding:10px 16px;font:16px Times New Roman;direction:rtl';
    (document.body || document.documentElement).appendChild(b); }
  b.textContent = '⚠️ خطأ في البرنامج: ' + e.message + (e.lineno ? ' (سطر ' + e.lineno + ')' : '') + ' — صوّري هذه الرسالة وأرسليها.';
});
/* إذا لم يكتمل كود البرنامج (مثلاً ملف Index.html انلصق ناقصاً) نُظهر تنبيهاً واضحاً */
window.addEventListener('load', function () {
  if (window.__appReady) return;
  var b = document.createElement('div'); b.id = 'loadBar';
  b.style.cssText = 'position:fixed;top:0;left:0;right:0;z-index:9999;background:#dc2626;color:#fff;padding:12px 16px;font:17px Times New Roman;direction:rtl';
  b.textContent = '⚠️ البرنامج لم يكتمل تحميله: إما أن ملف Index.html في المحرر ناقص، أو فيه خطأ. صوّري هذه الشاشة مع نافذة Console (كليك يمين ← Inspect ← Console) وأرسليها.';
  document.body.appendChild(b);
});
/* ===================== الحالة ===================== */
const S = { scanIds: [], main: [], att: [], category: '', ocrText: '', ocrFor: null, touched: {}, init: null, pickTarget: 'auto' };
const CAT_COLORS = ['#2563eb', '#f97316', '#16a34a', '#7c3aed', '#db2777'];
const $ = id => document.getElementById(id);
let uid = 0;
S.books = [{ id: 0, main: S.main, att: S.att, snap: null, token: null }]; S.cur = 0;

if (window.pdfjsLib) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = 'https:' + '/' + '/cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

/* ===================== طريقة الاتصال بالبرنامج =====================
 * ١. داخل Apps Script (رابط script.google.com): عبر google.script.run.
 * ٢. من الرابط المستقل (GitHub Pages): عبر طلبات POST إلى رابط الـ Web App أدناه.
 *    (لازم النشر يكون «Who has access: Anyone» حتى يقبل الطلبات من GitHub)
 * ٣. وضع المعاينة (بيانات تجريبية): فقط إذا انفتح الملف من الحاسبة مباشرة (file:).
 * ملاحظة: لا نكتب «//» داخل النصوص بهذا الملف (Apps Script يكسرها)، لهذا الرابط مقسّم.
 */
const WEB_APP_URL = 'https:' + '/' + '/' + 'script.google.com/macros/s/AKfycbzSyjCcXBfOCjhuarncQ3dRm_rHTaGVfS9uu_WIegRDrd7PgeFrFdR3-UVXNKS27VOW-g/exec';
const IN_GAS = typeof google !== 'undefined' && !!google.script && !!google.script.run;
const DEMO = !IN_GAS && location.protocol === 'file:';
const USE_API = !IN_GAS && !DEMO;
// بيانات المعاينة فقط (وضع التجربة خارج Google)
const DEMO_DEPTS = [
  { name: "قسم المشاريع", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم التخطيط والمتابعة", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم هندسة الإنتاج", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم الشؤون الإدارية والموارد البشرية", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم الشؤون القانونية", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم التدقيق والرقابة الداخلية", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم الشؤون المالية", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم الشؤون التجارية", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم الصيانة", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم إدارة الجودة", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم تقنية المعلومات", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم البحث والتطوير", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم المختبرات والفحص الهندسي", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم البيئة والسلامة المهنية", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم المصاعد", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "المدرسة العراقية للحام", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم العلاقات والإعلام", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم المحولات", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "قسم الاستثمار", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "مكتب المدير العام", total: 0, incoming: 0, outgoing: 0, other: 0 },
  { name: "معاون المدير العام", total: 0, incoming: 0, outgoing: 0, other: 0 }];
const DEMO_AUTH = { set: false, dept: '', user: '', pw: '' };
const DEMO_GEM = { on: false, hasKey: false, keyHint: '', model: '' };
const DEMO_DATA = {
  getInitData: tok => ({ authSet: DEMO_AUTH.set, deptName: DEMO_AUTH.dept, appUser: DEMO_AUTH.user, session: tok === 'demo' ? { dept: DEMO_AUTH.dept } : null, deptNames: DEMO_DEPTS.map(d => d.name), deptHasPw: DEMO_DEPTS.map(d => d.name), adminSet: true, storage: { used: 3e9, limit: 15e9 }, categories: ['كتب رسمية', 'أوامر إدارية', 'مذكرات داخلية', 'إضبارات العقود', 'أخرى'],
    departments: DEMO_DEPTS.map(d => d.name), dbUrl: '#', folderUrl: '#', demo: true, gemini: DEMO_GEM,
    settings: { scanMode: 'dialog', dpi: 300, color: 'color', adf: true, mergePdf: true, scanFolder: '', scanner: '' } }),
  getDepartmentStats: () => DEMO_DEPTS,
  getScanInbox: () => ({ url: '#', files: [{ id: 's1', name: 'Scan_20261208_093512.pdf', size: 845000, t: 2, date: '2026/12/08 09:35' }, { id: 's2', name: 'Scan_20261208_091044.pdf', size: 512000, t: 1, date: '2026/12/08 09:10' }] }),
  getScanFile: id => { throw new Error('في وضع المعاينة لا يوجد سكانر'); },
  readBook: (a, cat) => DEMO_GEM.on && DEMO_GEM.hasKey ? Object.assign(DEMO_DATA.ocrImage(), { engine: 'gemini', model: 'gemini-flash' }) : { needOcr: true, notice: '' },
  getGeminiStatus: () => DEMO_GEM,
  saveGeminiSettings: o => { if (o.key) { DEMO_GEM.hasKey = true; DEMO_GEM.keyHint = '••••••' + o.key.slice(-4); } if (o.removeKey) { DEMO_GEM.hasKey = false; DEMO_GEM.on = false; } if (typeof o.on === 'boolean') DEMO_GEM.on = o.on; return DEMO_GEM; },
  testGemini: () => { if (!DEMO_GEM.hasKey) throw new Error('لم يُحفظ مفتاح Gemini بعد'); return { ok: true, model: 'gemini-flash (تجريبي)' }; },
  setupAccount: (d, u, pw) => { Object.assign(DEMO_AUTH, { set: true, dept: d, user: u, pw: pw }); return { token: 'demo', dept: d, user: u }; },
  appLogin: (u, pw) => { if (u !== DEMO_AUTH.user || pw !== DEMO_AUTH.pw) throw new Error('اسم المستخدم أو كلمة المرور غلط'); return { token: 'demo', dept: DEMO_AUTH.dept, user: u }; },
  saveAccount: (t, d, u, pw) => { const first = !DEMO_AUTH.set; Object.assign(DEMO_AUTH, { set: true, dept: d, user: u }); if (pw) DEMO_AUTH.pw = pw; return { dept: d, user: u, token: first ? 'demo' : '' }; },
  logout: () => true,
  addDepartment: (t, n) => { DEMO_DEPTS.push({ name: n, total: 0, incoming: 0, outgoing: 0, other: 0 }); return DEMO_DEPTS; },
  renameDepartment: (t, o, n) => { DEMO_DEPTS.find(d => d.name === o).name = n; return DEMO_DEPTS; },
  deleteDepartment: (t, n) => { const d = DEMO_DEPTS.find(x => x.name === n); if (d.total) throw new Error('لا يمكن حذف قسم فيه ' + d.total + ' كتاب'); DEMO_DEPTS.splice(DEMO_DEPTS.indexOf(d), 1); return DEMO_DEPTS; },
  saveSettings: s => s,
  getBanner: () => '',
  deleteRecord: () => true,
  saveDeptName: n => n.trim(),
  getBackupInfo: () => ({ books: 14, attachments: 9, sizeBytes: 23500000, departments: DEMO_DEPTS.length, autoWeekly: false,
    backups: [{ id: 'x', name: 'نسخة احتياطية 2026-12-01 02-00 (أسبوعية تلقائية)', date: '2026/12/01 02:00', url: '#' }] }),
  createBackup: () => ({ name: 'نسخة احتياطية (تجريبية)', url: '#', xlsxUrl: '#' }),
  restoreBackup: () => DEMO_DATA.getBackupInfo(),
  setAutoBackup: on => on,
  ocrRotated: () => ({ text: '', fields: {}, score: 0 }),
  ocrImage: () => ({ text: '(وضع المعاينة: القراءة الحقيقية تعمل بعد النشر على Google Apps Script)',
    fields: { bookType: 'صادر', number: 'ق/1234', date: '2025/01/15', title: 'مثال: تمديد مدة العقد', sender: 'الشركة العامة للفحص والتأهيل الهندسي', recipient: 'قسم العقود', subject: 'هذه بيانات تجريبية لعرض الواجهة فقط.' } }),
  saveRecord: () => { throw new Error('الحفظ يعمل فقط بعد نشر التطبيق على Google Apps Script (Deploy ← Web app)'); },
  searchRecords: () => []
};
function run(fn, ...args) {
  if (DEMO) return new Promise((res, rej) => setTimeout(() => { try { res(DEMO_DATA[fn](...args)); } catch (e) { rej(e); } }, 400));
  const tok = lsGet('sessTok') || '';
  const p = USE_API ? apiFetch(fn, tok, args) : new Promise((res, rej) =>
    google.script.run.withSuccessHandler(res).withFailureHandler(e => rej(e && e.message ? e : new Error(String(e)))).api(fn, tok, args));
  return p.catch(e => {
    // انتهى الدخول (مثلاً الساعة 2 الظهر): نرجع لشاشة الدخول
    if (/انتهى الدخول/.test(e.message) && S.session && S.init && S.init.authSet && typeof applySession === 'function') { lsSet('sessTok', ''); applySession(null); goHome(); }
    throw e;
  });
}
/** الطلب من الرابط المستقل إلى Apps Script (Content-Type نصي حتى ما يحتاج المتصفح موافقة CORS مسبقة) */
async function apiFetch(fn, token, args) {
  let r;
  try {
    r = await fetch(WEB_APP_URL, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ fn: fn, token: token, args: args }) });
  } catch (e) {
    throw new Error('تعذّر الاتصال بالبرنامج على Google — تأكدي من الإنترنت، ومن إن النشر مضبوط على «Who has access: Anyone».');
  }
  if (!r.ok) throw new Error('تعذّر الاتصال بالبرنامج (' + r.status + ')');
  let d;
  try { d = await r.json(); } catch (e) { throw new Error('رد غير متوقع من Google — تأكدي إن النشر «Anyone» وإن رابط البرنامج صحيح.'); }
  if (!d || !d.ok) throw new Error((d && d.error) || 'خطأ غير معروف');
  return d.result;
}
function toast(msg, ms = 2800) { const t = $('toast'); t.textContent = msg; t.style.display = 'block'; clearTimeout(t._h); t._h = setTimeout(() => t.style.display = 'none', ms); }
function busy(on, text) { $('overlay').classList.toggle('show', on); if (text) $('overlayText').textContent = text; }
function openModal(id) { $(id).classList.add('show'); }
function closeModal(id) { $(id).classList.remove('show'); }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function showMsg(html) { $('mMsgBody').innerHTML = html; openModal('mMsg'); }

document.querySelectorAll('.modal').forEach(m => m.addEventListener('click', e => {
  if (e.target === m || e.target.hasAttribute('data-close')) m.classList.remove('show');
}));

/* ===================== تنبيه امتلاء مساحة Drive ===================== */
/* من 90% يطلع تنبيه برتقالي، ومن 98% تنبيه أحمر (يبقى لحد ما تسدّينه، ويطلع مرة وحدة بكل فتحة) */
let storageNote = null, storageLevel = 0;
function checkStorage(st) {
  if (!st || !st.limit) return;
  const pct = st.used / st.limit, lvl = pct >= 0.98 ? 2 : pct >= 0.9 ? 1 : 0;
  if (lvl <= storageLevel) return;
  storageLevel = lvl;
  if (storageNote) storageNote.remove();
  const free = Math.max(0, st.limit - st.used);
  storageNote = notify((lvl === 2 ? '🛑 <b>مساحة Google Drive ممتلئة تقريباً</b>' : '⚠️ <b>مساحة Google Drive قربت تمتلي</b>') +
    '<br>المستعمل ' + Math.round(pct * 100) + '% — الباقي <span dir="ltr">' + fmtSize(free) + '</span>' +
    '<br><small>' + (lvl === 2 ? 'الكتب الجديدة ممكن ما تنحفظ. ' : '') + 'فرّغي مساحة (احذفي ملفات غير مهمة وفرّغي سلة المهملات) أو زيدي المساحة.</small>', lvl === 2 ? 'err stor2' : 'err', 0);
}

/* ===================== الدخول (اسم المستخدم + كلمة المرور) ===================== */
S.session = null;
/** أول مرة (ما محفوظ حساب): نطلب اسم القسم واسم المستخدم وكلمة المرور. بعدها: شاشة الدخول */
function applySession(sess) {
  // ما محفوظ حساب بعد: البرنامج ينفتح مباشرة، والحساب ينحفظ من الإعدادات
  if (!sess && S.init && !S.init.authSet) sess = { dept: S.init.deptName || '', token: '' };
  S.session = sess ? { dept: sess.dept, token: lsGet('sessTok') || sess.token || '', exp: sess.exp || 0 } : null;
  if (!sess) lsSet('sessTok', '');
  $('home').classList.toggle('locked', !sess);
  $('authBox').style.display = sess ? 'none' : '';
  $('authErr').textContent = '';
  $('sideMenu').style.display = '';
  $('btnLogout').style.display = sess && S.init && S.init.authSet ? '' : 'none';
  const dn = sess ? sess.dept : ((S.init && S.init.deptName) || '');
  showDeptName(dn); $('homeDept').style.display = dn ? '' : 'none';
}
$('authBtn').onclick = async () => {
  const u = $('auUser').value.trim(), pw = $('auPw').value;
  if (!u) return $('auUser').focus();
  if (!pw) return $('auPw').focus();
  $('authBtn').disabled = true; $('authErr').textContent = '';
  try {
    const r = await run('appLogin', u, pw);
    lsSet('sessTok', r.token); S.init.deptName = r.dept; S.init.appUser = r.user;
    $('auPw').value = ''; applySession({ dept: r.dept, token: r.token, exp: r.exp });
    refreshInit();
  } catch (e) { $('authErr').textContent = '⚠️ ' + e.message; $('auPw').select(); }
  finally { $('authBtn').disabled = false; }
};
['auUser', 'auPw'].forEach(id => $(id).addEventListener('keydown', e => { if (e.key === 'Enter') $('authBtn').click(); }));
/* خروج تلقائي الساعة 2 الظهر: إذا أكو كتاب مفتوح ما انحفظ، ننتظر لحد ما ينحفظ أو ينمسح */
function autoLogoutCheck() {
  const s = S.session;
  if (!s || !s.exp || Date.now() < s.exp) return;
  if (hasPages() || SAVEQ.length || saving) return;
  const t = s.token;
  lsSet('sessTok', ''); applySession(null); goHome();
  $('authErr').textContent = '🕑 انتهى وقت الدوام — سجّلي الدخول مرة ثانية';
  if (t) run('logout', t).catch(() => {});
}
setInterval(autoLogoutCheck, 60000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) autoLogoutCheck(); });
/** بعد الدخول: نجيب باقي بيانات البرنامج (روابط الدرايف، Gemini، الإعدادات) */
async function refreshInit() {
  try {
    const g = await run('getInitData', lsGet('sessTok') || '');
    Object.assign(S.init, g);
    if (g.folderUrl) $('lnkFolder').href = g.folderUrl;
    if (g.dbUrl) $('lnkDb').href = g.dbUrl;
    S.gemini = g.gemini || S.gemini; loadSettingsForm(g.settings || {});
    if (g.storage) checkStorage(g.storage);
  } catch (e) {}
}
$('btnLogout').onclick = async () => {
  const t = S.session && S.session.token;
  lsSet('sessTok', ''); applySession(null);
  if (t) { try { await run('logout', t); } catch (e) {} }
};

/* ===================== التهيئة ===================== */
/** شعار الشركة: يجي من Code.gs، ويُحفظ بالمتصفح حتى يظهر فوراً بالمرات الجاية */
function showLogo(src) {
  if (!src) return;
  $('homeLogo').src = src; $('homeLogo').style.display = 'block';
  $('sideLogoBox').innerHTML = '<img alt="شعار الشركة">'; $('sideLogoBox').firstChild.src = src;
  $('sideLogoBox').classList.add('has-logo');
}
try { showLogo(localStorage.getItem('companyLogo')); } catch (e) {}
/** اسم القسم بالواجهة الرئيسية (إذا ما محفوظ يبقى «قسم تقنية المعلومات») */
function showDeptName(n) { $('homeDept').textContent = n || 'قسم تقنية المعلومات'; }
try { const n = localStorage.getItem('deptName'); if (n) showDeptName(n); } catch (e) {}
async function init() {
  try {
    S.init = await run('getInitData', lsGet('sessTok') || '');
  } catch (e) {
    showMsg('<h3>تعذّر الاتصال</h3><p>' + esc(e.message) + '</p>');
    return;
  }
  if (S.init.logo) { showLogo(S.init.logo); lsSet('companyLogo', S.init.logo); }
  applySession(S.init.session);
  checkStorage(S.init.storage);
  if (S.init.demo) toast('وضع المعاينة: هذه نسخة تجريبية للواجهة، الحفظ والقراءة الحقيقية تعمل بعد النشر على Google', 7000);
  if (S.init.folderUrl) $('lnkFolder').href = S.init.folderUrl;
  if (S.init.dbUrl) $('lnkDb').href = S.init.dbUrl;
  fillDeptSelects(S.init.departments || []);
  loadSettingsForm(S.init.settings || {});
  S.gemini = S.init.gemini || { on: false, hasKey: false };
  S.init.categories.forEach((c, i) => {
    const b = document.createElement('button');
    b.className = 'chip'; b.textContent = c; b.dataset.c = i % 5;
    b.onclick = () => {
      S.category = c; document.querySelectorAll('.chip').forEach(x => x.classList.toggle('sel', x === b)); updateSummary(); applyCategoryForm();
      // القراءة الذكية تختلف حسب الفئة: نعيد القراءة إذا كانت الصفحات مضافة قبل اختيار الفئة
      if (S.main[0] && S.gemini && S.gemini.on && S.gemini.hasKey && S.ocrCat !== c) runOcr();
    };
    $('cats').appendChild(b);
    $('sCat').add(new Option(c, c));
  });
}
$('dept').addEventListener('change', updateSummary);

/* ===================== التقويم (يوم/شهر/سنة) ===================== */
const AR_MONTHS = ['كانون الثاني', 'شباط', 'آذار', 'نيسان', 'أيار', 'حزيران', 'تموز', 'آب', 'أيلول', 'تشرين الأول', 'تشرين الثاني', 'كانون الأول'];
/** القيمة الداخلية «yyyy-mm-dd» والظاهر للمستخدم «dd/mm/yyyy» */
function getDateVal(id) { return $(id).dataset.iso || ''; }
/* الرقم والتاريخ يُعرضان من اليمين لليسار: علامة RLM حول كل «/» (العلامات لا تُحفظ) */
const RLM = '\u200F';
function plainNum(v) { return String(v || '').replace(/[\u200E\u200F]/g, '').trim(); }
function rtlNum(v) { return plainNum(v).replace(/\s*([\/\-\.])\s*/g, RLM + '$1' + RLM); }
/** رقم الكتاب بترتيب قراءته (الأجزاء الصغيرة أولاً والرقم الطويل آخراً) — نفس قاعدة Code.gs */
function normNum(v) {
  const s = plainNum(v).replace(/\s*([\/\-])\s*/g, '/'), parts = s.split('/');
  if (parts.length < 2 || parts.some(x => !x)) return s;
  const len = x => x.replace(/\D/g, '').length, f = parts[0], l = parts[parts.length - 1];
  return len(f) >= 4 && len(l) <= 3 && parts.every(x => len(x) <= len(f)) ? parts.reverse().join('/') : s;
}
function setDateVal(id, iso) {
  const el = $(id); iso = iso || '';
  el.dataset.iso = iso;
  el.value = iso ? rtlNum(iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4)) : '';
}
let dpEl = null;
function closePicker() { if (dpEl) { dpEl.remove(); dpEl = null; } }
function openPicker(input) {
  closePicker();
  const cur = getDateVal(input.id), today = new Date();
  let y = cur ? +cur.slice(0, 4) : today.getFullYear(), m = cur ? +cur.slice(5, 7) - 1 : today.getMonth();
  const dp = document.createElement('div'); dp.className = 'dp'; dpEl = dp;
  dp.addEventListener('click', e => e.stopPropagation());   // تغيير الشهر ما يسدّ التقويم
  const pad = n => ('0' + n).slice(-2);
  const pick = iso => { setDateVal(input.id, iso); input.dispatchEvent(new Event('change')); closePicker(); };
  const draw = () => {
    let yrs = '';
    for (let k = today.getFullYear() + 1; k >= 1950; k--) yrs += '<option' + (k === y ? ' selected' : '') + '>' + k + '</option>';
    let mons = '';
    AR_MONTHS.forEach((n, i) => { mons += '<option value="' + i + '"' + (i === m ? ' selected' : '') + '>' + n + ' (' + (i + 1) + ')</option>'; });
    const first = (new Date(y, m, 1).getDay() + 1) % 7;          // الأسبوع يبدأ بالسبت
    const days = new Date(y, m + 1, 0).getDate();
    const tIso = today.getFullYear() + '-' + pad(today.getMonth() + 1) + '-' + pad(today.getDate());
    let cells = '';
    ['س', 'ح', 'ن', 'ث', 'ر', 'خ', 'ج'].forEach(d => { cells += '<div class="wd">' + d + '</div>'; });
    for (let k = 0; k < first; k++) cells += '<div></div>';
    for (let d = 1; d <= days; d++) {
      const iso = y + '-' + pad(m + 1) + '-' + pad(d);
      cells += '<button type="button" data-iso="' + iso + '" class="' + (iso === cur ? 'sel ' : '') + (iso === tIso ? 'today' : '') + '">' + d + '</button>';
    }
    dp.innerHTML =
      '<div class="dp-head"><button type="button" data-nav="-1" title="الشهر السابق">&rsaquo;</button>' +
      '<select class="dp-m">' + mons + '</select><select class="dp-y">' + yrs + '</select>' +
      '<button type="button" data-nav="1" title="الشهر التالي">&lsaquo;</button></div>' +
      '<div class="dp-grid">' + cells + '</div>' +
      '<div class="dp-foot"><button type="button" class="dp-today">اليوم</button><button type="button" class="dp-clear">مسح</button></div>';
    dp.querySelector('.dp-m').onchange = e => { m = +e.target.value; draw(); };
    dp.querySelector('.dp-y').onchange = e => { y = +e.target.value; draw(); };
    dp.querySelectorAll('[data-nav]').forEach(b => b.onclick = () => { m += +b.dataset.nav; if (m < 0) { m = 11; y--; } if (m > 11) { m = 0; y++; } draw(); });
    dp.querySelectorAll('[data-iso]').forEach(b => b.onclick = () => pick(b.dataset.iso));
    dp.querySelector('.dp-today').onclick = () => pick(tIso);
    dp.querySelector('.dp-clear').onclick = () => pick('');
  };
  draw();
  document.body.appendChild(dp);
  const r = input.getBoundingClientRect();
  const top = r.bottom + window.scrollY + 6, below = window.innerHeight - r.bottom;
  dp.style.top = (below < 380 && r.top > 380 ? r.top + window.scrollY - dp.offsetHeight - 6 : top) + 'px';
  dp.style.left = Math.max(8, Math.min(r.left + window.scrollX, window.innerWidth - dp.offsetWidth - 8)) + 'px';
}
document.querySelectorAll('.dpick').forEach(el => el.addEventListener('click', e => { e.stopPropagation(); dpEl ? closePicker() : openPicker(el); }));
document.addEventListener('click', e => { if (dpEl && !dpEl.contains(e.target)) closePicker(); });
document.addEventListener('keydown', e => { if (e.key === 'Escape') closePicker(); });
window.addEventListener('scroll', closePicker, true);

/** «2025/9/17» → «2025-09-17» (صيغة حقل التقويم) */
function toInputDate(v) {
  const m = String(v || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}

/* ===================== السكانر ===================== */
let scanTimer = null, scanSeen = {}, scanFiles = [];
function openScanner() {
  openModal('mScan');
  loadScans(true);
  clearInterval(scanTimer);
  // تحديث تلقائي كل 4 ثوانٍ ما دامت النافذة مفتوحة (حتى تظهر المسوحات الجديدة)
  scanTimer = setInterval(() => { if (!$('mScan').classList.contains('show')) return clearInterval(scanTimer); loadScans(false); }, 4000);
}
async function loadScans(first) {
  try {
    const r = await run('getScanInbox');
    $('lnkScanInbox').href = r.url;
    const before = scanFiles.map(f => f.id).join('|'), now = r.files.map(f => f.id).join('|');
    if (!first && before === now) return;
    const checked = {}; document.querySelectorAll('#scanList input:checked').forEach(c => checked[c.value] = true);
    const isNew = f => !first && !scanSeen[f.id];
    scanFiles = r.files;
    if (!r.files.length) {
      $('scanList').innerHTML = '<div class="empty">لا توجد مسوحات بعد — اضغطي زر المسح في السكانر وانتظري ثوانٍ.<br><small>إذا لم يظهر شيء، اضغطي «طريقة ربط السكانر».</small></div>';
    } else {
      let h = '';
      r.files.forEach((f, k) => {
        const on = checked[f.id] || isNew(f) || (first && k === 0);
        h += '<label class="scanrow' + (isNew(f) ? ' new' : '') + '"><input type="checkbox" value="' + esc(f.id) + '"' + (on ? ' checked' : '') + '>' +
          '<div><div class="nm">' + (isNew(f) ? '🆕 ' : '') + esc(f.name) + '</div><small>' + esc(f.date) + ' • <span dir="ltr">' + fmtSize(f.size) + '</span></small></div></label>';
      });
      $('scanList').innerHTML = h;
    }
    r.files.forEach(f => scanSeen[f.id] = true);
  } catch (e) {
    $('scanList').innerHTML = '<div class="empty">تعذّر قراءة صندوق السكانر: ' + esc(e.message) + '</div>';
  }
}
$('btnScanRefresh').onclick = () => loadScans(false);
$('btnScanHelp').onclick = () => { const h = $('scanHelp'); h.style.display = h.style.display === 'none' ? 'block' : 'none'; };
$('btnScanAdd').onclick = async () => {
  const ids = []; document.querySelectorAll('#scanList input:checked').forEach(c => ids.push(c.value));
  if (!ids.length) return toast('اختاري مسحاً واحداً على الأقل');
  closeModal('mScan'); clearInterval(scanTimer);
  const files = [];
  // نضيفها بالترتيب من الأقدم للأحدث (حتى يبقى الكتاب قبل مرفقاته)
  const ordered = scanFiles.filter(f => ids.indexOf(f.id) >= 0).reverse();
  for (const f of ordered) {
    busy(true, 'جاري جلب ' + f.name + ' من السكانر...');
    try {
      const r = await run('getScanFile', f.id);
      const bin = atob(r.b64), u = new Uint8Array(bin.length);
      for (let k = 0; k < bin.length; k++) u[k] = bin.charCodeAt(k);
      files.push(new File([u], r.name, { type: r.mime }));
      S.scanIds.push(f.id);
    } catch (e) { toast('تعذّر جلب ' + f.name + ': ' + e.message, 5000); }
  }
  busy(false);
  if (files.length) addFilesOrdered(files);
};
/** مثل addFiles لكن بدون إعادة ترتيب الملفات حسب الاسم */
function addFilesOrdered(files) { S.keepOrder = true; return addFiles(files, 'auto'); }

/* ===================== السحب من السكانر (بنفس شاشة الأرشفة) ===================== */
const SW = { scanning: false };
function swRefreshView() {
  $('swScan').textContent = SW.scanning ? '⏳ جاري السحب...' : (hasPages() ? '➕ سحب أوراق إضافية' : '🖨️ سحب من السكانر');
  $('swScan').disabled = SW.scanning; $('btnFromScanner').disabled = SW.scanning;
  $('swSpin').style.display = SW.scanning ? 'inline-block' : 'none';
}
function swStat(t, cls) { $('swStat').innerHTML = t; $('swStat').className = 'sw-stat' + (cls ? ' ' + cls : ''); }
function lsGet(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }
function lsSet(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }
const sleep = ms => new Promise(r => setTimeout(r, ms));

/* ---- برنامج السكانر على هذه الحاسبة (scanner_agent) ---- */
const AG = { base: 'http:' + '/' + '/' + '127.0.0.1:5480', win: null, hello: null, need: 6 };
const OLD_AGENT = 'برنامج السكانر الشغّال على هاي الحاسبة نسخة قديمة. سوّي إعادة تشغيل للحاسبة (Restart) حتى تشتغل النسخة الجديدة.';
/** نتأكد إن برنامج السكانر الشغّال هو النسخة الجديدة */
async function agPing(ms) {
  const r = await agFetch('/api/ping', undefined, ms);
  if ((r.version || 0) < AG.need) throw new Error(OLD_AGENT);
  return r;
}
async function agFetch(path, body, ms) {
  const c = new AbortController(), t = setTimeout(() => c.abort(), ms || 60000);
  let r;
  try {
    r = await fetch(AG.base + path, body === undefined ? { signal: c.signal } :
      { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body), signal: c.signal });
  } catch (e) { clearTimeout(t); const x = new Error('noagent'); x.noAgent = true; throw x; }
  clearTimeout(t);
  const d = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(d.error || ('خطأ من برنامج السكانر ' + r.status));
  return d;
}
/** إذا برنامج السكانر متوقف: نشغّله من الرابط arsheefscan: (يُسجَّل عند التثبيت) */
function launchAgent() {
  const a = document.createElement('a');
  a.href = 'arsheefscan:start'; a.target = '_top'; a.style.display = 'none';
  document.body.appendChild(a); a.click(); a.remove();
}
async function agReady() {
  try { await agPing(); return true; } catch (e) { if (!e.noAgent) throw e; }
  if (lsGet('agPopup')) return false;              // هذا المتصفح يمنع الوصول المباشر: نستخدم النافذة الصغيرة
  swStat('⏳ جاري تشغيل برنامج السكانر...');
  launchAgent();
  for (let k = 0; k < 12; k++) {
    await sleep(1000);
    try { await agPing(1500); return true; } catch (e) { if (!e.noAgent) throw e; }
  }
  lsSet('agPopup', '1');
  return false;
}
function b64File(name, mime, b64) {
  const bin = atob(b64), u = new Uint8Array(bin.length);
  for (let k = 0; k < bin.length; k++) u[k] = bin.charCodeAt(k);
  return new File([u], name, { type: mime || 'application/pdf' });
}
async function swAddScan(f) {
  await addFilesOrdered([b64File(f.name, f.mime, f.b64)]);
  swStat('✓ تم السحب. إذا الأوراق بيها أكثر من كتاب، اضغطي «📄 اجعليها كتاب جديد» تحت أول صفحة من كل كتاب.', 'ok');
  swRefreshView();
}
async function scanNow() {
  if (SW.scanning) return;
  $('scanBar').style.display = 'flex';
  SW.scanning = true; swRefreshView();
  swStat('⏳ جاري السحب من السكانر...');
  try {
    if (!(await agReady())) { SW.scanning = false; swRefreshView(); openAgentWindow(); return; }
    swStat('⏳ جاري السحب من السكانر...');
    await agFetch('/api/clear', {});
    await agFetch('/api/scan', { save_dpi: 300 }, 300000);
    swStat('⏳ جاري تجهيز الصفحات...');
    const f = await agFetch('/api/finish', {}, 120000);
    SW.scanning = false;
    await swAddScan(f);
  } catch (e) {
    swStat('⚠ ' + esc(e.message), 'err');
  }
  SW.scanning = false; swRefreshView();
}
/** بديل: إذا المتصفح منع الصفحة من الوصول لبرنامج السكانر، نفتح نافذته الصغيرة وتسحب وترسل الملف وتنسد */
function openAgentWindow() {
  try { if (AG.win && !AG.win.closed) AG.win.close(); } catch (e) {}
  AG.win = window.open(AG.base + '/', 'arsheefScanner', 'width=900,height=650');
  if (!AG.win) { swStat('⚠ اضغطي «🖨️ سحب من السكانر» مرة ثانية.', 'err'); return; }
  swStat('⏳ جاري السحب من السكانر...');
  let n = 0;
  clearInterval(AG.hello);
  AG.hello = setInterval(() => {
    if (!AG.win || AG.win.closed || n++ > 40) { clearInterval(AG.hello); return; }
    try { AG.win.postMessage({ type: 'arsheef-hello', auto: true }, AG.base); } catch (e) {}
  }, 500);
}
window.addEventListener('message', e => {
  if (e.origin !== AG.base || !e.data) return;
  if (e.data.type === 'arsheef-ack') { clearInterval(AG.hello); lsSet('agPopup', '1'); }
  if (e.data.type === 'arsheef-scan' && e.data.file) {
    try { AG.win && AG.win.close(); } catch (x) {}
    $('scanBar').style.display = 'flex';
    swAddScan(e.data.file);
  }
});
$('btnFromScanner').onclick = scanNow;
$('swScan').onclick = scanNow;
$('swHelpBtn').onclick = () => showMsg('<h3>🖨️ طريقة ربط السكانر (مرة وحدة بس)</h3><ol>' +
  '<li>نصّبي <b>Python</b> من موقع python.org، وبأول شاشة أشّري على <b>Add python.exe to PATH</b>.</li>' +
  '<li>فكّي ملف <b>برنامج-السكانر.zip</b> على سطح المكتب، وبعدها لا تنقلين المجلد.</li>' +
  '<li>دبل كلك على <b>تثبيت-السكانر.bat</b>. النافذة تنسد وحدها، والبرنامج يشتغل بالخلفية ويشتغل وحده كل ما تفتحين الحاسبة.</li>' +
  '<li>اضغطي <b>من السكانر</b>. إذا المتصفح سأل «فتح برنامج السكانر؟» ← <b>فتح</b> ويا «السماح دائماً».</li>' +
  '</ol><button class="btn b-gray" data-close>حسناً</button>');

/* ===================== حقول كل فئة ===================== */
const COMPANY = 'الشركة العامة للفحص والتأهيل الهندسي';
const CAT_FORM = {
  'كتب رسمية':      { parties: true,  title: 'موضوع الكتاب' },
  'أخرى':           { parties: true,  title: 'موضوع الكتاب' },
  'أوامر إدارية':    { parties: false, title: 'موضوع الأمر الإداري (خلاصة من نص الأمر)' },
  'مذكرات داخلية':   { parties: true,  title: 'موضوع المذكرة' },
  'إضبارات العقود':  { parties: true,  title: 'موضوع العقد', recipient: COMPANY }
};
function applyCategoryForm() {
  const f = CAT_FORM[S.category];
  $('catNote').style.display = f ? 'none' : 'block';
  $('rowParties').style.display = !f || f.parties ? '' : 'none';
  $('lblTitle').textContent = f ? f.title : 'الموضوع';
  // العقود: الجهة المرسل إليها شركتنا إذا لم تُقرأ
  if (f && f.recipient && !$('fRecipient').value) { $('fRecipient').value = f.recipient; S.recipAuto = true; }
  // إذا تغيّرت الفئة من «العقود» نشيل القيمة التي وضعناها تلقائياً
  if ((!f || !f.recipient) && S.recipAuto && $('fRecipient').value === COMPANY) { $('fRecipient').value = ''; S.recipAuto = false; }
}
$('fRecipient').addEventListener('input', () => S.recipAuto = false);
$('fNumber').addEventListener('blur', e => { e.target.value = rtlNum(normNum(e.target.value)); });
/* أثناء الكتابة: الرقم ينكتب من اليمين لليسار مثل الكتاب (كل جزء بعد «/» يطلع على يسار اللي قبله) */
$('fNumber').addEventListener('input', e => {
  const el = e.target, v = el.value, pos = el.selectionStart == null ? v.length : el.selectionStart;
  const before = v.slice(0, pos).replace(/[\u200E\u200F]/g, '').length;
  const nv = String(v).replace(/[\u200E\u200F]/g, '').replace(/\s*([\/\-\.])\s*/g, RLM + '$1' + RLM);
  if (nv === v) return;
  el.value = nv;
  let k = 0, n = 0;
  while (k < nv.length && n < before) { if (nv[k] !== RLM) n++; k++; }
  while (k < nv.length && nv[k] === RLM) k++;
  el.setSelectionRange(k, k);
});
$('sNumber').addEventListener('blur', e => { e.target.value = rtlNum(e.target.value); });
function fillDeptSelects(list) {
  S.init.departments = list;
  [['dept', '— اختر القسم —'], ['sDept', 'كل الأقسام']].forEach(([id, first]) => {
    const sel = $(id), v = sel.value;
    sel.innerHTML = ''; sel.add(new Option(first, ''));
    list.forEach(d => sel.add(new Option(d, d)));
    if (list.includes(v)) sel.value = v;
  });
}

/* ===================== التنقل بين الشاشات ===================== */
const VIEW_TITLES = { pArchive: '📄 أرشفة كتاب جديد', pSearch: '🔍 البحث في الأرشيف', pDepts: '🏢 الأقسام', pSettings: '⚙️ الإعدادات' };
function goHome() {
  $('app').classList.remove('show'); $('home').classList.add('show');
  document.querySelectorAll('.modal').forEach(m => m.classList.remove('show'));
  window.scrollTo({ top: 0 });
}
function openView(id) {
  if (id !== 'pDepts' && !S.session) {          // لازم تسجيل الدخول أول
    goHome(); $('authErr').textContent = '🔐 سجّلي الدخول أولاً'; $('auUser').focus();
    $('authBox').classList.remove('need'); void $('authBox').offsetWidth; $('authBox').classList.add('need');
    return;
  }
  if (id === 'pArchive') { clearAll(); $('scanBar').style.display = 'none'; }      // كل مرة تفتح جديدة
  if (id === 'pSearch') resetSearch();    // بدون بيانات بحث سابقة
  if (id === 'pDepts') { $('deptFilter').value = ''; loadDepts(); }
  if (id === 'pSettings') { $('stDeptName').value = (S.init && S.init.deptName) || ''; $('stUser').value = (S.init && S.init.appUser) || ''; $('stPw').value = ''; $('stPwHint').style.display = S.init && S.init.authSet ? '' : 'none'; loadScanners(); loadBackupInfo(); showGemini(S.gemini || {}); }
  document.querySelectorAll('.panel').forEach(p => p.classList.toggle('active', p.id === id));
  $('viewTitle').textContent = VIEW_TITLES[id];
  $('savebar').style.display = 'none';
  $('home').classList.remove('show'); $('app').classList.add('show');
  window.scrollTo({ top: 0 });
}
document.querySelectorAll('[data-go]').forEach(b => b.onclick = () => openView(b.dataset.go));
$('btnGrpArchive').onclick = () => $('grpArchive').classList.toggle('open');
$('btnHome').onclick = () => {
  if ($('pArchive').classList.contains('active') && hasPages()) {
    showMsg(`<h3>الرجوع للرئيسية؟</h3><p>الكتاب الحالي لم يُحفظ بعد وسيُمسح.</p><div class="btns" style="justify-content:flex-start">
      <button class="btn b-purple" id="btnYesHome">نعم، ارجع</button><button class="btn b-gray" data-close>إلغاء</button></div>`);
    $('btnYesHome').onclick = goHome;
    return;
  }
  goHome();
};

/* ===================== إضافة الملفات ===================== */
document.querySelectorAll('[data-pick]').forEach(b => b.onclick = () => { S.pickTarget = b.dataset.pick; $('filePick').click(); });
$('filePick').onchange = e => { addFiles([...e.target.files], S.pickTarget); e.target.value = ''; };

document.querySelectorAll('.drop').forEach(z => {
  z.addEventListener('dragover', e => { e.preventDefault(); z.classList.add('over'); });
  z.addEventListener('dragleave', () => z.classList.remove('over'));
  z.addEventListener('drop', e => { e.preventDefault(); z.classList.remove('over'); addFiles([...e.dataTransfer.files], z.dataset.section); });
});

/* حجم الصفحات المحفوظة: 1400 بكسل وجودة 60% ≈ 110 KB للصفحة — واضحة للقراءة والطباعة وسريعة الحفظ */
const q_ = () => [1400, 0.5];

function canvasFrom(src, w, h) {
  const k = Math.min(1, q_()[0] / Math.max(w, h));
  const c = document.createElement('canvas');
  c.width = Math.round(w * k); c.height = Math.round(h * k);
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  ctx.drawImage(src, 0, 0, c.width, c.height);
  return c;
}
function pageFromCanvas(c, name) { return { id: ++uid, url: c.toDataURL('image/jpeg', q_()[1]), w: c.width, h: c.height, name }; }
/* نسخة واضحة بدقة أعلى (2600 بكسل) لكل صفحة: منها تُقرأ الأرقام والتواريخ وتُعرض المعاينة المكبّرة.
   الملف المحفوظ بالأرشيف يبقى بنفس الحجم الصغير */
const HI_ = 3000;
function makePage(src, w, h, name) {
  const p = pageFromCanvas(canvasFrom(src, w, h), name);
  if (Math.max(w, h) > q_()[0] * 1.1) {
    const k = Math.min(1, HI_ / Math.max(w, h));
    const c = document.createElement('canvas'); c.width = Math.round(w * k); c.height = Math.round(h * k);
    const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    ctx.imageSmoothingQuality = 'high'; ctx.drawImage(src, 0, 0, c.width, c.height);
    p.hi = c.toDataURL('image/jpeg', 0.85);
  }
  return p;
}

/* ---------- فتح كل أنواع الصور ---------- */
// ملاحظة: لا نكتب «//» داخل النصوص لأن Apps Script قد يعتبرها بداية تعليق ويكسر الكود
const WEB = 'https:' + '/' + '/';
const LIBS = {
  pako: WEB + 'cdn.jsdelivr.net/npm/pako@1.0.11/dist/pako.min.js',
  utif: WEB + 'cdn.jsdelivr.net/npm/utif@3.1.0/UTIF.js',
  heic: WEB + 'cdn.jsdelivr.net/npm/heic2any@0.0.4/dist/heic2any.min.js',
  pdfWorker: WEB + 'cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js'
};
const _loaded = {};
function loadScript(url) {
  if (!_loaded[url]) _loaded[url] = new Promise((res, rej) => {
    const sc = document.createElement('script'); sc.src = url;
    sc.onload = res; sc.onerror = () => { delete _loaded[url]; rej(new Error('تعذّر تحميل مكتبة الصور، تحقق من الإنترنت')); };
    document.head.appendChild(sc);
  });
  return _loaded[url];
}

/** يتعرف على نوع الملف من محتواه، وليس من اسمه فقط */
async function sniffType(file) {
  const b = new Uint8Array(await file.slice(0, 16).arrayBuffer());
  const str = String.fromCharCode(...b);
  if (str.startsWith('%PDF')) return 'pdf';
  if ((b[0] === 0x49 && b[1] === 0x49 && b[2] === 0x2A) || (b[0] === 0x4D && b[1] === 0x4D && b[3] === 0x2A)) return 'tiff';
  if (str.slice(4, 8) === 'ftyp' && /heic|heix|hevc|heif|mif1|msf1/.test(str.slice(8, 12))) return 'heic';
  if (b[0] === 0xFF && b[1] === 0xD8) return 'jpg';
  if (b[0] === 0x42 && b[1] === 0x4D) return 'bmp';
  if (b[0] === 0x89 && str.slice(1, 4) === 'PNG') return 'png';
  if (/\.pdf$/i.test(file.name) || file.type === 'application/pdf') return 'pdf';
  if (/\.tiff?$/i.test(file.name) || /tiff/.test(file.type)) return 'tiff';
  if (/\.hei[cf]$/i.test(file.name) || /hei[cf]/.test(file.type)) return 'heic';
  return 'image';
}

function imgFromBlob(blob) {
  return new Promise((res, rej) => {
    const url = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = () => { URL.revokeObjectURL(url); res(img); };
    img.onerror = () => { URL.revokeObjectURL(url); rej(new Error('bad')); };
    img.src = url;
  });
}

async function imageToPages(file) {
  try {
    const img = await imgFromBlob(file);
    return [makePage(img, img.naturalWidth, img.naturalHeight, file.name)];
  } catch (e) {
    // محاولة ثانية بطريقة أخرى (تنفع مع بعض صور السكانر والهاتف)
    const bmp = await createImageBitmap(file);
    return [makePage(bmp, bmp.width, bmp.height, file.name)];
  }
}

/**
 * صور TIFF قديمة بضغط JPEG القديم (OJPEG) — تنتجها بعض السكانرات وتُحفظ أحياناً باسم .jpg
 * نعيد تركيبها كصورة JPEG عادية يفتحها المتصفح مباشرة
 */
function ojpegToJpeg(buf) {
  const dv = new DataView(buf), u8 = new Uint8Array(buf);
  const le = u8[0] === 0x49; const g16 = o => dv.getUint16(o, le), g32 = o => dv.getUint32(o, le);
  const ifd = g32(4), n = g16(ifd), tags = {};
  for (let i = 0; i < n; i++) {
    const e = ifd + 2 + i * 12, t = g16(e), ty = g16(e + 2), c = g32(e + 4);
    const sz = ty === 3 ? 2 : 4;
    const at = c * sz <= 4 ? e + 8 : g32(e + 8);
    const vals = []; for (let k = 0; k < c && k < 100000; k++) vals.push(sz === 2 ? g16(at + k * 2) : g32(at + k * 4));
    tags[t] = vals;
  }
  if (!tags[259] || tags[259][0] !== 6 || !tags[513] || !tags[514]) return null;
  const parts = [u8.subarray(tags[513][0], tags[513][0] + tags[514][0])];
  const offs = tags[273] || [], lens = tags[279] || [];
  for (let i = 0; i < offs.length; i++) parts.push(u8.subarray(offs[i], offs[i] + lens[i]));
  const last = parts[parts.length - 1];
  if (!(last[last.length - 2] === 0xFF && last[last.length - 1] === 0xD9)) parts.push(new Uint8Array([0xFF, 0xD9]));
  return new Blob(parts, { type: 'image/jpeg' });
}

async function tiffToPages(file) {
  const buf0 = await file.arrayBuffer();
  try {
    const jpg = ojpegToJpeg(buf0);
    if (jpg) { const img = await imgFromBlob(jpg); return [makePage(img, img.naturalWidth, img.naturalHeight, file.name)]; }
  } catch (e) { /* نكمل بالطريقة العامة */ }
  await loadScript(LIBS.pako); await loadScript(LIBS.utif);
  const buf = buf0;
  const ifds = UTIF.decode(buf).filter(f => f.t256 && f.t257);
  const big = Math.max(...ifds.map(f => f.t256[0]));
  const out = [];
  for (const [n, ifd] of ifds.entries()) {
    if (ifd.t256[0] < big * 0.3) continue; // صور مصغّرة داخل الملف
    busy(true, `جاري تجهيز ${file.name} — صفحة ${n + 1} من ${ifds.length}`);
    UTIF.decodeImage(buf, ifd, ifds);
    const rgba = UTIF.toRGBA8(ifd);
    const c = document.createElement('canvas'); c.width = ifd.width; c.height = ifd.height;
    c.getContext('2d').putImageData(new ImageData(new Uint8ClampedArray(rgba.buffer), ifd.width, ifd.height), 0, 0);
    out.push(makePage(c, c.width, c.height, file.name + ' (' + (out.length + 1) + ')'));
  }
  return out;
}

async function heicToPages(file) {
  await loadScript(LIBS.heic);
  let blob = await heic2any({ blob: file, toType: 'image/jpeg', quality: 0.9 });
  if (Array.isArray(blob)) blob = blob[0];
  const img = await imgFromBlob(blob);
  return [makePage(img, img.naturalWidth, img.naturalHeight, file.name)];
}

/** فك ملفات BMP مباشرة (1/4/8/16/24/32 بت) — أدق من المتصفح مع صور السكانر */
async function bmpToPages(file) {
  const buf = await file.arrayBuffer(), dv = new DataView(buf), u8 = new Uint8Array(buf);
  const off = dv.getUint32(10, true), hs = dv.getUint32(14, true);
  const w = dv.getInt32(18, true), h0 = dv.getInt32(22, true), bpp = dv.getUint16(28, true);
  const comp = hs >= 40 ? dv.getUint32(30, true) : 0;
  if (!(comp === 0 || (comp === 3 && (bpp === 16 || bpp === 32)))) throw new Error('صيغة BMP مضغوطة غير مدعومة');
  const h = Math.abs(h0), topDown = h0 < 0;
  let nPal = hs >= 40 ? dv.getUint32(46, true) : 0; if (!nPal && bpp <= 8) nPal = 1 << bpp;
  const pal = [], pStart = 14 + hs;
  for (let i = 0; i < nPal; i++) pal.push([u8[pStart + i * 4 + 2], u8[pStart + i * 4 + 1], u8[pStart + i * 4]]);
  const stride = Math.floor((w * bpp + 31) / 32) * 4;
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const ctx = c.getContext('2d'), img = ctx.createImageData(w, h), d = img.data;
  for (let y = 0; y < h; y++) {
    const row = off + (topDown ? y : h - 1 - y) * stride;
    for (let x = 0; x < w; x++) {
      let r, g, b, o = (y * w + x) * 4;
      if (bpp === 24) { const q = row + x * 3; b = u8[q]; g = u8[q + 1]; r = u8[q + 2]; }
      else if (bpp === 32) { const q = row + x * 4; b = u8[q]; g = u8[q + 1]; r = u8[q + 2]; }
      else if (bpp === 16) { const v = dv.getUint16(row + x * 2, true); r = ((v >> 10) & 31) * 8; g = ((v >> 5) & 31) * 8; b = (v & 31) * 8; }
      else { const bit = x * bpp, byte = u8[row + (bit >> 3)], idx = (byte >> (8 - bpp - (bit & 7))) & ((1 << bpp) - 1); [r, g, b] = pal[idx] || [0, 0, 0]; }
      d[o] = r; d[o + 1] = g; d[o + 2] = b; d[o + 3] = 255;
    }
  }
  ctx.putImageData(img, 0, 0);
  return [makePage(c, w, h, file.name)];
}

async function fileToPages(file) {
  const t = await sniffType(file);
  if (t === 'bmp') {   // قارئ المتصفح أولاً (الأدق)، وقارئنا الخاص احتياط فقط
    try { return await imageToPages(file); } catch (e) { return await bmpToPages(file); }
  }
  if (t === 'pdf') return pdfToPages(file);
  if (t === 'tiff') return tiffToPages(file);
  if (t === 'heic') return heicToPages(file);
  try { return await imageToPages(file); }
  catch (e) {
    // آخر محاولة: ربما ملف TIFF أو HEIC باسم خاطئ
    try { return await tiffToPages(file); } catch (e2) {}
    if (!file.size) throw new Error('الملف فارغ (حجمه صفر)');
    throw new Error('المتصفح لم يتعرف على محتوى الصورة — قد تكون تالفة أو بصيغة غير صور');
  }
}

async function pdfToPages(file) {
  if (!window.pdfjsLib) throw new Error('مكتبة قراءة PDF لم تُحمّل، تحقق من الإنترنت');
  // تحميل محرك PDF في الصفحة نفسها (أضمن داخل Google Apps Script)
  try { await loadScript(LIBS.pdfWorker); } catch (e) {}
  let pdf;
  try { pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise; }
  catch (e) {
    if (e && e.name === 'PasswordException') throw new Error('ملف PDF محمي بكلمة سر');
    throw new Error('ملف PDF تالف أو غير مكتمل');
  }
  const out = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    busy(true, `جاري تجهيز ${file.name} — صفحة ${i} من ${pdf.numPages}`);
    const page = await pdf.getPage(i);
    const v1 = page.getViewport({ scale: 1 });
    const vp = page.getViewport({ scale: Math.min(4, HI_ / Math.max(v1.width, v1.height)) });
    const c = document.createElement('canvas');
    c.width = Math.round(vp.width); c.height = Math.round(vp.height);
    const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    out.push(makePage(c, c.width, c.height, file.name + ' (' + i + ')'));
  }
  return out;
}

async function addFiles(files, section) {
  if (!files.length) return;
  if (!S.keepOrder) files.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
  S.keepOrder = false;
  const firstBefore = S.main[0] && S.main[0].id;
  const failed = [], batch = ++uid;   // كل دفعة (سحب أو اختيار ملفات) لها رقم: إذا طلعت مقلوبة ندوّرها كلها
  for (const f of files) {           // كل ملف لوحده: فشل ملف لا يوقف البقية
    busy(true, 'جاري تجهيز ' + f.name);
    try {
      const pages = await fileToPages(f);
      pages.forEach(pg => pg.batch = batch);
      if (section === 'auto') pages.forEach(pg => (S.main.length ? S.att : S.main).push(pg));
      else S[section].push(...pages);
    }
    catch (e) {
      const t = await sniffType(f).catch(() => '?');
      const kind = { pdf: 'PDF', tiff: 'TIFF', heic: 'HEIC', jpg: 'JPG', png: 'PNG', bmp: 'BMP', image: (f.name.split('.').pop() || '?').toUpperCase() }[t] || t;
      failed.push({ name: f.name, kind, size: fmtSize(f.size), reason: (e && e.message) || 'سبب غير معروف' });
      console.error('فشل فتح الملف', f.name, f.type, f.size, e);
    }
  }
  busy(false);
  if (failed.length) showMsg(`<h3>⚠️ تعذّر فتح ${failed.length} ملف</h3>
    <div class="bk-list">${failed.map(x => `<div class="bk" style="display:block"><b>${esc(x.name)}</b><br>
      <small>النوع: ${esc(x.kind)} • الحجم: <span dir="ltr">${esc(x.size)}</span></small><br>
      <span style="color:var(--red);font-size:15px">السبب: ${esc(x.reason)}</span></div>`).join('')}</div>
    <p style="color:var(--muted);font-size:15px">باقي الملفات أُضيفت بشكل طبيعي. إذا تكررت المشكلة، صوّري هذه الرسالة وأرسليها.</p>
    <button class="btn b-gray" data-close>حسناً</button>`);
  renderGrids();
  if (S.main[0] && S.main[0].id !== firstBefore) runOcr();
}

/* ===================== عرض الصفحات ===================== */
function renderGrids() {
  const g = $('gridAll');
  g.innerHTML = '';
  const nb = bookCount(), multi = nb > 1;
  S.books.forEach((b, bi) => {
    const pages = b.main.map((p, i) => ['main', p, i]).concat(b.att.map((p, i) => ['att', p, i]));
    if (!pages.length) return;
    if (multi) {
      const h = document.createElement('div');
      h.className = 'bookhead' + (bi === S.cur ? ' on' : '');
      h.title = 'اضغطي لعرض تفاصيل الكتاب ' + (bi + 1);
      h.textContent = '📘 الكتاب ' + (bi + 1);
      h.onclick = () => { activateBook(bi); S.selId = null; renderGrids(); };
      g.appendChild(h);
    }
    pages.forEach(([sec, p, i], k) => {
      const d = document.createElement('div');
      d.className = 'tpg' + (sec === 'att' ? ' att' : '') + (multi && bi !== S.cur ? ' dim' : '');
      d.dataset.id = p.id;
      d.innerHTML = '<img alt=""><i>' + (k === 0 ? 'كتاب' : sec === 'main' ? 'كتاب ص' + (i + 1) : 'مرفق ' + (i + 1)) + '</i>';
      d.querySelector('img').src = p.url;
      d.onclick = () => { if (bi !== S.cur) activateBook(bi); S.selId = p.id; renderGrids(); };
      g.appendChild(d);
    });
  });
  if (typeof swRefreshView === 'function' && $('scanBar')) swRefreshView();
  const total = S.books.reduce((n, b) => n + b.main.length + b.att.length, 0);
  $('cntPages').textContent = !total ? 'لا توجد صفحات' : multi ? 'عدد الكتب: ' + nb + ' • كل الصفحات: ' + total
    : 'الكتاب: ' + S.main.length + ' صفحة • المرفقات: ' + S.att.length + ' صفحة';
  $('curBookLbl').textContent = multi ? 'الكتاب ' + (S.cur + 1) + ' من ' + nb : '';
  renderBig();
  updateSummary();
}

/* ===================== المعاينة الكبيرة (بنفس الشاشة) ===================== */
/** الصفحة المختارة بالكتاب المعروض (إذا ما مختارة شي: أول صفحة) */
function selPage() {
  const list = S.main.map((p, i) => ['main', p, i]).concat(S.att.map((p, i) => ['att', p, i]));
  let k = list.findIndex(x => x[1].id === S.selId);
  if (k < 0) k = 0;
  if (!list[k]) return null;
  S.selId = list[k][1].id;
  return { sec: list[k][0], p: list[k][1], i: list[k][2], k, n: list.length };
}
const BV = { zi: 0, src: '' }, BV_ZOOMS = [1, 1.5, 2, 2.5, 3, 4];
function renderBig() {
  const s = selPage(), has = !!s;
  $('bvEmpty').style.display = has || hasPages() ? 'none' : 'flex';
  ['bvStage', 'bvTools', 'bvLbl'].forEach(id => $(id).style.display = has ? '' : 'none');
  if (!has) { BV.src = ''; return; }
  const src = s.p.hi || s.p.url;
  if (BV.src !== src) { BV.src = src; $('bvImg').src = src; bvZoom(0); }
  const multi = bookCount() > 1;
  $('bvLbl').textContent = (s.k === 0 ? '📄 الكتاب' + (multi ? ' ' + (S.cur + 1) : '') : s.sec === 'main' ? '📄 الكتاب ص' + (s.i + 1) : '📎 مرفق ' + (s.i + 1)) +
    '  (' + (s.k + 1) + ' من ' + s.n + ')';
  $('bvLbl').className = 'bv-lbl' + (s.sec === 'att' ? ' att' : '');
  const kb = $('bvKind');
  if (s.k > 0) { kb.style.display = ''; kb.textContent = '📄 كتاب جديد'; kb.title = 'هاي الصفحة بداية كتاب ثاني'; }
  else if (S.cur > 0) { kb.style.display = ''; kb.textContent = '🔗 رجّعيها مرفق'; kb.title = 'ترجع مرفق للكتاب ' + S.cur; }
  else kb.style.display = 'none';
  $('bvUp').disabled = s.i === 0; $('bvDown').disabled = s.i === S[s.sec].length - 1;
}
function bvZoom(i, cx, cy) {
  const st = $('bvStage'), img = $('bvImg');
  const rx = cx === undefined ? 0.5 : cx, ry = cy === undefined ? 0.5 : cy;
  const fx = (st.scrollLeft + st.clientWidth * rx) / (st.scrollWidth || 1);
  const fy = (st.scrollTop + st.clientHeight * ry) / (st.scrollHeight || 1);
  BV.zi = Math.max(0, Math.min(BV_ZOOMS.length - 1, i));
  const z = BV_ZOOMS[BV.zi];
  if (z === 1 || !img.naturalWidth) { st.classList.remove('zoom'); img.style.width = ''; }
  else {
    st.classList.add('zoom');
    const fit = Math.min((st.clientWidth - 20) / img.naturalWidth, (st.clientHeight - 74) / img.naturalHeight);
    img.style.width = Math.round(img.naturalWidth * fit * z) + 'px';
    st.scrollLeft = fx * st.scrollWidth - st.clientWidth * rx; st.scrollTop = fy * st.scrollHeight - st.clientHeight * ry;
  }
  $('bvPct').textContent = Math.round(z * 100) + '%';
  $('bvOut').disabled = BV.zi === 0; $('bvIn').disabled = BV.zi === BV_ZOOMS.length - 1;
}
$('bvImg').addEventListener('load', () => bvZoom(BV.zi));
$('bvIn').onclick = () => bvZoom(BV.zi + 1);
$('bvOut').onclick = () => bvZoom(BV.zi - 1);
$('bvStage').addEventListener('wheel', e => {
  if (!e.ctrlKey) return;
  e.preventDefault();
  const r = $('bvStage').getBoundingClientRect();
  bvZoom(BV.zi + (e.deltaY < 0 ? 1 : -1), (e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height);
}, { passive: false });
// «اليد»: سحب الصفحة المكبّرة بالماوس، ونقرة بدون سحب = تكبير
(() => {
  const st = $('bvStage'); let down = false, moved = false, x0, y0, l0, t0;
  st.addEventListener('pointerdown', e => {
    if (!st.classList.contains('zoom')) return;
    down = true; moved = false; x0 = e.clientX; y0 = e.clientY; l0 = st.scrollLeft; t0 = st.scrollTop;
    st.classList.add('drag'); st.setPointerCapture(e.pointerId);
  });
  st.addEventListener('pointermove', e => {
    if (!down) return;
    const dx = e.clientX - x0, dy = e.clientY - y0;
    if (Math.abs(dx) + Math.abs(dy) > 3) moved = true;
    st.scrollLeft = l0 - dx; st.scrollTop = t0 - dy;
  });
  const up = () => { down = false; st.classList.remove('drag'); };
  st.addEventListener('pointerup', up); st.addEventListener('pointercancel', up);
  $('bvImg').addEventListener('click', e => {
    if (moved) { moved = false; return; }
    const r = st.getBoundingClientRect();
    bvZoom(BV.zi === BV_ZOOMS.length - 1 ? 0 : (BV.zi === 0 ? 2 : BV.zi + 1), (e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height);
  });
})();
$('bvFull').onclick = () => { const s = selPage(); if (s) openLight(s.sec, s.i); };
$('bvRot').onclick = async () => {
  const s = selPage(); if (!s) return;
  await rotate(s.sec, s.i);
  S.selId = S[s.sec][s.i] && S[s.sec][s.i].id; renderGrids();
};
$('bvUp').onclick = () => { const s = selPage(); if (s) move(s.sec, s.i, -1); };
$('bvDown').onclick = () => { const s = selPage(); if (s) move(s.sec, s.i, 1); };
$('bvDel').onclick = () => { const s = selPage(); if (s) { S.selId = null; delPage(S.cur, s.sec, s.i); } };
$('bvKind').onclick = () => {
  const s = selPage(); if (!s) return;
  if (s.k > 0) { const bi = S.cur; splitBook(bi, s.k); activateBook(bi + 1); S.selId = null; renderGrids(); }
  else if (S.cur > 0) { S.selId = s.p.id; mergePrev(S.cur); }
};

/* ===================== عدة كتب في نفس السحب ===================== */
/*
 * كل كتاب له صفحاته وتفاصيله وقراءته. الكتاب المعروض الآن تفاصيله بالحقول،
 * والباقي محفوظة بـ snap. S.main و S.att دائماً صفحات الكتاب المعروض.
 */
const FIELD_IDS = { bookType: 'fType', number: 'fNumber', date: 'fDate', title: 'fTitle', sender: 'fSender', recipient: 'fRecipient', notes: 'fNotes' };
function newBook(main, att, snap) { return { id: ++uid, main: main || [], att: att || [], snap: snap || null, token: null }; }
function curBook() { return S.books[S.cur]; }
function bindBook(i) { S.cur = i; S.main = S.books[i].main; S.att = S.books[i].att; }
function bookCount() { return S.books.filter(b => b.main.length || b.att.length).length; }
function hasPages() { return bookCount() > 0; }
/** نحفظ تفاصيل الكتاب المعروض من الحقول */
function snapBook(b) {
  const s = { dept: $('dept').value, category: S.category, auto: {}, touched: Object.assign({}, S.touched),
    recipAuto: S.recipAuto, ocrText: S.ocrText, ocrCat: S.ocrCat };
  Object.keys(FIELD_IDS).forEach(k => {
    const el = $(FIELD_IDS[k]);
    s[k] = k === 'date' ? getDateVal('fDate') : k === 'number' ? plainNum(el.value) : el.value;
    if (el.classList.contains('auto')) s.auto[k] = true;
  });
  const st = $('ocrStatus');
  s.status = [st.className.replace('ocr-status', '').trim(), st.innerHTML];
  b.snap = s;
}
/** نعرض تفاصيل كتاب بالحقول */
function restoreBook(b) {
  const s = b.snap || {};
  $('dept').value = s.dept || '';
  S.category = s.category || '';
  document.querySelectorAll('.chip').forEach(x => x.classList.toggle('sel', x.textContent === S.category));
  Object.keys(FIELD_IDS).forEach(k => {
    const el = $(FIELD_IDS[k]);
    if (k === 'date') setDateVal('fDate', s.date || ''); else el.value = k === 'number' ? rtlNum(s[k]) : (s[k] || '');
    el.classList.toggle('auto', !!(s.auto || {})[k]);
  });
  S.touched = Object.assign({}, s.touched || {}); S.recipAuto = !!s.recipAuto;
  S.ocrText = s.ocrText || ''; S.ocrCat = s.ocrCat;
  applyCategoryForm();
  if (s.status && s.status[1]) setOcrStatus(s.status[0] || 'idle', s.status[1]);
  else setOcrStatus('idle', 'ℹ️ أضف صفحات الكتاب وستُقرأ البيانات تلقائياً');
  if ($('btnStopOcr')) $('btnStopOcr').onclick = stopOcr;
}
function activateBook(i) {
  if (i === S.cur || !S.books[i]) return;
  snapBook(curBook()); bindBook(i); restoreBook(curBook());
  renderGrids();
}
/** «اجعليها كتاب جديد»: هاي الصفحة واللي بعدها (لحد الكتاب الجاي) تصير كتاب لوحدها */
function splitBook(bi, k) {
  snapBook(curBook());
  const b = S.books[bi], all = b.main.concat(b.att);
  const mc = Math.min(b.main.length, k), keep = all.slice(0, k), rest = all.slice(k);
  b.main.splice(0, b.main.length, ...keep.slice(0, mc));
  b.att.splice(0, b.att.length, ...keep.slice(mc));
  const src = b.snap || {};
  const nb = newBook([rest[0]], rest.slice(1), { dept: src.dept || '', category: src.category || '' });
  S.books.splice(bi + 1, 0, nb);
  if (S.cur > bi) S.cur++;
  bindBook(S.cur);
  renderGrids();
  toast('صار الكتاب ' + (bi + 2) + ' — جاري قراءة تفاصيله');
  runOcr(false, nb);
}
/** «رجّعيها مرفق»: الكتاب يندمج ويا الكتاب اللي قبله كمرفقات */
function mergePrev(bi) {
  snapBook(curBook());
  const b = S.books[bi], prev = S.books[bi - 1];
  prev.att.push(...b.main, ...b.att);
  b.token = null;
  S.books.splice(bi, 1);
  if (S.cur === bi) { bindBook(bi - 1); restoreBook(curBook()); }
  else { if (S.cur > bi) S.cur--; bindBook(S.cur); }
  renderGrids();
}
function delPage(bi, sec, i) {
  activateBook(bi);
  S[sec].splice(i, 1);
  if (sec === 'main' && !S.main.length && S.att.length) S.main.push(S.att.shift());
  if (!S.main.length && S.books.length > 1) {          // الكتاب فرغ: نشيله
    S.books.splice(bi, 1);
    bindBook(Math.max(0, bi - 1)); restoreBook(curBook()); renderGrids();
    return;
  }
  afterChange('main', sec === 'main' && i === 0);
}
/* القراءة تكتب بحقول الكتاب المعروض، أو بتفاصيل الكتاب المحفوظة إذا مو معروض */
function bkActive(b) { return S.books[S.cur] === b; }
function bkSnap(b) { if (!b.snap) b.snap = {}; return b.snap; }
function bkGet(b, k) { return bkActive(b) ? (k === 'date' ? getDateVal('fDate') : k === 'number' ? plainNum($(FIELD_IDS[k]).value) : $(FIELD_IDS[k]).value) : (bkSnap(b)[k] || ''); }
function bkTouched(b, k) { return bkActive(b) ? S.touched[k] : (bkSnap(b).touched || {})[k]; }
function bkSet(b, k, v) {
  if (bkActive(b)) {
    if (k === 'date') setDateVal('fDate', v); else $(FIELD_IDS[k]).value = k === 'number' ? rtlNum(v) : v;
    $(FIELD_IDS[k]).classList.add('auto'); S.touched[k] = false;
  } else {
    const s = bkSnap(b); s[k] = v;
    (s.auto = s.auto || {})[k] = true; (s.touched = s.touched || {})[k] = false;
  }
}
function bkStatus(b, cls, html) {
  if (bkActive(b)) { setOcrStatus(cls, html); if ($('btnStopOcr')) $('btnStopOcr').onclick = stopOcr; }
  else bkSnap(b).status = [cls, html];
}
function bkText(b, t) { if (bkActive(b)) S.ocrText = t; else bkSnap(b).ocrText = t; }
function bkGetText(b) { return bkActive(b) ? S.ocrText : (bkSnap(b).ocrText || ''); }
function bkCat(b) { return bkActive(b) ? S.category : (bkSnap(b).category || ''); }
function bkSetOcrCat(b, c) { if (bkActive(b)) S.ocrCat = c; else bkSnap(b).ocrCat = c; }

function afterChange(sec, firstChanged) {
  renderGrids();
  if (sec === 'main' && firstChanged && S.main[0]) runOcr();
}
function move(sec, i, dir) {
  const j = i + dir; const a = S[sec];
  if (j < 0 || j >= a.length) return;
  [a[i], a[j]] = [a[j], a[i]];
  afterChange(sec, i === 0 || j === 0);
}
function rotUrl(url, q) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas'); c.width = img.height; c.height = img.width;
      const ctx = c.getContext('2d'); ctx.translate(c.width / 2, c.height / 2); ctx.rotate(Math.PI / 2);
      ctx.drawImage(img, -img.width / 2, -img.height / 2);
      res(c);
    };
    img.onerror = rej; img.src = url;
  });
}
/** صورة base64 مقلوبة 180° */
function rot180Data(b64) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas'); c.width = img.width; c.height = img.height;
      const ctx = c.getContext('2d'); ctx.translate(c.width, c.height); ctx.rotate(Math.PI);
      ctx.drawImage(img, 0, 0);
      res(c.toDataURL('image/jpeg', 0.9).split(',')[1]);
    };
    img.onerror = rej; img.src = 'data:image/jpeg;base64,' + b64;
  });
}
/** يعدّل كل صفحات نفس السحب (بكل الكتب) 180° */
async function flipBatch(batch) {
  const flip = async p => {
    const np = pageFromCanvas(await rotUrl180(p.url), p.name);
    if (p.hi) np.hi = (await rotUrl180(p.hi)).toDataURL('image/jpeg', 0.85);
    np.batch = p.batch; np.checked = true;
    return np;
  };
  for (const b of S.books) for (const sec of ['main', 'att']) {
    for (let i = 0; i < b[sec].length; i++) if (batch === undefined || b[sec][i].batch === batch) b[sec][i] = await flip(b[sec][i]);
  }
  renderGrids();
}
function rotUrl180(url) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas'); c.width = img.width; c.height = img.height;
      const ctx = c.getContext('2d'); ctx.translate(c.width, c.height); ctx.rotate(Math.PI);
      ctx.drawImage(img, 0, 0);
      res(c);
    };
    img.onerror = rej; img.src = url;
  });
}
async function rotate(sec, i) {
  const p = S[sec][i];
  const c = await rotUrl(p.url);
  const np = pageFromCanvas(c, p.name);
  if (p.hi) np.hi = (await rotUrl(p.hi)).toDataURL('image/jpeg', 0.85);
  S[sec][i] = np;
  afterChange(sec, i === 0);
}
function updateSummary() {
  const parts = [];
  parts.push(S.category || 'بدون فئة');
  const nb = bookCount();
  if (nb > 1) parts.push('عدد الكتب: ' + nb + ' (المعروض: الكتاب ' + (S.cur + 1) + ')');
  $('btnSave').innerHTML = nb > 1 ? '💾 حفظ الكتب (' + nb + ')' : '💾 حفظ';
  parts.push(S.main.length + ' صفحة كتاب');
  parts.push(S.att.length + ' صفحة مرفقات');
  $('summary').textContent = parts.join(' • ');
}

/* معاينة */
let LB = { sec: 'main', i: 0 };
function allPages() { return [...S.main.map(p => ['main', p]), ...S.att.map(p => ['att', p])]; }
function openLight(sec, i) { LB = { idx: (sec === 'main' ? 0 : S.main.length) + i }; showLight(); openModal('mLight'); }
function showLight() {
  const all = allPages(); if (!all.length) return closeModal('mLight');
  LB.idx = (LB.idx + all.length) % all.length;
  const [sec, p] = all[LB.idx];
  $('lbImg').src = p.hi || p.url;
  setZoom(0);
  $('lbInfo').textContent = (sec === 'main' ? 'صفحة الكتاب ' + (LB.idx + 1) : 'مرفق ' + (LB.idx - S.main.length + 1)) + ' من ' + all.length;
}
$('lbNext').onclick = () => { LB.idx++; showLight(); };
/* تكبير/تصغير + «اليد» لتحريك الكتاب */
const ZOOMS = [1, 1.5, 2, 2.5, 3, 4];
let zi = 0;
function setZoom(i, cx, cy) {
  const st = $('lbStage'), img = $('lbImg');
  // نحافظ على النقطة التي في الوسط (أو تحت الماوس) أثناء التكبير
  const rx = cx === undefined ? 0.5 : cx, ry = cy === undefined ? 0.5 : cy;
  const fx = (st.scrollLeft + st.clientWidth * rx) / (st.scrollWidth || 1);
  const fy = (st.scrollTop + st.clientHeight * ry) / (st.scrollHeight || 1);
  zi = Math.max(0, Math.min(ZOOMS.length - 1, i));
  const z = ZOOMS[zi];
  if (z === 1) { st.classList.remove('zoom'); img.style.width = ''; }
  else {
    st.classList.add('zoom');
    // عرض الصورة = عرضها عند «ملء الشاشة» × نسبة التكبير
    const fit = Math.min(st.clientWidth / img.naturalWidth, st.clientHeight / img.naturalHeight);
    img.style.width = Math.round(img.naturalWidth * fit * z) + 'px';
  }
  $('lbPct').textContent = Math.round(z * 100) + '%';
  $('lbOut').disabled = zi === 0; $('lbIn').disabled = zi === ZOOMS.length - 1;
  $('lbHint').textContent = z === 1 ? '✋ كبّري ثم اسحبي الكتاب بالماوس لتحريكه' : '✋ اسحبي الكتاب بالماوس لتحريكه';
  if (z !== 1) { st.scrollLeft = fx * st.scrollWidth - st.clientWidth * rx; st.scrollTop = fy * st.scrollHeight - st.clientHeight * ry; }
}
$('lbIn').onclick = () => setZoom(zi + 1);
$('lbOut').onclick = () => setZoom(zi - 1);
// عجلة الماوس مع Ctrl = تكبير/تصغير عند مكان الماوس
$('lbStage').addEventListener('wheel', e => {
  if (!e.ctrlKey) return;
  e.preventDefault();
  const r = $('lbStage').getBoundingClientRect();
  setZoom(zi + (e.deltaY < 0 ? 1 : -1), (e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height);
}, { passive: false });
// «اليد»: سحب الكتاب بالماوس أو بالإصبع
(() => {
  const st = $('lbStage'); let down = false, moved = false, x0, y0, l0, t0;
  st.addEventListener('pointerdown', e => {
    if (!st.classList.contains('zoom')) return;
    down = true; moved = false; x0 = e.clientX; y0 = e.clientY; l0 = st.scrollLeft; t0 = st.scrollTop;
    st.classList.add('drag'); st.setPointerCapture(e.pointerId);
  });
  st.addEventListener('pointermove', e => {
    if (!down) return;
    const dx = e.clientX - x0, dy = e.clientY - y0;
    if (Math.abs(dx) + Math.abs(dy) > 3) moved = true;
    st.scrollLeft = l0 - dx; st.scrollTop = t0 - dy;
  });
  const up = () => { down = false; st.classList.remove('drag'); };
  st.addEventListener('pointerup', up); st.addEventListener('pointercancel', up);
  // نقرة بدون سحب: تكبير (وعند أقصى تكبير ترجع للحجم الطبيعي)
  $('lbImg').addEventListener('click', e => {
    if (moved) { moved = false; return; }
    const r = st.getBoundingClientRect();
    setZoom(zi === ZOOMS.length - 1 ? 0 : (zi === 0 ? 2 : zi + 1), (e.clientX - r.left) / r.width, (e.clientY - r.top) / r.height);
  });
})();
$('lbImg').addEventListener('load', () => setZoom(zi));
$('lbPrev').onclick = () => { LB.idx--; showLight(); };
document.addEventListener('keydown', e => {
  if (!$('mLight').classList.contains('show')) return;
  if (e.key === 'ArrowLeft') { LB.idx++; showLight(); }
  if (e.key === 'ArrowRight') { LB.idx--; showLight(); }
  if (e.key === 'Escape') closeModal('mLight');
  if (e.key === '+' || e.key === '=') setZoom(zi + 1);
  if (e.key === '-') setZoom(zi - 1);
});

/* ===================== القراءة التلقائية ===================== */
document.querySelectorAll('[data-f]').forEach(el => el.addEventListener('change', () => { S.touched[el.dataset.f] = true; el.classList.remove('auto'); }));
document.querySelectorAll('[data-f]').forEach(el => el.addEventListener('input', () => { S.touched[el.dataset.f] = true; el.classList.remove('auto'); }));

/**
 * يقص جزءاً من الصفحة (x0,y0,x1,y1 نِسَب من 0 إلى 1) ويكبّره لعرض width،
 * ثم يوضّحه: تدرج رمادي + تقوية التباين + زيادة الحدّة (حتى تبين الأرقام المكتوبة بخط اليد)
 */
function cropEnhance(url, box, width) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const sx = img.width * box[0], sy = img.height * box[1];
      const sw = img.width * (box[2] - box[0]), sh = img.height * (box[3] - box[1]);
      const k = width / sw;
      const c = document.createElement('canvas'); c.width = Math.round(width); c.height = Math.round(sh * k);
      const ctx = c.getContext('2d'); ctx.imageSmoothingQuality = 'high';
      ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
      ctx.drawImage(img, sx, sy, sw, sh, 0, 0, c.width, c.height);
      const d = ctx.getImageData(0, 0, c.width, c.height), px = d.data, W = c.width, H = c.height;
      const g = new Float32Array(W * H), hist = new Uint32Array(256);
      for (let i = 0, j = 0; i < px.length; i += 4, j++) { const v = px[i] * 0.299 + px[i + 1] * 0.587 + px[i + 2] * 0.114; g[j] = v; hist[v | 0]++; }
      let lo = 0, hi = 255, acc = 0;
      for (let v = 0; v < 256; v++) { acc += hist[v]; if (acc > g.length * 0.01) { lo = v; break; } }
      acc = 0; for (let v = 255; v >= 0; v--) { acc += hist[v]; if (acc > g.length * 0.08) { hi = v; break; } }
      const span = Math.max(40, hi - lo);
      for (let j = 0; j < g.length; j++) { let v = (g[j] - lo) * 255 / span; g[j] = v < 0 ? 0 : v > 255 ? 255 : v; }
      for (let y = 0; y < H; y++) for (let x = 0; x < W; x++) {          // زيادة الحدّة
        const j = y * W + x;
        let v = g[j];
        if (x > 0 && y > 0 && x < W - 1 && y < H - 1) v = 5 * g[j] - g[j - 1] - g[j + 1] - g[j - W] - g[j + W];
        v = v < 0 ? 0 : v > 255 ? 255 : v;
        px[j * 4] = px[j * 4 + 1] = px[j * 4 + 2] = v;
      }
      ctx.putImageData(d, 0, 0);
      res(c.toDataURL('image/jpeg', 0.78).split(',')[1]);
    };
    img.onerror = () => rej(new Error('تعذّر تجهيز الصورة'));
    img.src = url;
  });
}
/** صورة أخف لـ Gemini (يكفيه 1600 بكسل) */
function aiImageData(url) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, 1400 / Math.max(img.width, img.height));
      const c = document.createElement('canvas'); c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      res(c.toDataURL('image/jpeg', 0.72).split(',')[1]);
    };
    img.onerror = () => rej(new Error('تعذّر تجهيز الصورة'));
    img.src = url;
  });
}

/**
 * تجهيز صورة خاصة بالقراءة: تكبير، تدرج رمادي، تقوية التباين، وحجم أقل من 2MB
 * topPart: إذا أُعطي (مثلاً 0.42) نأخذ أعلى الصفحة فقط ونكبّره
 */
function ocrImageData(url, topPart) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const sh = topPart ? Math.round(img.height * topPart) : img.height;
      const k = topPart ? Math.min(2, 1800 / img.width) : Math.min(2, 1800 / Math.max(img.width, img.height));
      const c = document.createElement('canvas');
      c.width = Math.round(img.width * k); c.height = Math.round(sh * k);
      const ctx = c.getContext('2d');
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(img, 0, 0, img.width, sh, 0, 0, c.width, c.height);
      const d = ctx.getImageData(0, 0, c.width, c.height), px = d.data;
      // تدرج رمادي + مدّ التباين بين أغمق وأفتح 2% من النقاط
      const hist = new Uint32Array(256), g = new Uint8Array(px.length / 4);
      for (let i = 0, j = 0; i < px.length; i += 4, j++) { const v = (px[i] * 0.299 + px[i + 1] * 0.587 + px[i + 2] * 0.114) | 0; g[j] = v; hist[v]++; }
      const n = g.length; let lo = 0, hi = 255, acc = 0;
      for (let v = 0; v < 256; v++) { acc += hist[v]; if (acc > n * 0.02) { lo = v; break; } }
      acc = 0; for (let v = 255; v >= 0; v--) { acc += hist[v]; if (acc > n * 0.02) { hi = v; break; } }
      const span = Math.max(30, hi - lo);
      for (let i = 0, j = 0; i < px.length; i += 4, j++) {
        let v = (g[j] - lo) * 255 / span; v = v < 0 ? 0 : v > 255 ? 255 : v;
        px[i] = px[i + 1] = px[i + 2] = v;
      }
      ctx.putImageData(d, 0, 0);
      let q = 0.78, out = c.toDataURL('image/jpeg', q);
      while (out.length * 0.75 > 1.9e6 && q > 0.4) { q -= 0.1; out = c.toDataURL('image/jpeg', q); }
      res(out.split(',')[1]);
    };
    img.onerror = () => rej(new Error('تعذّر تجهيز الصورة للقراءة'));
    img.src = url;
  });
}

function setOcrStatus(cls, html) { const s = $('ocrStatus'); s.className = 'ocr-status ' + cls; s.innerHTML = html; }

/*
 * القراءة التلقائية: القراءة العادية والذكية تبدآن معاً.
 * أول نتيجة تملأ الحقول، والقراءة الذكية (إذا وصلت) تحسّن الحقول التي لم يكتبها المستخدم.
 */
/* رسائل القراءة مختصرة: بدون أوقات ولا أسماء خدمات ولا أخطاء */
const DONE_MSG = '✅ تمت القراءة', FAIL_MSG = '✍️ اكتبي البيانات يدوياً';
async function runOcr(force, book) {
  book = book || curBook();
  const first = book.main[0];
  if (!first) return;
  const tok = {}, t0 = Date.now();
  book.token = tok;
  const live = () => book.token === tok;
  const cat = bkCat(book);
  bkSetOcrCat(book, cat);
  const smart = S.gemini && S.gemini.on && S.gemini.hasKey;
  const secs = () => Math.max(1, Math.round((Date.now() - t0) / 1000));
  const stopBtn = ' <button class="btn b-gray" id="btnStopOcr" style="padding:5px 14px;margin-inline-start:auto">⏹ إيقاف القراءة</button>';
  const busyMsg = html => bkStatus(book, 'busy', '<span class="spin"></span> ' + html + stopBtn);
  busyMsg('جاري القراءة...');

  let done = false, gotAny = false;
  const fill = (fields, upgrade) => {
    let n = 0;
    ['bookType', 'number', 'date', 'title', 'sender', 'recipient'].forEach(k => {
      let v = (fields || {})[k] || '';
      if (k === 'date') v = toInputDate(v);
      if (!v) return;
      const cur = bkGet(book, k);
      if (bkTouched(book, k) && cur && !force) return;          // كتبه المستخدم: لا نغيّره
      if (cur && !upgrade && !force) return;                    // القراءة العادية لا تكتب فوق قيمة موجودة
      bkSet(book, k, v); n++;
    });
    if (!bkGet(book, 'title') && (fields || {}).subject) { bkSet(book, 'title', fields.subject); n++; }
    if (bkActive(book)) applyCategoryForm();
    if (bookCount() > 1) renderGrids();                         // يتحدّث رقم الكتاب بعنوانه
    return n;
  };
  const finish = (cls, html) => { if (!live()) return; done = true; bkStatus(book, cls, html); };

  /*
   * السرعة: القراءة الذكية تنرسل لوحدها أولاً (صورتين خفيفتين)، والقراءة العادية تبدأ بس إذا
   * الذكية ما اشتغلت أو تأخرت أكثر من 12 ثانية — حتى ما يتقاسمون الإنترنت.
   */
  let ocrP = null;
  const startOcr = () => {
    if (ocrP) return ocrP;
    ocrP = (async () => {
      const src = first.hi || first.url;
      const full = await ocrImageData(src);
      let r = await run('ocrImage', full, await cropEnhance(src, [0, 0, 1, 0.42], 2000));
      if (!live() || done) return r;
      // قراءة بلا معنى؟ نجرب الصفحة مقلوبة (طلب ثاني بس بهاي الحالة)
      if (!first.checked && (r.score || 0) < 12) {
        first.checked = true;
        let r2 = null;
        try { r2 = await run('ocrRotated', await rot180Data(full)); } catch (e) {}   // فشل الفحص ما يضيّع القراءة الأولى
        if (!live() || done) return r;
        if (r2 && (r2.score || 0) > Math.max(4, (r.score || 0) * 1.8)) {
          done = true;
          busyMsg('جاري القراءة...');
          await flipBatch(first.batch);
          runOcr(force, book);
          return r;
        }
      }
      first.checked = true;
      bkText(book, r.text || '');
      gotAny = fill(r.fields, false) > 0 || gotAny;
      return r;
    })();
    ocrP.catch(() => {});
    return ocrP;
  };

  try {
    if (smart) {
      const src = first.hi || first.url;
      const slow = setTimeout(() => { if (live() && !done) startOcr(); }, 12000);
      let g, parts;
      try {
        // تكبير وتوضيح أجزاء الكتاب المهمة (بدون عرضها): أعلى الكتاب، العدد والتاريخ، والموضوع
        // العدد والتاريخ ممكن يكونون يمين (كتبنا) أو يسار (كتب الجهات الثانية): نكبّر الجهتين
        parts = await Promise.all([aiImageData(src), cropEnhance(src, [0.45, 0.06, 1, 0.34], 1800),
          cropEnhance(src, [0, 0.06, 0.55, 0.34], 1800), cropEnhance(src, [0, 0.2, 1, 0.52], 1800)]);
        g = await run('readBook', parts[0], cat, !!force, parts.slice(1));
      } finally { clearTimeout(slow); }
      if (!live() || done) return;
      if (!g.needOcr) {
        bkText(book, g.text || bkGetText(book));
        fill(g.fields, true);
        // صفحة مقلوبة؟ Gemini يقرأها بس نعدّل شكلها (بدون إعادة قراءة)
        if (g.rotated === 180 && !first.checked) { first.checked = true; flipBatch(first.batch); }
        return finish('ok', DONE_MSG);
      }
      // الذكية غير متاحة: القراءة العادية تملي الحقول، وإذا Gemini كان مزدحم بس نجربه مرة ثانية ويحسّن الحقول
      await startOcr();
      if (!live() || done) return;
      if (g.retry) {
        try {
          const g2 = await run('readBook', parts[0], cat, true, parts.slice(1));
          if (!live() || done) return;
          if (!g2.needOcr) { bkText(book, g2.text || bkGetText(book)); fill(g2.fields, true); gotAny = true; }
        } catch (e) {}
        if (!live() || done) return;
      }
      return finish(gotAny ? 'ok' : 'err', gotAny ? DONE_MSG : FAIL_MSG);
    }
    await startOcr();
    if (!live() || done) return;
    finish(gotAny ? 'ok' : 'err', gotAny ? DONE_MSG : FAIL_MSG);
  } catch (e) {
    if (!live() || done) return;
    // إذا فشلت الذكية نكمل بالعادية
    try { await startOcr(); } catch (e2) {}
    if (!live() || done) return;
    finish(gotAny ? 'ok' : 'err', gotAny ? DONE_MSG : FAIL_MSG);
  }
}

/** إيقاف القراءة: نتجاهل نتيجتها ويكمل الموظف يدوياً */
function stopOcr() {
  curBook().token = null;
  setOcrStatus('idle', '⏹ تم الإيقاف');
}
$('btnReocr').onclick = () => S.main[0] ? runOcr(true) : toast('أضف صفحة الكتاب أولاً');
/* ===================== الحفظ ===================== */
function b64ToBytes(b64) { const bin = atob(b64); const u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }

async function buildPdf(b) {
  if (!window.PDFLib) throw new Error('مكتبة إنشاء PDF لم تُحمّل، تحقق من الإنترنت');
  const doc = await PDFLib.PDFDocument.create();
  doc.setTitle(((b.snap || {}).title || (b.snap || {}).category || 'كتاب') + '');
  const pages = [...b.main, ...b.att];
  for (let i = 0; i < pages.length; i++) {
    busy(true, 'جاري إنشاء ملف PDF — صفحة ' + (i + 1) + ' من ' + pages.length);
    const img = await doc.embedJpg(b64ToBytes(pages[i].url.split(',')[1]));
    const w = 595.28, h = w * img.height / img.width;
    doc.addPage([w, h]).drawImage(img, { x: 0, y: 0, width: w, height: h });
  }
  return await doc.saveAsBase64();
}

/*
 * الحفظ في الخلفية: يُجهَّز ملف PDF لكل كتاب ثم يُرسل إلى Drive في الخلفية،
 * وتُفرَّغ الشاشة فوراً حتى تبدئي بالكتاب التالي بدون انتظار.
 */
const SAVEQ = []; let saving = false;
function payloadFor(b, pdf, first) {
  const s = b.snap || {}, t = v => String(v || '').trim();
  const noParties = CAT_FORM[s.category] && !CAT_FORM[s.category].parties;
  return {
    department: '', token: S.session ? S.session.token : '', category: s.category,
    number: normNum(s.number), date: (s.date || '').replace(/-/g, '/'), title: t(s.title),
    bookType: s.bookType || '', sender: noParties ? '' : t(s.sender), recipient: noParties ? '' : t(s.recipient),
    subject: t(s.title), notes: t(s.notes),
    pdfBase64: pdf, mainPages: b.main.length, attachmentPages: b.att.length, ocrText: s.ocrText || '', force: false,
    scanIds: first ? S.scanIds.slice() : []
  };
}
/** يحفظ كل الكتب: كل كتاب ملف PDF لوحده وسطر لوحده بقاعدة البيانات */
async function save() {
  snapBook(curBook());
  const list = S.books.filter(b => b.main.length);
  if (!list.length) return toast('أضف صفحات الكتاب أولاً');
  for (const b of list) {
    const bi = S.books.indexOf(b), tag = list.length > 1 ? ' للكتاب ' + (bi + 1) : '';
    if (!b.snap.category) { activateBook(bi); return toast('اختر الفئة' + tag + ' أولاً'); }
  }
  // بالسحب من السكانر: نبقي القسم والفئة للكتاب الجاي
  const keep = $('scanBar').style.display !== 'none' ? { dept: list[0].snap.dept, cat: list[0].snap.category } : null;
  $('btnSave').disabled = true;
  try {
    const jobs = [];
    for (const b of list) {
      const pdf = await buildPdf(b), s = b.snap;
      jobs.push({ p: payloadFor(b, pdf, !jobs.length), label: (plainNum(s.number) ? 'العدد ' + plainNum(s.number) : s.category) });
    }
    busy(false);
    SAVEQ.push(...jobs);
    clearAll(true);
    if (keep) {
      $('dept').value = keep.dept;
      S.category = keep.cat || '';
      document.querySelectorAll('.chip').forEach(c => c.classList.toggle('sel', c.textContent === S.category));
      applyCategoryForm(); updateSummary();
      swStat('📄 حطي الكتاب التالي بالسكانر واضغطي «سحب من السكانر».');
    }
    runQueue();
  } catch (e) {
    busy(false);
    showMsg('<h3>❌ تعذّر تجهيز الملف</h3><p>' + esc(e.message) + '</p><button class="btn b-gray" data-close>إغلاق</button>');
  } finally {
    $('btnSave').disabled = false;
  }
}
$('btnSave').onclick = () => save();

async function runQueue() {
  if (saving) return;
  saving = true; updateQueueChip();
  while (SAVEQ.length) {
    const job = SAVEQ[0]; updateQueueChip();
    try {
      const r = await run('saveRecord', job.p);
      SAVEQ.shift();
      if (r.duplicate) { askDuplicate(job, r); continue; }
      checkStorage(r.storage);
      // نجاح: بدون رسالة (الشريط الصغير يختفي وحده)
    } catch (e) {
      SAVEQ.shift();
      const n = notify(`❌ لم يُحفظ: <b>${esc(job.label)}</b><br><small>${esc(e.message)}</small><br><button class="btn b-orange" style="margin-top:6px;padding:6px 14px">🔁 إعادة المحاولة</button>`, 'err', 0);
      n.querySelector('button').onclick = () => { n.remove(); SAVEQ.push(job); runQueue(); };
    }
  }
  saving = false; updateQueueChip();
}
function askDuplicate(job, r) {
  const n = notify(`⚠️ <b>${esc(job.label)}</b> مؤرشف سابقاً (نفس الرقم والتاريخ والقسم والفئة).
    <a class="link" href="${esc(r.url)}" target="_blank">فتح النسخة المؤرشفة</a><br>
    <button class="btn b-orange" style="margin-top:6px;padding:6px 14px">حفظ على أي حال</button>
    <button class="btn b-gray" style="margin-top:6px;padding:6px 14px">إلغاء</button>`, 'err', 0);
  const [yes, no] = n.querySelectorAll('button');
  yes.onclick = () => { n.remove(); job.p.force = true; SAVEQ.push(job); runQueue(); };
  no.onclick = () => n.remove();
}
function updateQueueChip() {
  const n = SAVEQ.length;
  $('qChip').style.display = n ? 'flex' : 'none';
  $('qChip').innerHTML = `<span class="spin"></span> جاري حفظ ${n === 1 ? 'كتاب واحد' : n + ' كتب'} في Google Drive...`;
}
/** إشعار صغير في زاوية الشاشة. ms=0 يبقى حتى يُغلق */
function notify(html, cls, ms = 9000) {
  const d = document.createElement('div');
  d.className = 'note ' + (cls || '');
  d.innerHTML = '<span class="x" title="إغلاق">✖</span>' + html;
  d.querySelector('.x').onclick = () => d.remove();
  $('notes').prepend(d);
  if (ms) setTimeout(() => d.remove(), ms);
  return d;
}
window.addEventListener('beforeunload', e => { if (SAVEQ.length || saving) { e.preventDefault(); e.returnValue = ''; } });

function clearAll(skipConfirm) {
  S.books = [newBook()]; bindBook(0); S.scanIds = []; S.ocrText = ''; S.ocrCat = null; S.touched = {}; S._pdf = null;
  S.category = ''; $('dept').value = '';
  document.querySelectorAll('.chip').forEach(x => x.classList.remove('sel'));
  document.querySelectorAll('.modal').forEach(m => m.classList.remove('show'));
  ['fType', 'fNumber', 'fDate', 'fTitle', 'fSender', 'fRecipient', 'fNotes'].forEach(id => { $(id).value = ''; $(id).classList.remove('auto'); });
  setDateVal('fDate', ''); closePicker();
  applyCategoryForm();
  setOcrStatus('idle', 'ℹ️ أضف صفحات الكتاب وستُقرأ البيانات تلقائياً');
  renderGrids();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}
$('btnClear').onclick = () => {
  if (!hasPages()) return clearAll();
  showMsg(`<h3>مسح كل الصفحات والبيانات؟</h3><div class="btns" style="justify-content:flex-start">
    <button class="btn b-pink" id="btnYesClear">نعم، امسح</button><button class="btn b-gray" data-close>إلغاء</button></div>`);
  $('btnYesClear').onclick = () => { closeModal('mMsg'); clearAll(); };
};

/* ===================== البحث ===================== */
const SEARCH_HINT = '<div class="empty">🔎 اكتبي رقم الكتاب أو أي كلمة منه، أو اختاري الفئة أو التاريخ، ثم اضغطي «بحث»</div>';
function resetSearch() {
  ['sNumber', 'sTitle', 'sDept', 'sCat', 'sType', 'sFrom', 'sTo', 'sQuery'].forEach(id => $(id).value = '');
  ['sFrom', 'sTo'].forEach(id => setDateVal(id, ''));
  $('results').innerHTML = SEARCH_HINT;
  window.scrollTo({ top: 0 });
}
/** «2026/11/03» ← يُعرض من اليمين: 03/11/2026 */
function showDate(v) {
  const m = String(v || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? rtlNum(('0' + m[3]).slice(-2) + '/' + ('0' + m[2]).slice(-2) + '/' + m[1]) : (v || '—');
}
async function doSearch() {
  const box = $('results');
  box.innerHTML = '<div class="empty"><span class="spin"></span> جاري البحث...</div>';
  try {
    const d = v => v ? v.replace(/-/g, '/') : '';
    const from = d(getDateVal('sFrom')), to = d(getDateVal('sTo'));
    if (from && to && from > to) { box.innerHTML = '<div class="empty">⚠️ «من» لازم يكون قبل «إلى»</div>'; return; }
    let rows = await run('searchRecords', {
      token: S.session ? S.session.token : '', number: plainNum($('sNumber').value), date: '', title: $('sTitle').value,
      department: $('sDept').value, category: $('sCat').value, from, to, query: plainNum($('sQuery').value)
    });
    const type = $('sType').value;
    if (type) rows = rows.filter(r => r.bookType === type);
    if (!rows.length) { box.innerHTML = '<div class="empty">لا توجد نتائج</div>'; return; }
    const cats = (S.init && S.init.categories) || [];
    box.innerHTML = '<div class="rhead"><b>النتائج: ' + rows.length + (rows.length === 1 ? ' كتاب' : ' كتب') + '</b><span>الأحدث أولاً</span></div>' +
      '<div class="rtable"><table class="stable"><thead><tr><th>العدد</th><th>التاريخ</th><th>الموضوع</th><th>الفئة</th><th>النوع</th>' +
      '<th class="hide-sm">الجهة المرسلة</th><th class="hide-sm">المرفقات</th><th></th></tr></thead><tbody>' +
      rows.map(r => {
        const col = CAT_COLORS[Math.max(0, cats.indexOf(r.category)) % 5];
        return '<tr><td class="num">' + esc(rtlNum(r.number) || '—') + '</td><td class="num">' + esc(showDate(r.date)) + '</td>' +
          '<td class="ttl">' + esc(r.title || 'بدون موضوع') + '</td>' +
          '<td><span class="tag" style="background:' + col + '">' + esc(r.category) + '</span></td>' +
          '<td>' + esc(r.bookType || '—') + '</td><td class="hide-sm">' + esc(r.sender || '—') + '</td>' +
          '<td class="hide-sm">' + esc(r.attachmentPages || 0) + '</td>' +
          '<td style="white-space:nowrap"><a class="o" href="' + esc(r.url) + '" target="_blank">📂 فتح</a> <button class="obtn del" data-bd="' + rows.indexOf(r) + '" title="حذف الكتاب">🗑️</button></td></tr>';
      }).join('') + '</tbody></table></div>';
    box.querySelectorAll('[data-bd]').forEach(b => b.onclick = () => askDeleteBook(rows[b.dataset.bd], b.closest('tr')));
  } catch (e) {
    box.innerHTML = '<div class="empty">تعذّر البحث: ' + esc(e.message) + '</div>';
  }
}
$('btnSearch').onclick = doSearch;
['sQuery'].forEach(id => $(id).addEventListener('keydown', e => { if (e.key === 'Enter') doSearch(); }));
/* «من» و«إلى» ما يصيرون بعد تاريخ اليوم (تاريخ الحاسبة) */
function todayIso() { const t = new Date(), p = n => ('0' + n).slice(-2); return t.getFullYear() + '-' + p(t.getMonth() + 1) + '-' + p(t.getDate()); }
function noFuture(id, label) {
  const v = getDateVal(id);
  if (!v || v <= todayIso()) return true;
  setDateVal(id, todayIso());
  toast('⚠️ خطأ: تاريخ «' + label + '» بعد تاريخ اليوم — رجّعته لتاريخ اليوم', 5000);
  return false;
}
$('sFrom').addEventListener('change', () => { noFuture('sFrom', 'من'); setDateVal('sTo', getDateVal('sFrom')); });
$('sTo').addEventListener('change', () => noFuture('sTo', 'إلى'));
['sCat', 'sType'].forEach(id => $(id).addEventListener('change', () => { if ($('results').querySelector('table')) doSearch(); }));
$('btnSearchClear').onclick = resetSearch;

/* ===================== حذف كتاب من نتائج البحث ===================== */
function tokNow() { return S.session ? S.session.token : ''; }
function askDeleteBook(r, tr) {
  showMsg(`<h3>🗑️ حذف الكتاب؟</h3><p><b>${esc(rtlNum(r.number) || 'بدون رقم')}</b> — ${esc(r.title || 'بدون موضوع')}</p>
    <p class="hint2">ينمسح من قاعدة البيانات، وملف PDF يروح لسلة المهملات بالدرايف (تكدرين ترجعيه خلال 30 يوم).</p>
    <div class="btns" style="justify-content:flex-start"><button class="btn b-pink" id="btnBdYes">نعم، احذف</button><button class="btn b-gray" data-close>إلغاء</button></div>`);
  $('btnBdYes').onclick = async () => {
    closeModal('mMsg'); busy(true, 'جاري الحذف...');
    try {
      await run('deleteRecord', tokNow(), r.url);
      tr.remove();
      const left = document.querySelectorAll('#results tbody tr').length, h = document.querySelector('#results .rhead b');
      if (!left) $('results').innerHTML = '<div class="empty">لا توجد نتائج</div>';
      else if (h) h.textContent = 'النتائج: ' + left + (left === 1 ? ' كتاب' : ' كتب');
      toast('✅ تم حذف الكتاب');
    } catch (e) { showMsg('<h3>تعذّر الحذف</h3><p>' + esc(e.message) + '</p><button class="btn b-gray" data-close>حسناً</button>'); }
    finally { busy(false); }
  };
}

/* ===================== الأقسام ===================== */
const DEPT_COLORS = [['#4f46e5', '#e0e7ff'], ['#0891b2', '#cffafe'], ['#059669', '#d1fae5'], ['#b45309', '#fde9d7'], ['#db2777', '#fce7f3'], ['#7c3aed', '#ede9fe']];
const ICONS = {
  building: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" width="28" height="28"><rect x="5" y="3" width="14" height="18" rx="1.5"/><path d="M9 7h1M14 7h1M9 11h1M14 11h1M9 15h1M14 15h1M10.5 21v-3h3v3"/></svg>',
  folder: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>',
  pen: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20h4L19 9l-4-4L4 16z"/></svg>',
  trash: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/></svg>'
};
async function loadDepts() {
  $('deptGrid').innerHTML = '<div class="empty"><span class="spin"></span> جاري التحميل...</div>';
  try { renderDepts(await run('getDepartmentStats')); }
  catch (e) { $('deptGrid').innerHTML = '<div class="empty">تعذّر التحميل: ' + esc(e.message) + '</div>'; }
}
function renderDepts(list) {
  fillDeptSelects(list.map(d => d.name));
  if (!list.length) { $('deptGrid').innerHTML = '<div class="empty">لا توجد أقسام بعد — اضغط «إضافة قسم»</div>'; return; }
  const sum = k => list.reduce((n, d) => n + (+d[k] || 0), 0);
  const st = (c, v, t) => '<div class="dstat" style="--c:' + c + '"><b>' + v + '</b><span>' + t + '</span></div>';
  $('deptStats').innerHTML = st('#4f46e5', list.length, 'عدد الأقسام') + st('#7c3aed', sum('total'), 'كل الكتب') +
    st('#2563eb', sum('incoming'), 'وارد') + st('#0d9488', sum('outgoing'), 'صادر') + st('#64748b', sum('other'), 'أخرى');
  const pill = (v, c) => '<span class="pill ' + (+v ? c : 'z') + '">' + (+v ? v : '—') + '</span>';
  $('deptGrid').innerHTML = '<table class="dtable"><thead><tr><th class="idx">#</th><th>القسم</th><th class="n">الكتب</th>' +
    '<th class="n hide-sm">وارد</th><th class="n hide-sm">صادر</th><th class="n hide-sm">أخرى</th><th></th></tr></thead><tbody>' +
    list.map((d, i) => {
      const cc = DEPT_COLORS[i % DEPT_COLORS.length];
      return '<tr data-name="' + esc(d.name) + '"><td class="idx">' + (i + 1) + '</td>' +
        '<td><div class="dn" style="--c:' + cc[0] + ';--bg2:' + cc[1] + '"><span class="dot">' + ICONS.building + '</span>' + esc(d.name) + '</div></td>' +
        '<td class="n">' + pill(d.total, 't') + '</td><td class="n hide-sm">' + pill(d.incoming, 'i') + '</td>' +
        '<td class="n hide-sm">' + pill(d.outgoing, 'o') + '</td><td class="n hide-sm">' + pill(d.other, 'x') + '</td>' +
        '<td><div class="dacts">' +
        '<button class="obtn ic" data-pw="' + i + '" title="تغيير الباسوورد">🔑</button>' +
        '<button class="obtn ic" data-edit="' + i + '" title="تعديل الاسم">' + ICONS.pen + '</button>' +
        '<button class="obtn ic del" data-del="' + i + '" title="حذف القسم">' + ICONS.trash + '</button></div></td></tr>';
    }).join('') + '</tbody></table>';
  filterDepts();
  $('deptGrid').querySelectorAll('[data-view]').forEach(b => b.onclick = () => {
    const name = list[b.dataset.view].name;
    openView('pSearch'); $('sDept').value = name; doSearch();
  });
  $('deptGrid').querySelectorAll('[data-edit]').forEach(b => b.onclick = () => deptDialog(list[b.dataset.edit].name));
  $('deptGrid').querySelectorAll('[data-pw]').forEach(b => b.onclick = () => pwDialog(list[b.dataset.pw].name));
  $('deptGrid').querySelectorAll('[data-del]').forEach(b => b.onclick = () => {
    const d = list[b.dataset.del];
    if (d.total) return showMsg(`<h3>لا يمكن حذف «${esc(d.name)}»</h3><p>القسم فيه ${d.total} كتاب مؤرشف. يمكنك تغيير اسمه بدلاً من الحذف.</p><button class="btn b-gray" data-close>حسناً</button>`);
    showMsg(`<h3>حذف قسم «${esc(d.name)}»؟</h3><div class="btns" style="justify-content:flex-start">
      <button class="btn b-pink" id="btnDelYes">نعم، احذف</button><button class="btn b-gray" data-close>إلغاء</button></div>`);
    $('btnDelYes').onclick = () => deptAction('deleteDepartment', [S.adminTok, d.name], 'تم حذف القسم');
  });
}
function deptDialog(oldName) {
  showMsg(`<h3>${oldName ? 'تعديل اسم القسم' : 'إضافة قسم جديد'}</h3>
    <label for="dName">اسم القسم</label><input type="text" id="dName" value="${esc(oldName || '')}">
    ${oldName ? '' : '<label for="dPw" style="margin-top:10px">باسوورد القسم</label><input type="password" id="dPw" autocomplete="new-password">'}
    ${oldName ? '<p class="hint2">سيتغيّر الاسم في كل الكتب المؤرشفة لهذا القسم وفي مجلده في Drive.</p>' : ''}
    <div class="btns" style="justify-content:flex-start;margin-top:14px"><button class="btn b-indigo" id="btnDeptOk">💾 حفظ</button><button class="btn b-gray" data-close>إلغاء</button></div>`);
  const inp = $('dName'); inp.focus(); inp.select();
  const ok = () => {
    const v = inp.value.trim(); if (!v) return inp.focus();
    if (!oldName && ($('dPw').value || '').length < 4) { toast('الباسوورد لازم يكون 4 أحرف أو أرقام على الأقل'); return $('dPw').focus(); }
    oldName ? deptAction('renameDepartment', [S.adminTok, oldName, v], 'تم تعديل اسم القسم') : deptAction('addDepartment', [S.adminTok, v, $('dPw').value], 'تمت إضافة القسم');
  };
  $('btnDeptOk').onclick = ok;
  inp.addEventListener('keydown', e => { if (e.key === 'Enter') ok(); });
}
async function deptAction(fn, args, okMsg) {
  closeModal('mMsg'); busy(true, 'جاري الحفظ...');
  try { renderDepts(await run(fn, ...args)); toast('✅ ' + okMsg); }
  catch (e) { showMsg('<h3>تعذّر التنفيذ</h3><p>' + esc(e.message) + '</p><button class="btn b-gray" data-close>حسناً</button>'); }
  finally { busy(false); }
}
$('btnAddDept').onclick = () => deptDialog('');
/** بحث سريع بأسماء الأقسام */
function filterDepts() {
  const q = ($('deptFilter').value || '').trim();
  let n = 0, all = 0;
  document.querySelectorAll('#deptGrid tbody tr').forEach(tr => {
    const ok = !q || tr.dataset.name.indexOf(q) >= 0;
    tr.style.display = ok ? '' : 'none'; all++; if (ok) n++;
  });
  $('deptCount').textContent = q ? n + ' من ' + all + ' قسم' : all + ' قسم';
}
$('deptFilter').addEventListener('input', filterDepts);

/* ===================== القراءة الذكية ===================== */
function showGemini(g) {
  S.gemini = g;
  $('gmKey').value = '';
  $('gmKey').placeholder = g.hasKey ? 'المفتاح المحفوظ: ' + g.keyHint + ' (للتغيير الصقي مفتاحاً جديداً)' : 'الصقي المفتاح هنا';
  $('gmStatus').textContent = g.hasKey && g.on ? '✅ القراءة الذكية تعمل' : '⚪ لا يوجد مفتاح — تُستخدم القراءة العادية';
  $('gmStatus').style.color = g.hasKey && g.on ? 'var(--green)' : 'var(--muted)';
}
/** حفظ المفتاح = تفعيل تلقائي + فحص أنه يعمل */
$('btnGmSave').onclick = async () => {
  const key = $('gmKey').value.trim();
  if (!key) return toast('الصقي المفتاح أولاً');
  busy(true, 'جاري حفظ المفتاح والتأكد منه...');
  try {
    showGemini(await run('saveGeminiSettings', { key, on: true }));
    const r = await run('testGemini');
    showGemini(await run('getGeminiStatus'));
    showMsg(`<h3>✅ تم الحفظ والمفتاح يعمل</h3><p>القراءة الذكية مفعّلة الآن لكل المستخدمين، ولا تحتاجين تعيدين هذه الخطوة.</p><button class="btn b-gray" data-close>حسناً</button>`);
  } catch (e) {
    showMsg(`<h3>⚠️ تم حفظ المفتاح لكنه لا يعمل</h3><p>${esc(e.message)}</p><p class="hint2">البرنامج سيستمر بالقراءة العادية لحين حل المشكلة.</p><button class="btn b-gray" data-close>حسناً</button>`);
  } finally { busy(false); }
};

/* ===================== إعدادات السكانر ===================== */
/* ===================== أجهزة السكانر (من برنامج السكانر على هذه الحاسبة) ===================== */
const SRC_NAMES = { feeder: 'الملقّم ADF (كل الأوراق)', duplex: 'الملقّم — الوجهين', flatbed: 'زجاج السكانر (صفحة وحدة)' };
const MODE_NAMES = { color: 'ملون', gray: 'رمادي', bw: 'أبيض وأسود' };
let SC = { devices: [], prefs: {} };
function loadSettingsForm() {}
function scOpt(v, t, sel) { return '<option value="' + esc(v) + '"' + (String(v) === String(sel) ? ' selected' : '') + '>' + esc(t) + '</option>'; }
function renderScanners() {
  const box = $('scList');
  if (!SC.devices.length) { box.innerHTML = '<div class="empty">ما لكيت أي سكانر مربوط بهاي الحاسبة. تأكدي إنه شغّال ومربوط بالـ USB، واضغطي «قراءة السكانرات».</div>'; return; }
  const chosen = SC.prefs.device && SC.devices.some(d => d.id === SC.prefs.device) ? SC.prefs.device : SC.devices[0].id;
  box.innerHTML = SC.devices.map((d, i) => {
    const c = d.caps || {}, per = ((SC.prefs.perDevice || {})[d.id]) || {};
    const srcs = c.sources || ['feeder', 'flatbed'], dpis = c.dpis || [150, 200, 300, 400, 600];
    const src = srcs.indexOf(per.source) >= 0 ? per.source : srcs[0];
    const dpi = per.dpi && dpis.indexOf(+per.dpi) >= 0 ? per.dpi : (dpis.indexOf(300) >= 0 ? 300 : dpis[dpis.length - 1]);
    return '<div class="scdev' + (d.id === chosen ? ' on' : '') + '" data-i="' + i + '">' +
      '<label class="scname"><input type="radio" name="scdev" value="' + i + '"' + (d.id === chosen ? ' checked' : '') + '> 🖨️ ' + esc(d.name) +
      (d.id === chosen ? ' <span class="tag" style="background:var(--green)">السكانر المستعمل</span>' : '') + '</label>' +
      (c.error ? '<div class="hint2" style="color:var(--red)">⚠ ' + esc(c.error) + '</div>' : '') +
      '<div class="row" style="margin-top:10px">' +
      '<div><label>مصدر الورق</label><select data-k="source">' + srcs.map(v => scOpt(v, SRC_NAMES[v] || v, src)).join('') + '</select></div>' +
      '<div><label>الألوان</label><select data-k="mode">' + Object.keys(MODE_NAMES).map(v => scOpt(v, MODE_NAMES[v], per.mode || 'color')).join('') + '</select></div>' +
      '<div><label>الدقة (DPI)</label><select data-k="dpi">' + dpis.map(v => scOpt(v, v + (v === 300 ? ' (المفضّلة للقراءة)' : ''), dpi)).join('') + '</select></div>' +
      '</div></div>';
  }).join('');
  box.querySelectorAll('input[name=scdev]').forEach(r => r.onchange = () => {
    SC.prefs.device = SC.devices[+r.value].id; scCollect(); renderScanners();
  });
}
/** نقرأ اختيارات كل جهاز من الشاشة */
function scCollect() {
  const per = SC.prefs.perDevice = SC.prefs.perDevice || {};
  document.querySelectorAll('#scList .scdev').forEach(el => {
    const d = SC.devices[+el.dataset.i], o = {};
    el.querySelectorAll('select').forEach(s => o[s.dataset.k] = s.dataset.k === 'dpi' ? +s.value : s.value);
    per[d.id] = o;
  });
  const r = document.querySelector('#scList input[name=scdev]:checked');
  if (r) SC.prefs.device = SC.devices[+r.value].id;
}
async function loadScanners() {
  $('scList').innerHTML = '<div class="empty"><span class="spin"></span> جاري قراءة السكانرات المربوطة...</div>';
  try {
    await agPing(4000);
    const r = await agFetch('/api/devices?caps=1', undefined, 60000);
    SC = { devices: r.devices || [], prefs: r.prefs || {} };
    renderScanners();
  } catch (e) {
    $('scList').innerHTML = e.noAgent
      ? '<div class="empty">برنامج السكانر مو شغّال على هاي الحاسبة، أو المتصفح منع الوصول إله.<br>' +
        '<button class="obtn" id="btnScWin" style="margin-top:10px">🖨️ فتح إعدادات السكانر بنافذة صغيرة</button></div>'
      : '<div class="empty">⚠ ' + esc(e.message) + '</div>';
    if ($('btnScWin')) $('btnScWin').onclick = () => window.open(AG.base + '/', 'arsheefScanner', 'width=900,height=650');
  }
}
$('btnScRead').onclick = loadScanners;
$('btnDeptName').onclick = async () => {
  busy(true, 'جاري الحفظ...');
  try {
    const r = await run('saveAccount', S.session ? S.session.token : '', $('stDeptName').value, $('stUser').value, $('stPw').value);
    S.init.deptName = r.dept; S.init.appUser = r.user; lsSet('deptName', r.dept); $('stPw').value = '';
    if (r.token) { lsSet('sessTok', r.token); S.init.authSet = true; }       // أول حفظ: من هسه تطلع شاشة الدخول
    applySession({ dept: r.dept, token: (S.session && S.session.token) || r.token, exp: (S.session && S.session.exp) || r.exp });
    toast('✅ تم الحفظ');
  } catch (e) { toast('تعذّر الحفظ: ' + e.message, 5000); } finally { busy(false); }
};
$('btnScSave').onclick = async () => {
  if (!SC.devices.length) return toast('اقري السكانرات أولاً');
  scCollect();
  busy(true, 'جاري حفظ إعدادات السكانر...');
  try { SC.prefs = await agFetch('/api/prefs', { device: SC.prefs.device, perDevice: SC.prefs.perDevice }); renderScanners(); toast('✅ تم حفظ إعدادات السكانر'); }
  catch (e) { toast('تعذّر الحفظ: ' + (e.noAgent ? 'برنامج السكانر مو شغّال' : e.message), 5000); }
  finally { busy(false); }
};


/* ===================== النسخ الاحتياطي ===================== */
function fmtSize(b) { b = +b || 0; if (b < 1024) return b + ' B'; if (b < 1048576) return (b / 1024).toFixed(1) + ' KB'; if (b < 1073741824) return (b / 1048576).toFixed(1) + ' MB'; return (b / 1073741824).toFixed(2) + ' GB'; }
let BK = null;
function showBackupInfo(info) {
  BK = info;
  $('bkBooks').textContent = info.books; $('bkAtt').textContent = info.attachments;
  $('bkSize').textContent = fmtSize(info.sizeBytes); $('bkDepts').textContent = info.departments;
  $('bkLast').textContent = info.backups.length ? info.backups[0].date : 'لا توجد';
  $('bkAuto').checked = !!info.autoWeekly;
}
async function loadBackupInfo() {
  ['bkBooks', 'bkAtt', 'bkSize', 'bkDepts', 'bkLast'].forEach(id => $(id).textContent = '…');
  try { showBackupInfo(await run('getBackupInfo')); } catch (e) { $('bkLast').textContent = 'تعذّر التحميل'; }
}
$('btnBackup').onclick = async () => {
  busy(true, 'جاري إنشاء نسخة احتياطية...');
  try {
    const r = await run('createBackup');
    busy(false);
    showMsg(`<h3>✅ تم إنشاء النسخة الاحتياطية</h3><p>${esc(r.name)}</p>
      <div class="btns" style="justify-content:flex-start">
        <a class="btn b-indigo" href="${esc(r.xlsxUrl)}" target="_blank" style="text-decoration:none">⬇️ تنزيل على الحاسبة (Excel)</a>
        <a class="obtn" href="${esc(r.url)}" target="_blank" style="text-decoration:none">فتح النسخة</a>
        <button class="btn b-gray" data-close>إغلاق</button></div>
      <p class="hint2">يُنصح بتنزيل نسخة أسبوعياً وحفظها على قرص خارجي.</p>`);
    loadBackupInfo();
  } catch (e) { busy(false); toast('تعذّر إنشاء النسخة: ' + e.message, 5000); }
};
$('btnRestore').onclick = () => {
  if (!BK) return toast('انتظر تحميل المعلومات...');
  if (!BK.backups.length) return showMsg('<h3>لا توجد نسخ احتياطية بعد</h3><p>أنشئ نسخة أولاً.</p><button class="btn b-gray" data-close>حسناً</button>');
  showMsg(`<h3>⬆️ استعادة نسخة احتياطية</h3><p class="hint2">يرجع سجل الكتب والأقسام كما كان وقت النسخة. سيأخذ البرنامج نسخة من الوضع الحالي أولاً حتى لا يضيع شيء.</p>
    <div class="bk-list">${BK.backups.map((b, i) => `<div class="bk"><div><b>${esc(b.date)}</b><br><small>${esc(b.name)}</small></div>
      <button class="btn b-indigo" data-rs="${i}">استعادة</button></div>`).join('')}</div>
    <button class="btn b-gray" data-close>إلغاء</button>`);
  document.querySelectorAll('[data-rs]').forEach(b => b.onclick = () => {
    const bk = BK.backups[b.dataset.rs];
    showMsg(`<h3>تأكيد الاستعادة</h3><p>استعادة نسخة <b>${esc(bk.date)}</b>؟ الكتب المؤرشفة بعد هذا التاريخ ستختفي من السجل (ملفاتها تبقى في Drive، والوضع الحالي يُحفظ كنسخة).</p>
      <div class="btns" style="justify-content:flex-start"><button class="btn b-pink" id="btnRsYes">نعم، استعد</button><button class="btn b-gray" data-close>إلغاء</button></div>`);
    $('btnRsYes').onclick = async () => {
      closeModal('mMsg'); busy(true, 'جاري الاستعادة...');
      try { showBackupInfo(await run('restoreBackup', bk.id)); const g = await run('getInitData'); fillDeptSelects(g.departments); toast('✅ تمت الاستعادة'); }
      catch (e) { showMsg('<h3>تعذّرت الاستعادة</h3><p>' + esc(e.message) + '</p><button class="btn b-gray" data-close>حسناً</button>'); }
      finally { busy(false); }
    };
  });
};
$('bkAuto').onchange = async e => {
  const on = e.target.checked;
  try { await run('setAutoBackup', on); toast(on ? '✅ تم تفعيل النسخ الأسبوعي' : 'تم إيقاف النسخ الأسبوعي'); }
  catch (err) { e.target.checked = !on; toast('تعذّر التغيير: ' + err.message, 5000); }
};

/* ===================== رسم قاعة الأرشيف (الواجهة الرئيسية) ===================== */
function drawHall() {
  const svg = $('homeArt'); if (!svg || svg.childNodes.length) return;
  let seed = 7; const rnd = (a, b) => { seed = (seed * 16807) % 2147483647; return a + (b - a) * ((seed - 1) / 2147483646); };
  const cx = 400, cy = 150, f = 270, P = (X, Y, Z) => [cx + f * X / Z, cy + f * Y / Z];
  const hx = c => [1, 3, 5].map(i => parseInt(c.slice(i, i + 2), 16));
  const mix = (c1, c2, t) => { const a = hx(c1), b = hx(c2); return 'rgb(' + a.map((v, i) => Math.round(v + (b[i] - v) * t)).join(',') + ')'; };
  const fog = (c, Z) => mix(c, '#dbe4ff', Math.pow(Math.min(1, Math.max(0, (Z - 1.5) / 17)), 0.9));
  const out = [];
  const poly = (pts, fill, extra) => out.push('<polygon points="' + pts.map(p => Math.round(p[0]) + ',' + Math.round(p[1])).join(' ') + '" fill="' + fill + '"' + (extra || '') + '/>');
  out.push(`<defs>
<radialGradient id="hBg" cx=".5" cy=".47" r=".7"><stop offset="0" stop-color="#eef2ff"/><stop offset=".18" stop-color="#a5b4fc"/><stop offset=".5" stop-color="#312e81"/><stop offset="1" stop-color="#0b1020"/></radialGradient>
<linearGradient id="hFloor" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#c7d2fe"/><stop offset=".25" stop-color="#475569"/><stop offset="1" stop-color="#0f172a"/></linearGradient>
<linearGradient id="hCeil" x1="0" y1="1" x2="0" y2="0"><stop offset="0" stop-color="#94a3b8"/><stop offset=".3" stop-color="#1e293b"/><stop offset="1" stop-color="#020617"/></linearGradient>
<radialGradient id="hGlow" cx=".5" cy=".5" r=".5"><stop offset="0" stop-color="#fff" stop-opacity=".95"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></radialGradient>
<linearGradient id="hVig" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#020617" stop-opacity=".35"/><stop offset=".3" stop-color="#020617" stop-opacity="0"/><stop offset=".75" stop-color="#020617" stop-opacity="0"/><stop offset="1" stop-color="#020617" stop-opacity=".55"/></linearGradient>
<clipPath id="hClip"><rect width="800" height="320" rx="22"/></clipPath></defs><g clip-path="url(#hClip)"><rect width="800" height="320" fill="url(#hBg)"/>`);
  const XL = -2.6, XR = 2.6, YT = -1.55, YB = 1.25, Z0 = 0.9, Z1 = 26;
  poly([P(XL, YT, Z0), P(XR, YT, Z0), P(XR, YT, Z1), P(XL, YT, Z1)], 'url(#hCeil)');
  poly([P(XL, YB, Z0), P(XR, YB, Z0), P(XR, YB, Z1), P(XL, YB, Z1)], 'url(#hFloor)');
  const line = (a, b, o) => out.push(`<line x1="${a[0] | 0}" y1="${a[1] | 0}" x2="${b[0] | 0}" y2="${b[1] | 0}" stroke="#e0e7ff" stroke-opacity="${o}"/>`);
  [-1.8, -0.9, 0, 0.9, 1.8].forEach(X => line(P(X, YB, Z0), P(X, YB, Z1), .12));
  [1.2, 1.6, 2.2, 3, 4, 5.5, 7.5, 10, 14].forEach(Z => line(P(XL, YB, Z), P(XR, YB, Z), .1));
  [1.5, 2.2, 3.2, 4.6, 6.5, 9, 12.5, 17].forEach(Z => poly([P(-.35, YT + .01, Z), P(.35, YT + .01, Z), P(.35, YT + .01, Z + .35), P(-.35, YT + .01, Z + .35)], '#f8fafc', ` opacity="${(0.95 - Z / 40).toFixed(2)}"`));
  const PAL = ['#1e3a8a', '#0f766e', '#7f1d1d', '#9a3412', '#334155', '#3730a3', '#155e75', '#1e40af', '#4c1d95', '#713f12'];
  const shelves = [[-1.48, -1.0], [-0.95, -0.47], [-0.42, 0.06], [0.11, 0.59], [0.64, 1.12]];
  const wall = (X, side) => {
    poly([P(X, YT, Z0), P(X, YB, Z0), P(X, YB, Z1), P(X, YT, Z1)], '#0f172a');
    shelves.forEach(([y0, y1]) => {
      let Z = Z0;
      while (Z < 19) {
        const w = rnd(.11, .2), h = (y1 - y0) * rnd(.82, .97), c = fog(PAL[Math.floor(rnd(0, PAL.length))], Z), yt = y1 - h;
        poly([P(X, yt, Z), P(X, y1, Z), P(X, y1, Z + w), P(X, yt, Z + w)], c);
        if (Z < 6) {
          const lz = Z + w * .25, lw = w * .5;
          poly([P(X, yt + h * .18, lz), P(X, yt + h * .34, lz), P(X, yt + h * .34, lz + lw), P(X, yt + h * .18, lz + lw)], fog('#e2e8f0', Z), ' opacity=".85"');
          poly([P(X, yt + h * .62, lz + lw * .3), P(X, yt + h * .72, lz + lw * .3), P(X, yt + h * .72, lz + lw * .7), P(X, yt + h * .62, lz + lw * .7)], fog('#0b1020', Z), ' opacity=".6"');
        }
        Z += w + rnd(.004, .02);
      }
      const d = side < 0 ? .2 : -.2;
      poly([P(X, y1, Z0), P(X + d, y1, Z0), P(X + d, y1, Z1), P(X, y1, Z1)], '#94a3b8', ' opacity=".9"');
    });
    for (let Z = 1; Z < 18; Z += 1.4) poly([P(X, YT, Z), P(X, YB, Z), P(X, YB, Z + .06), P(X, YT, Z + .06)], fog('#64748b', Z));
  };
  wall(XL, -1); wall(XR, 1);
  out.push(`<ellipse cx="${cx}" cy="${cy}" rx="120" ry="80" fill="url(#hGlow)"/>`);
  for (let k = 0; k < 18; k++) out.push(`<rect x="${rnd(250, 550) | 0}" y="${rnd(60, 250) | 0}" width="${rnd(10, 40) | 0}" height="1.6" rx=".8" fill="#a5f3fc" opacity="${rnd(.15, .45).toFixed(2)}"/>`);
  out.push('<rect width="800" height="320" fill="url(#hVig)"/></g>');
  svg.innerHTML = out.join('');
}
/* صورة الواجهة: من المتصفح إذا محفوظة، وإلا تنجلب مرة وحدة من Code.gs */
const BANNER_KEY = 'homeBanner_v3';
(function () {
  const c = lsGet(BANNER_KEY);
  if (c) { $('homeArt').src = c; return; }
  run('getBanner').then(src => { if (src) { $('homeArt').src = src; lsSet(BANNER_KEY, src); } }).catch(() => {});
})();

/* بدون اقتراحات المتصفح (الكلمات القديمة اللي تنزل جوّا الحقل) */
document.querySelectorAll('input[type=text],textarea').forEach(el => { el.setAttribute('autocomplete', 'off'); el.setAttribute('autocorrect', 'off'); });
window.__appReady = true;
init();
