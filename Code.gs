/**
 * نظام الأرشفة الإلكترونية - الجزء الخلفي (Google Apps Script)
 * الخزن: Google Drive  |  قاعدة البيانات: Google Sheets  |  القراءة التلقائية: Google OCR
 * الإصدار 10
 */

const APP_NAME = 'الأرشيف الإلكتروني';
const ROOT_FOLDER_NAME = 'الأرشيف الإلكتروني';
const DB_NAME = 'قاعدة بيانات الأرشيف';
const RECORDS_SHEET = 'سجل الأرشيف';
const SETTINGS_SHEET = 'الإعدادات';
const ROW_HEIGHT = 28;

const CATEGORIES = ['كتب رسمية', 'أوامر إدارية', 'مذكرات داخلية', 'إضبارات العقود', 'أخرى'];
// أقسام الشركة حسب النظام الداخلي للشركة رقم (10) لسنة 2013 (من ملف «الاقسام.xlsx»)
const COMPANY_DEPARTMENTS = [
  'قسم المشاريع', 'قسم التخطيط والمتابعة', 'قسم هندسة الإنتاج', 'قسم الشؤون الإدارية والموارد البشرية',
  'قسم الشؤون القانونية', 'قسم التدقيق والرقابة الداخلية', 'قسم الشؤون المالية', 'قسم الشؤون التجارية',
  'قسم الصيانة', 'قسم إدارة الجودة', 'قسم تقنية المعلومات', 'قسم البحث والتطوير',
  'قسم المختبرات والفحص الهندسي', 'قسم البيئة والسلامة المهنية', 'قسم المصاعد', 'المدرسة العراقية للحام',
  'قسم العلاقات والإعلام', 'قسم المحولات', 'قسم الاستثمار', 'مكتب المدير العام', 'معاون المدير العام'
];
const DEFAULT_DEPARTMENTS = COMPANY_DEPARTMENTS;
const PREV_DEFAULT_DEPARTMENTS = ['الإدارة العامة', 'الموارد البشرية', 'الحسابات والمالية', 'القانونية', 'المشتريات', 'تقنية المعلومات'];
const OLD_DEFAULT_DEPARTMENTS = ['الإدارة العامة', 'القسم المالي', 'القسم القانوني', 'الموارد البشرية', 'القسم الهندسي', 'قسم المشتريات'];
const COMPANY_NAME = 'الشركة العامة للفحص والتأهيل الهندسي';
const COMPANY_KEYS = /(?:ال|لل)فحص\s*و\s*(?:ال)?ت[أا]هيل|Engineering\s+Inspection/i;   // للتعرف على الكتب الصادرة منا
const BOOK_TYPES = ['وارد', 'صادر', 'أخرى'];
const BACKUP_FOLDER = 'النسخ الاحتياطية';
const MAX_BACKUPS = 30;

const HEADERS = ['التسلسل', 'تاريخ الأرشفة', 'القسم', 'الفئة', 'رقم الكتاب', 'تاريخ الكتاب',
  'موضوع الكتاب', 'الجهة المرسلة', 'الجهة المرسل إليها', 'نوع الكتاب', 'عدد المرفقات', 'اسم الملف', 'رابط الملف', 'ملاحظات', 'المؤرشِف'];
// أعمدة كانت في الإصدار السابق وتُحذف تلقائياً من قاعدة البيانات
const REMOVED_COLUMNS = ['الموضوع', 'عدد صفحات الكتاب', 'النص المستخرج'];
const COL = {}; HEADERS.forEach((h, i) => COL[h] = i);

/* ===================== فتح التطبيق ===================== */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * شغّلها من المحرّر: تنشئ المجلد وقاعدة البيانات أول مرة،
 * وتصلّح قاعدة بيانات موجودة (العناوين، ارتفاع الصفوف، الخطوط).
 */
function setup() {
  const root = getRoot_();
  const ss = getDb_();
  const sh = ss.getSheetByName(RECORDS_SHEET);
  migrateSheet_(sh);
  formatRecordsSheet_(sh, true);
  importCompanyDepartments_(ss);
  Logger.log('مجلد الأرشيف: ' + root.getUrl());
  Logger.log('قاعدة البيانات: ' + ss.getUrl());
}

/* ===================== التهيئة ===================== */

function getRoot_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ROOT_ID');
  // إذا المجلد انمسح (صار بسلة المهملات) نسوي واحد جديد
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  ['DB_ID', 'SCAN_INBOX_ID'].forEach(k => props.deleteProperty(k));
  clearFolderCache_();
  const folder = DriveApp.createFolder(ROOT_FOLDER_NAME);
  props.setProperty('ROOT_ID', folder.getId());
  return folder;
}

function getDb_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('DB_ID');
  // إذا قاعدة البيانات انمسحت (بسلة المهملات) نسوي وحدة جديدة فارغة
  if (id) { try { if (!DriveApp.getFileById(id).isTrashed()) return SpreadsheetApp.openById(id); } catch (e) {} }

  const ss = SpreadsheetApp.create(DB_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(getRoot_());
  const sh = ss.getSheets()[0];
  sh.setName(RECORDS_SHEET);
  formatRecordsSheet_(sh, true);

  const st = ss.insertSheet(SETTINGS_SHEET);
  st.setRightToLeft(true);
  st.getRange(1, 1, 1, 2).setValues([['الأقسام', 'ملاحظة']]).setFontWeight('bold')
    .setBackground('#7c3aed').setFontColor('#ffffff');
  st.getRange(2, 1, DEFAULT_DEPARTMENTS.length, 1).setValues(DEFAULT_DEPARTMENTS.map(d => [d]));
  st.getRange(2, 2).setValue('أضف أو احذف أسماء الأقسام في العمود (أ) وستظهر تلقائياً في التطبيق');
  st.setColumnWidth(1, 220); st.setColumnWidth(2, 420);

  props.setProperty('DB_ID', ss.getId());
  return ss;
}

/** تنسيق ورقة السجل: العناوين، عدم التفاف النص، ارتفاع ثابت للصفوف */
function formatRecordsSheet_(sh, full) {
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setFontFamily('Times New Roman').setFontSize(12)
    .setBackground('#0f766e').setFontColor('#ffffff').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  if (!full) return;
  const rows = sh.getMaxRows();
  const all = sh.getRange(1, 1, rows, HEADERS.length);
  all.setFontFamily('Times New Roman').setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setVerticalAlignment('middle');
  [COL['رقم الكتاب'], COL['تاريخ الكتاب']].forEach(c => sh.getRange(2, c + 1, rows - 1, 1).setNumberFormat('@'));
  sh.setRowHeightsForced(1, rows, ROW_HEIGHT);
  sh.setColumnWidths(1, HEADERS.length, 140);
  sh.setColumnWidth(COL['التسلسل'] + 1, 70);
  sh.setColumnWidth(COL['موضوع الكتاب'] + 1, 260);
  sh.setColumnWidth(COL['رابط الملف'] + 1, 220);
}

/** يحذف أعمدة الإصدار السابق (الموضوع، عدد صفحات الكتاب، النص المستخرج) مع بياناتها */
function removeOldColumns_(sh) {
  const lastCol = sh.getLastColumn();
  if (!lastCol) return;
  const head = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  for (let c = head.length - 1; c >= 0; c--) {
    if (REMOVED_COLUMNS.includes(String(head[c]).trim())) sh.deleteColumn(c + 1);
  }
}

/** يتأكد أن صف العناوين سليم (لو انمسح بالغلط يرجعه) */
function ensureHeaders_(sh) {
  const cur = sh.getRange(1, 1, 1, HEADERS.length).getDisplayValues()[0];
  if (cur.join('|') !== HEADERS.join('|')) { migrateSheet_(sh); formatRecordsSheet_(sh, false); }
}

/** ترقية قاعدة بيانات من إصدار سابق دون فقدان البيانات */
function migrateSheet_(sh) {
  removeOldColumns_(sh);
  const head = () => sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0].map(h => String(h).trim());
  // «عنوان الكتاب» صار «موضوع الكتاب» (حقل واحد للموضوع)
  { const hh = head(), k = hh.indexOf('عنوان الكتاب'); if (k >= 0 && hh.indexOf('موضوع الكتاب') < 0) sh.getRange(1, k + 1).setValue('موضوع الكتاب'); }
  // عمود «الجهة» القديم كان يحمل الجهة المرسل إليها
  let h = head(), i = h.indexOf('الجهة');
  if (i >= 0 && h.indexOf('الجهة المرسل إليها') < 0) sh.getRange(1, i + 1).setValue('الجهة المرسل إليها');
  h = head(); i = h.indexOf('الجهة المرسل إليها');
  if (i >= 0 && h.indexOf('الجهة المرسلة') < 0) { sh.insertColumnBefore(i + 1); sh.getRange(1, i + 1).setValue('الجهة المرسلة'); }
  // أي عمود جديد غير موجود يُضاف في مكانه الصحيح
  HEADERS.forEach((name, idx) => {
    h = head();
    if (h.indexOf(name) >= 0) return;
    if (idx < h.length && h[idx]) sh.insertColumnBefore(idx + 1);
    sh.getRange(1, idx + 1).setValue(name);
  });
}

/** مجلد فرعي مع حفظ رقمه لتسريع المرات القادمة */
function getFolderPath_(names) {
  const props = PropertiesService.getScriptProperties();
  const key = 'F_' + names.join('>');
  const cached = props.getProperty(key);
  if (cached) { try { const f = DriveApp.getFolderById(cached); if (!f.isTrashed()) return f; } catch (e) {} }
  let folder = getRoot_();
  names.forEach(n => {
    const it = folder.getFoldersByName(n);
    folder = it.hasNext() ? it.next() : folder.createFolder(n);
  });
  props.setProperty(key, folder.getId());
  return folder;
}

function getDepartments_(ss) {
  const st = (ss || getDb_()).getSheetByName(SETTINGS_SHEET);
  const last = st.getLastRow();
  if (last < 2) return [];
  return st.getRange(2, 1, last - 1, 1).getDisplayValues().map(r => r[0].trim()).filter(Boolean);
}

function writeDepartments_(ss, list) {
  const st = ss.getSheetByName(SETTINGS_SHEET);
  const last = Math.max(st.getLastRow(), 2);
  st.getRange(2, 1, last - 1, 1).clearContent();
  if (list.length) st.getRange(2, 1, list.length, 1).setValues(list.map(d => [d]));
}

/** صادر إذا كانت شركتنا هي المرسلة، وارد إذا كانت هي المرسل إليها أو الجهة المرسلة خارجية */
function guessType_(sender, recipient) {
  if (COMPANY_KEYS.test(sender || '')) return 'صادر';
  if (COMPANY_KEYS.test(recipient || '') || sender) return 'وارد';
  return 'أخرى';
}

function getInitData(token) {
  const ss = getDb_();
  try { importCompanyDepartments_(ss); } catch (e) {}   // إضافة أقسام الشركة تلقائياً (مرة واحدة) حتى لو لم يُشغَّل setup
  try { fixOldNumbers_(ss); } catch (e) {}
  return {
    categories: CATEGORIES,
    bookTypes: BOOK_TYPES,
    settings: getSettings(),
    gemini: getGeminiStatus(),
    departments: getDepartments_(ss),
    dbUrl: ss.getUrl(),
    folderUrl: getRoot_().getUrl(),
    user: Session.getActiveUser().getEmail() || '',
    logo: COMPANY_LOGO,
    deptName: deptName_(),
    session: sessionInfo_(token),
    deptNames: getDepartments_(ss),
    deptHasPw: Object.keys(deptPw_()),
    adminSet: !!PropertiesService.getScriptProperties().getProperty('ADMIN_PW'),
    authSet: authOn_(),
    appUser: (sessionInfo_(token) || {}).user || (!authOn_() ? '' : ''),
    storage: storageInfo_()
  };
}

/* ===================== القراءة التلقائية (OCR) ===================== */

/**
 * base64: الصفحة كاملة. topBase64 (اختياري): أعلى الصفحة مكبّراً،
 * يُقرأ فقط إذا لم نجد الرقم أو التاريخ في القراءة الأولى (لأنهما غالباً بخط اليد وصغيران)
 */
/** كم كلمة مفهومة بالنص (الصفحة المقلوبة تطلع قراءتها كلام بلا معنى) */
function textScore_(t) {
  const words = String(t || '').match(/[\u0621-\u064A]{2,}|[A-Za-z]{2,}/g) || [];
  const COMMON = /^(?:ال[\u0621-\u064A]{2,}|من|الى|إلى|على|في|عن|مع|تحية|طيبة|قسم|شعبة|وزارة|م|Date|No|Ref|the|and|of|to|for|from|Company)$/i;
  return words.filter(w => COMMON.test(w)).length;
}

/**
 * base64: الصفحة كاملة. topBase64: أعلى الصفحة مكبّراً.
 * rotBase64 (اختياري): نفس الصفحة مقلوبة 180°: إذا قراءة الصفحة طلعت بلا معنى نجرب المقلوبة،
 * وإذا كانت أوضح نرجع rotated:180 حتى المتصفح يعدّل الصفحة ويعيد القراءة
 */
function ocrImage(base64, topBase64, rotBase64) {
  const bytes = Utilities.base64Decode(base64);
  try {
    let text = ocrRun_(bytes, 'ar');
    if (rotBase64) {
      const s0 = textScore_(text);
      if (s0 < 12) {
        const t180 = ocrRun_(Utilities.base64Decode(rotBase64), 'ar'), s180 = textScore_(t180);
        if (s180 > Math.max(4, s0 * 1.8)) return { rotated: 180, text: t180, fields: parseFields_(t180) };
      }
    }
    let fields = parseFields_(text);
    if ((!fields.number || !fields.date || !fields.sender) && topBase64) {
      try {
        const t2 = ocrRun_(Utilities.base64Decode(topBase64), 'ar');
        fields = mergeFields_(fields, parseFields_(t2));
        text += '\n\n----- (قراءة مكبّرة لأعلى الصفحة) -----\n' + t2;
      } catch (e) {}
    }
    // كتاب إنجليزي: نعيد القراءة بالإنجليزي إذا كان النص لاتينياً أغلبه
    const ar = (text.match(/[\u0621-\u064A]/g) || []).length, en = (text.match(/[A-Za-z]/g) || []).length;
    if (en > ar) {
      const t2 = ocrRun_(bytes, 'en'), f2 = parseFields_(t2);
      if (filled_(f2) >= filled_(fields)) { text = t2; fields = f2; }
    }
    return { text: text, fields: fields, score: textScore_(text) };
  } catch (e) {
    throw new Error('خدمة القراءة: ' + e.message);
  }
}

/** قراءة الصفحة مقلوبة 180° (تُستدعى بس إذا القراءة الأولى طلعت بلا معنى) */
function ocrRotated(base64) {
  const t = ocrRun_(Utilities.base64Decode(base64), 'ar');
  return { text: t, fields: parseFields_(t), score: textScore_(t) };
}
function filled_(f) { return Object.keys(f).filter(k => f[k]).length; }

function ocrRun_(bytes, lang) {
  const blob = Utilities.newBlob(bytes, 'image/jpeg', 'page.jpg');
  let docId = null;
  try {
    const file = Drive.Files.create({ name: 'ocr-temp-' + Date.now(), mimeType: MimeType.GOOGLE_DOCS }, blob,
      { ocrLanguage: lang, fields: 'id' });
    docId = file.id;
    return DocumentApp.openById(docId).getBody().getText();
  } finally {
    if (docId) { try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {} }
  }
}

function toWesternDigits_(s) {
  return String(s || '')
    .replace(/[٠-٩]/g, d => d.charCodeAt(0) - 0x0660)
    .replace(/[۰-۹]/g, d => d.charCodeAt(0) - 0x06F0)
    .replace(/ـ/g, '')            // التطويل
    .replace(/[‎‏‪-‮]/g, '') // علامات الاتجاه
    .replace(/[٫]/g, '.').replace(/[⁄∕／]/g, '/');
}

/*
 * رقم الكتاب بترتيب قراءته بالكتاب (من اليمين): الأجزاء الصغيرة أولاً والرقم المتسلسل الطويل آخراً،
 * مثل 4/12/01/26116. إذا القراءة رجّعته مقلوب (26116/01/12/4) نرجّعه للترتيب الصحيح.
 */
const RLM_ = '\u200F';
function plainNum_(v) { return String(v == null ? '' : v).replace(/[\u200E\u200F]/g, '').trim(); }
/**
 * توحيد الحروف للبحث: أ إ آ ٱ = ا ، ة = ه ، ى = ي ، ؤ = و ، ئ = ي ، ك فارسية = ك ،
 * بدون تشكيل ولا تطويل، والأرقام العربية ٠١٢ = 012
 */
function arNorm_(v) {
  return plainNum_(v)
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[\u0623\u0625\u0622\u0671]/g, '\u0627')
    .replace(/\u0629/g, '\u0647')
    .replace(/[\u0649\u06CC\u0626]/g, '\u064A')
    .replace(/\u0624/g, '\u0648')
    .replace(/\u06A9/g, '\u0643')
    .replace(/[\u0660-\u0669]/g, d => String(d.charCodeAt(0) - 0x0660))
    .replace(/[\u06F0-\u06F9]/g, d => String(d.charCodeAt(0) - 0x06F0))
    .replace(/\s+/g, ' ').toLowerCase();
}
function normNum_(v) {
  const s = plainNum_(v).replace(/\s*([\/\-])\s*/g, '/');
  const parts = s.split('/');
  if (parts.length < 2 || parts.some(x => !x)) return s;
  const len = x => x.replace(/\D/g, '').length;
  const first = parts[0], last = parts[parts.length - 1];
  if (len(first) >= 4 && len(last) <= 3 && parts.every(x => len(x) <= len(first))) return parts.reverse().join('/');
  return s;
}
/** للعرض بالجدول وباسم الملف: كل «/» بين علامتين RLM حتى يُقرأ من اليمين مثل الكتاب */
function rtlNum_(v, sep) { return plainNum_(v).split('/').join(RLM_ + (sep || '/') + RLM_); }

function clean_(s) { return String(s || '').replace(/^[\s:：\-\/\.،_|]+|[\s:：\-\.،_|]+$/g, '').trim(); }

const MONTHS_ = [
  ['كانون الثاني', 1], ['كانون الاول', 12], ['كانون الأول', 12], ['تشرين الاول', 10], ['تشرين الأول', 10],
  ['تشرين الثاني', 11], ['شباط', 2], ['آذار', 3], ['اذار', 3], ['نيسان', 4], ['أيار', 5], ['ايار', 5],
  ['حزيران', 6], ['تموز', 7], ['آب', 8], ['اب', 8], ['أيلول', 9], ['ايلول', 9],
  ['يناير', 1], ['فبراير', 2], ['مارس', 3], ['أبريل', 4], ['ابريل', 4], ['مايو', 5], ['يونيو', 6],
  ['يوليو', 7], ['أغسطس', 8], ['اغسطس', 8], ['سبتمبر', 9], ['أكتوبر', 10], ['اكتوبر', 10], ['نوفمبر', 11], ['ديسمبر', 12]
];
const EN_MONTHS_ = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTH_RE_ = new RegExp('(\\d{1,2})\\s*(' + MONTHS_.map(m => m[0]).join('|') + ')\\s*[,،/\\-]?\\s*(\\d{4})');

function fmtDate_(y, m, d) {
  y = +y; m = +m; d = +d;
  if (y < 100) y += 2000;
  if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1950 || y > 2100) return '';
  return y + '/' + ('0' + m).slice(-2) + '/' + ('0' + d).slice(-2);
}

/** أول تاريخ ميلادي صحيح في النص (يتجاهل الهجري) */
function pickDate_(str) {
  str = String(str || '');
  const re = /(\d{1,4})\s*[\/\-\.]\s*(\d{1,2})\s*[\/\-\.]\s*(\d{1,4})/g;
  let m;
  while ((m = re.exec(str))) {
    const a = m[1], b = m[2], c = m[3];
    const d = a.length === 4 ? fmtDate_(a, b, c) : (c.length >= 2 ? fmtDate_(c, b, a) : '');
    if (d) return d;
  }
  const mm = str.match(MONTH_RE_);
  if (mm) { const mo = MONTHS_.find(x => x[0] === mm[2])[1]; const d = fmtDate_(mm[3], mo, mm[1]); if (d) return d; }
  // English: 5 November 2025 / 5th Nov. 2025 / November 5, 2025
  const en1 = str.match(/(\d{1,2})(?:st|nd|rd|th)?\s+(?:of\s+)?([A-Za-z]{3,9})\.?,?\s+(\d{4})/);
  const en2 = str.match(/([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})/);
  for (const [m, di, mi, yi] of [[en1, 1, 2, 3], [en2, 2, 1, 3]]) {
    if (!m) continue;
    const mo = EN_MONTHS_.indexOf(m[mi].slice(0, 3).toLowerCase()) + 1;
    if (mo) { const d = fmtDate_(m[yi], mo, m[di]); if (d) return d; }
  }
  return '';
}

const NUM_LABEL_ = /(رقم\s*الكتاب|رقم\s*ال[اأ]مر|رقم\s*المذكرة|العـ*د+د|العدد|الرقم|Our\s*Ref\.?|Ref(?:erence)?\s*(?:No)?\.?|No\.|Number)/i;
const DATE_LABEL_ = /(الت[اأ]ريخ|تاريخ|Date)/i;
const FULL_DATE_ = /^\d{1,4}\s*[\/\-\.]\s*\d{1,2}\s*[\/\-\.]\s*\d{1,4}$/;

/** يلتقط قيمة رقم الكتاب مثل: 4405 أو ق/4567/12 أو م.ع/ 33 */
function numberFrom_(str) {
  str = String(str || '').split(DATE_LABEL_)[0];
  const m = str.match(/([ء-يA-Za-z\.]{1,6}\s*[\/\-]\s*)?\d+(?:\s*[\/\-\.]\s*[ء-ي\d]+)*/);
  return m ? clean_(m[0]).slice(0, 30) : '';
}

const ORG_RE_ = /(وزارة|الشركة|شركة|مديرية|المديرية|هيئة|الهيئة|دائرة|الدائرة|جامعة|الجامعة|المعهد|معهد|مكتب|مجلس|ديوان|محافظة|مصرف|Company|Ministry|Directorate|Authority|University|Office|Corporation|Institute)/i;
const UNIT_RE_ = /(?:^|\s)((?:ال)?قسم\s*:?\s*[ء-ي][ء-ي\s]{2,50}|شعبة\s+[ء-ي][ء-ي\s]{2,40}|وحدة\s+[ء-ي][ء-ي\s]{2,40})/;
const HEADING_RE_ = /^(?:[اأإ]مر\s*[اأإ]?داري|[اأإ]مر\s*وزاري|[اأإ]مر\s*جامعي|مذكرة\s*داخلية|تعميم|[اإ]عمام|محضر(?:\s*اجتماع)?|قرار|عقد(?:\s*\S+)?|بيان|[اإ]علان|تبليغ|كتاب\s*شكر|شكر\s*وتقدير|[اإ]شعار|براءة\s*ذمة|تأييد|طلب)$/;
const RECIP_RE_ = /^(?:[-–—•·*\s]*)(?:ال\S{0,2}[ىي]|[اإ]ل[ىي]|To)\s*[\/:]\s*(.+)$/i;

function lead_(v) { return clean_(String(v || '').replace(/^[^\u0621-\u064A]+/, '').replace(/[^\u0621-\u064A)]+$/, '')); }
function arabicOnly_(l) { return l.replace(/[A-Za-z][A-Za-z0-9&().,'\-\s]*[A-Za-z)]/g, ' ').replace(/[|=;©“”"']+/g, ' ').replace(/\s+/g, ' ').trim(); }

function parseFields_(raw) {
  const text = toWesternDigits_(raw).replace(/\r/g, '').replace(/[؜​-‍⁦-⁩]/g, '');
  const lines = text.split('\n').map(l => l.replace(/[ \t]+/g, ' ').trim()).filter(Boolean)
    // «الى كافة الأقسام» بدون «/» (القراءة تضيّع الشارحة أحياناً): نعتبرها «الى/»
    .map(l => l.replace(/^([-–—•·*\s]*)([اإ]ل[ىي])\s+(?=(?:ال)?(?:كافة|سيد|سادة|قسم|[اأ]قسام|شعبة|مديرية|وزارة|شركة|دائرة|هيئة|مكتب|معاون|مدير|جميع))/, '$1$2/ '));
  const out = { number: '', date: '', title: '', sender: '', recipient: '', subject: '', bookType: '' };
  const top = Math.min(lines.length, 28);
  const isRecip = l => RECIP_RE_.test(l);
  const isTitleLine = l => /(?:^|\s)(?:م\s*[\/:\\]|\/\s*م(?=\s|$)|الموضوع\s*[:\/]?|Subject\s*:|Re\s*:)/i.test(l);
  const cutAt = (v, re) => { const m = v.match(re); return m ? v.slice(0, m.index) : v; };
  const STOP_ = /الت[اأ]ريخ|تاريخ|Date|(?:ال)?قسم\s*:|شعبة|،|,/i;

  // ---- رقم الكتاب ----
  outer:
  for (const range of [[0, top], [top, lines.length]]) {
    for (let i = range[0]; i < range[1]; i++) {
      const l = lines[i]; const m = l.match(NUM_LABEL_);
      if (!m || /رقم\s*الوارد/.test(l)) continue;
      const after = cutAt(l.slice(m.index + m[0].length), STOP_), before = l.slice(0, m.index);
      let v = numberFrom_(after) || (before.length < 25 ? numberFrom_(cutAt(before, /الت[اأ]ريخ/)) : '');
      if (!v) {
        for (const j of [i + 1, i - 1]) {
          const n = lines[j]; if (!n || (DATE_LABEL_.test(n) && !NUM_LABEL_.test(n))) continue;
          if (/رقم\s*الوارد/.test(n) || /رقم\s*الوارد/.test(lines[j - 1] || '')) continue;   // رقم ختم الواردة ليس رقم الكتاب
          const c = numberFrom_(cutAt(n, STOP_)); if (c && !FULL_DATE_.test(c)) { v = c; break; }
        }
      }
      if (v) { out.number = v; break outer; }
    }
  }

  // ---- تاريخ الكتاب (نتجاهل تاريخ ختم الواردة) ----
  // مع ختم «رقم الواردة» يكون تاريخ الختم دائماً بعد تاريخ الكتاب، فنأخذ الأقدم
  const hasStamp = /رقم\s*الوارد/.test(text);
  const cands = [];
  for (let i = 0; i < Math.min(lines.length, top + 5); i++) {
    const m = lines[i].match(DATE_LABEL_);
    if (!m) continue;
    const d = pickDate_(lines[i].slice(m.index)) || pickDate_(lines[i]) || pickDate_(lines[i + 1]);
    if (d) cands.push(d);
    if (!hasStamp && d) break;
  }
  if (cands.length) out.date = hasStamp ? cands.slice().sort()[0] : cands[0];
  if (!out.date) out.date = pickDate_(lines.slice(0, top).join(' '));

  // ---- العنوان: م/ أو الموضوع ----
  let titleIdx = -1;
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    if (NUM_LABEL_.test(l) || DATE_LABEL_.test(l)) continue;
    const m = l.match(/(?:^|\s)(?:م\s*[\/:\\]|\/\s*م(?=\s|$)|الموضوع\s*[:\/]?|Subject\s*:|Re\s*:|Subj\.?\s*:)\s*(.*)$/i);
    if (m) {
      let v = clean_(m[1]);
      if (v.length < 3) v = clean_(lines[i + 1] || '');
      out.title = v.slice(0, 150); titleIdx = i; break;
    }
  }
  // ---- عنوان الأوامر والمذكرات: «أمر إداري» وغيره ----
  let headIdx = -1;
  if (!out.title) {
    for (let i = 0; i < Math.min(lines.length, 40); i++) {
      const a = arabicOnly_(lines[i]).replace(/[=_\-–]+/g, '').trim();
      if (a.length <= 22 && HEADING_RE_.test(a.replace(/\s+/g, ' '))) { headIdx = i; break; }
    }
  }

  // ---- الجهة المرسل إليها: إلى/ (مع السطر التالي إذا كان تكملة) ----
  for (let i = 0; i < lines.length; i++) {
    const m = lines[i].match(RECIP_RE_);
    if (!m || /نسخة\s*منه/.test(lines[i - 1] || '') || /نسخة\s*منه/.test(lines[i])) continue;
    let v = clean_(m[1]).replace(/\/\s*$/, '');
    const nx = lines[i + 1] || '';
    if (/\/\s*$/.test(m[1]) && nx && !isTitleLine(nx) && !NUM_LABEL_.test(nx)) v += ' / ' + clean_(arabicOnly_(nx));
    out.recipient = v.replace(/(\s*\/\s*)+/g, ' / ').trim().slice(0, 150); break;
  }

  // ---- الجهة المرسلة: «من/» أو ترويسة الكتاب + القسم/الشعبة ----
  for (const l of lines.slice(0, top)) {
    const m = l.match(/^(?:من|From)\s*[\/:]\s*(.+)$/i);
    if (m) { out.sender = clean_(m[1]).slice(0, 150); break; }
  }
  if (!out.sender) {
    // الترويسة فقط: ما قبل سطر العدد/التاريخ (أو أول 12 سطر)
    let stop = lines.findIndex((l, i) => i > 0 && (isRecip(l) || isTitleLine(l) || HEADING_RE_.test(arabicOnly_(l))));
    const lab = lines.findIndex(l => NUM_LABEL_.test(l) || DATE_LABEL_.test(l));
    if (lab >= 0) stop = stop < 0 ? lab + 1 : Math.min(stop, lab + 1);
    if (stop < 0 || stop > 12) stop = Math.min(lines.length, 12);
    const NOT_ORG = /موقع|بريد|هاتف|E-?mail|\+?964|اشارة|إشارة|استناد|كتابكم|بموجب|نسخة|رئيس|مدير\s|المدير|توقيع|تنفيذ|تنفيبذ|الصادر|ال[اأ]مر|نود|يرجى|ارجو|نرجو/i;
    let org = '', unit = ''; const chain = [];
    for (let i = 0; i < stop; i++) {
      const l = lines[i];
      if (/رقم\s*الوارد|نسخة\s*منه/.test(l)) continue;
      const a = arabicOnly_(l);
      if (NOT_ORG.test(l) || isRecip(l) || isRecip(a)) continue;
      const um = a.match(UNIT_RE_);
      if (um) { unit = lead_(cutAt(um[1].replace(/^(ال)?قسم\s*:\s*/, (x, al) => al ? '' : 'قسم '), /الت[اأ]ريخ|العدد/)); continue; }
      if (/جمهورية\s*العر/.test(a) || NUM_LABEL_.test(a) || DATE_LABEL_.test(a)) continue;
      const a2 = a.replace(/مذكرة\s*داخلية|[اأإ]مر\s*[اأإ]?داري|[اأإ]مر\s*وزاري/g, '').trim();
      if (ORG_RE_.test(a2) && a2.length < 60 && a2.length > 12 && !/^\(.*\)$/.test(a2)) { org = lead_(a2); unit = ''; chain.push(org); }
    }
    if (!org && !unit) {       // كتاب إنجليزي
      for (const l of lines.slice(0, stop)) if (ORG_RE_.test(l) && !/Republic/i.test(l)) org = clean_(l);
    }
    if (!unit) {   // «قسم: ...» قد يأتي بعد سطر العدد
      const lim = Math.min(top, ...[titleIdx, lines.findIndex(isRecip)].filter(x => x >= 0));
      for (let i = 0; i < lim; i++) {
        const um = lines[i].match(/(?:^|\s)(?:ال)?قسم\s*:\s*([\u0621-\u064A][\u0621-\u064A\s]{2,50})/);
        if (um) { unit = lead_(cutAt(um[1], /الت[اأ]ريخ|العدد/)); break; }
      }
    }
    // التسلسل الكامل: الوزارة / الدائرة / القسم — أو الشركة / القسم إذا كانت شركة أو معهد
    if (chain.length) {
      const ci = chain.map(c => /شركة|الشركة|معهد|المعهد|هيئة|الهيئة|جامعة|الجامعة|مصرف/.test(c)).lastIndexOf(true);
      const parts = ci >= 0 ? chain.slice(ci) : chain.slice(-3);
      org = parts.filter((c, i) => parts.indexOf(c) === i).join(' / ');
    }
    out.sender = clean_([org, unit].filter(Boolean).join(' / ')).slice(0, 200);
  }

  // ---- الموضوع: نص القرار بعد «تقرر» أو بداية المتن ----
  const bodyFrom = idx => {
    const body = [];
    for (let i = idx + 1; i < lines.length && body.join(' ').length < 400; i++) {
      if (/مع التقدير|مع الاحترام|^والتقدير|نسخة منه|^المرفقات|^ملاحظة|^(Yours|Best|Kind|Sincerely|Regards)/i.test(lines[i])) break;
      body.push(lines[i]);
    }
    return clean_(body.join(' ').replace(/\s+/g, ' ').replace(/^\d+\s*[-–.]\s*/, '')).slice(0, 400);
  };
  const decide = lines.findIndex(l => /تقرر|قررنا|تقرّر/.test(l));
  let start = lines.findIndex(l => /تحية|السلام عليكم|بعد التحية|^Dear\b/i.test(l));
  if (decide >= 0) {
    const same = clean_(lines[decide].replace(/^.*?(?:تقرر|قررنا)\s*(?:ما\s*ي[أا]تي|مايأتي)?\s*[:\-\/]*\s*/, ''));
    out.subject = clean_((same.length > 10 ? same + ' ' : '') + bodyFrom(decide)).slice(0, 400);
  } else {
    if (start < 0) start = titleIdx >= 0 ? titleIdx : headIdx;
    if (start >= 0) out.subject = bodyFrom(start);
  }
  if (!out.title && headIdx >= 0) {
    const h = arabicOnly_(lines[headIdx]).replace(/[=_\-–]+/g, '').trim()
      .replace(/^[اأإ]مر\s*[اأإ]?داري$/, 'أمر إداري').replace(/^[اأإ]مر\s*وزاري$/, 'أمر وزاري');
    const words = out.subject.split(' ').slice(0, 12).join(' ');
    out.title = (h + (words ? ' - ' + words : '')).slice(0, 150);
  }
  if (!out.title && out.subject) out.title = out.subject.slice(0, 80);

  // ---- نوع الكتاب ----
  if (/رقم\s*الوارد|الواردة\s*:/.test(text)) out.bookType = 'وارد';
  else out.bookType = guessType_(out.sender, out.recipient);
  out.number = normNum_(out.number);
  return out;
}

/** دمج قراءتين: الحقول الفارغة في الأولى تُكمَّل من الثانية */
function mergeFields_(a, b) {
  const o = Object.assign({}, a);
  Object.keys(b).forEach(k => { if (!o[k] && b[k]) o[k] = b[k]; });
  return o;
}

/* ===================== الحفظ ===================== */

function safeName_(s) { return String(s || '').replace(/[\/\\:*?"<>|\n\r]/g, '-').trim(); }
function safeCell_(v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function saveRecord(p) {
  if (!p || !p.pdfBase64) throw new Error('لا يوجد ملف للحفظ');
  if (!p.category) throw new Error('اختر الفئة');
  p.number = normNum_(p.number);
  if (authOn_()) p.department = sessDept_(p.token);      // لازم يكون داخل باسم المستخدم

  const ss = getDb_();
  const sh = ss.getSheetByName(RECORDS_SHEET);
  ensureHeaders_(sh);
  const last = sh.getLastRow();

  // فحص التكرار: نقرأ فقط الأعمدة اللازمة (أسرع)
  if (!p.force && p.number && last > 1) {
    const keys = sh.getRange(2, COL['القسم'] + 1, last - 1, 4).getDisplayValues(); // القسم، الفئة، الرقم، التاريخ
    const myDept = p.department || deptName_();
    const idx = keys.findIndex(r => r[0] === myDept && r[1] === p.category && normNum_(r[2]) === p.number && r[3] === String(p.date || ''));
    if (idx >= 0) return { duplicate: true, url: sh.getRange(idx + 2, COL['رابط الملف'] + 1).getDisplayValue() };
  }

  const year = (String(p.date || '').match(/(19|20)\d{2}/) || [String(new Date().getFullYear())])[0];
  // البرنامج لقسم واحد: الملفات مرتبة الفئة ← السنة (والكتب القديمة اللي بيها قسم تبقى بمجلداتها)
  const folder = getFolderPath_(p.department ? [p.department, p.category, year] : [p.category, year]);

  const name = safeName_([p.category, p.number ? rtlNum_(p.number, '-') : 'بدون رقم', p.date || '', p.title ? p.title.slice(0, 50) : '']
    .filter(Boolean).join(' - ')) + '.pdf';
  // الموضوع لم يعد في قاعدة البيانات، نحفظه في وصف الملف داخل Drive (يظهر في بحث Drive)
  const desc = ['رقم الكتاب: ' + (p.number || ''), 'التاريخ: ' + (p.date || ''), 'العنوان: ' + (p.title || ''),
    'الموضوع: ' + (p.subject || '')].join('\n');
  const blob = Utilities.newBlob(Utilities.base64Decode(p.pdfBase64), 'application/pdf', name);
  let url;
  try {
    // طلب واحد لـ Drive (الملف + مكانه + وصفه) — أسرع من إنشاء الملف ثم تعديله
    const f = Drive.Files.create({ name: name, parents: [folder.getId()], description: desc, mimeType: 'application/pdf' }, blob, { fields: 'id' });
    url = 'https:' + '//drive.google.com/file/d/' + f.id + '/view';
  } catch (e) {
    if (/quota|storage|exceeded/i.test(String(e && e.message))) throw new Error(STORAGE_FULL_MSG_);
    let file;
    try { file = folder.createFile(blob); }
    catch (e2) { if (/quota|storage|exceeded/i.test(String(e2 && e2.message))) throw new Error(STORAGE_FULL_MSG_); throw e2; }
    url = file.getUrl();
    try { file.setDescription(desc); } catch (e2) {}
  }
  if (p.scanIds && p.scanIds.length) { try { markScansDone_(p.scanIds); } catch (e) {} }

  const row = [];
  row[COL['تاريخ الأرشفة']] = Utilities.formatDate(new Date(), 'Asia/Baghdad', 'yyyy/MM/dd HH:mm');
  row[COL['القسم']] = p.department || deptName_();      // اسم القسم من الإعدادات
  row[COL['الفئة']] = p.category;
  row[COL['رقم الكتاب']] = p.number ? rtlNum_(p.number) : '';      // بالجدول يُقرأ من اليمين مثل الكتاب
  row[COL['تاريخ الكتاب']] = safeCell_(p.date);
  row[COL['موضوع الكتاب']] = safeCell_(p.title);
  row[COL['الجهة المرسلة']] = safeCell_(p.sender);
  row[COL['الجهة المرسل إليها']] = safeCell_(p.recipient);
  row[COL['نوع الكتاب']] = BOOK_TYPES.indexOf(p.bookType) >= 0 ? p.bookType : guessType_(p.sender, p.recipient);
  row[COL['عدد المرفقات']] = p.attachmentPages || 0;
  row[COL['اسم الملف']] = name;
  row[COL['رابط الملف']] = url;
  row[COL['ملاحظات']] = safeCell_(p.notes);
  row[COL['المؤرشِف']] = Session.getActiveUser().getEmail() || '';

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let serial, r;
  try {
    r = sh.getLastRow() + 1;
    serial = r - 1;
    row[COL['التسلسل']] = serial;
    sh.getRange(r, 1, 1, HEADERS.length).setValues([row])
      .setFontFamily('Times New Roman').setFontSize(11)
      .setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setVerticalAlignment('middle');
    sh.setRowHeightsForced(r, 1, ROW_HEIGHT);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, serial: serial, url: url, name: name, storage: storageInfo_() };
}

/* ===================== البحث ===================== */

function normDate_(v) {
  const m = String(v || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? m[1] + '/' + ('0' + m[2]).slice(-2) + '/' + ('0' + m[3]).slice(-2) : '';
}

/**
 * f = {number, date, title, department, category, from, to, query}
 * التواريخ بصيغة yyyy/mm/dd
 */
function searchRecords(f) {
  f = f || {};
  const sh = getDb_().getSheetByName(RECORDS_SHEET);
  ensureHeaders_(sh);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const has = s => String(s || '').trim();
  const number = arNorm_(f.number), title = arNorm_(f.title), q = arNorm_(f.query);
  const date = normDate_(f.date), from = normDate_(f.from), to = normDate_(f.to);
  // البرنامج لقسم واحد: البحث يطلّع بس كتب القسم المكتوب بالإعدادات (والكتب اللي بدون قسم)
  const deptKey = v => arNorm_(v).replace(/^قسم\s+/, '');
  if (authOn_()) sessDept_(f.token);
  const myDept = f.department ? '' : deptKey(sessDeptSoft_(f.token) || deptName_());
  const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
  const res = [];
  for (let i = rows.length - 1; i >= 0 && res.length < 500; i--) {
    const r = rows[i];
    if (!r[COL['رابط الملف']]) continue;
    if (f.department && r[COL['القسم']] !== f.department) continue;
    if (myDept && r[COL['القسم']] && deptKey(r[COL['القسم']]) !== myDept) continue;
    if (f.category && r[COL['الفئة']] !== f.category) continue;
    if (number && arNorm_(r[COL['رقم الكتاب']]).indexOf(number) < 0) continue;
    if (title && arNorm_(r[COL['موضوع الكتاب']]).indexOf(title) < 0) continue;
    const d = normDate_(r[COL['تاريخ الكتاب']]);
    if (date && d !== date) continue;
    if ((from || to) && !d) continue;
    if (from && d < from) continue;
    if (to && d > to) continue;
    if (q) {
      const hay = [plainNum_(r[COL['رقم الكتاب']]), r[COL['تاريخ الكتاب']], r[COL['موضوع الكتاب']], r[COL['الجهة المرسلة']],
        r[COL['الجهة المرسل إليها']], r[COL['ملاحظات']], r[COL['اسم الملف']]].map(arNorm_).join(' ');
      if (hay.indexOf(q) < 0) continue;
    }
    res.push({
      serial: r[COL['التسلسل']], department: r[COL['القسم']], category: r[COL['الفئة']],
      number: plainNum_(r[COL['رقم الكتاب']]), date: r[COL['تاريخ الكتاب']], title: r[COL['موضوع الكتاب']],
      sender: r[COL['الجهة المرسلة']], recipient: r[COL['الجهة المرسل إليها']], bookType: r[COL['نوع الكتاب']],
      attachmentPages: r[COL['عدد المرفقات']], url: r[COL['رابط الملف']]
    });
  }
  return res;
}

/* ===================== الأقسام ===================== */

/** الأقسام مع عدد الكتب (وارد / صادر / أخرى) لكل قسم */
function getDepartmentStats() {
  const ss = getDb_();
  try { importCompanyDepartments_(ss); } catch (e) {}
  const sh = ss.getSheetByName(RECORDS_SHEET);
  ensureHeaders_(sh);
  const list = getDepartments_(ss);
  const stats = {};
  list.forEach(d => stats[d] = { name: d, total: 0, incoming: 0, outgoing: 0, other: 0 });
  const last = sh.getLastRow();
  if (last > 1) {
    const rows = sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues();
    rows.forEach(r => {
      if (!r[COL['رابط الملف']]) return;
      const st = stats[r[COL['القسم']]];
      if (!st) return;
      st.total++;
      const t = r[COL['نوع الكتاب']];
      if (t === 'وارد') st.incoming++; else if (t === 'صادر') st.outgoing++; else st.other++;
    });
  }
  return list.map(d => stats[d]);
}

function cleanName_(n) { return String(n || '').replace(/[\/\\:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim(); }

function addDepartment(tok, name, pw) {
  requireAdmin_(tok);
  name = cleanName_(name);
  if (!name) throw new Error('اكتب اسم القسم');
  const ss = getDb_();
  const list = getDepartments_(ss);
  if (list.indexOf(name) >= 0) throw new Error('القسم «' + name + '» موجود مسبقاً');
  list.push(name);
  writeDepartments_(ss, list);
  if (pw) setPw_(name, pw);
  return getDepartmentStats();
}

/** تغيير اسم القسم في القائمة وفي كل الكتب المؤرشفة وفي مجلد Drive */
function renameDepartment(tok, oldName, newName) {
  requireAdmin_(tok);
  newName = cleanName_(newName);
  if (!newName) throw new Error('اكتب الاسم الجديد');
  if (oldName === newName) return getDepartmentStats();
  const ss = getDb_();
  const list = getDepartments_(ss);
  const i = list.indexOf(oldName);
  if (i < 0) throw new Error('القسم غير موجود');
  if (list.indexOf(newName) >= 0) throw new Error('يوجد قسم بهذا الاسم');
  backupInternal_('تلقائية قبل تعديل قسم');
  list[i] = newName;
  writeDepartments_(ss, list);

  const sh = ss.getSheetByName(RECORDS_SHEET);
  const last = sh.getLastRow();
  if (last > 1) {
    const rng = sh.getRange(2, COL['القسم'] + 1, last - 1, 1);
    rng.setValues(rng.getValues().map(r => [r[0] === oldName ? newName : r[0]]));
  }
  const it = getRoot_().getFoldersByName(oldName);
  if (it.hasNext()) it.next().setName(newName);
  clearFolderCache_();
  renamePw_(oldName, newName);
  return getDepartmentStats();
}

/** حذف قسم: مسموح فقط إذا لا توجد فيه كتب */
function deleteDepartment(tok, name) {
  requireAdmin_(tok);
  const st = getDepartmentStats().find(d => d.name === name);
  if (!st) throw new Error('القسم غير موجود');
  if (st.total > 0) throw new Error('لا يمكن حذف قسم فيه ' + st.total + ' كتاب. انقل كتبه أو غيّر اسمه بدلاً من الحذف.');
  const ss = getDb_();
  writeDepartments_(ss, getDepartments_(ss).filter(d => d !== name));
  renamePw_(name, '');
  return getDepartmentStats();
}

function clearFolderCache_() {
  const props = PropertiesService.getScriptProperties();
  Object.keys(props.getProperties()).filter(k => k.indexOf('F_') === 0).forEach(k => props.deleteProperty(k));
}

/* ===================== إعدادات السكانر ===================== */

const DEFAULT_SETTINGS = { scanMode: 'dialog', dpi: 300, color: 'color', adf: true, mergePdf: true, scanFolder: '', scanner: '', quality: 'medium' };

function getSettings() {
  const raw = PropertiesService.getScriptProperties().getProperty('SETTINGS');
  let s = {};
  try { s = raw ? JSON.parse(raw) : {}; } catch (e) {}
  return Object.assign({}, DEFAULT_SETTINGS, s);
}

function saveSettings(s) {
  const clean = Object.assign({}, DEFAULT_SETTINGS);
  Object.keys(DEFAULT_SETTINGS).forEach(k => { if (s && s[k] !== undefined) clean[k] = s[k]; });
  clean.dpi = [150, 200, 300, 400, 600].indexOf(+clean.dpi) >= 0 ? +clean.dpi : 300;
  clean.adf = !!clean.adf; clean.mergePdf = !!clean.mergePdf;
  if (['high', 'medium', 'low'].indexOf(clean.quality) < 0) clean.quality = 'medium';
  PropertiesService.getScriptProperties().setProperty('SETTINGS', JSON.stringify(clean));
  return clean;
}

/* ===================== النسخ الاحتياطي ===================== */

function getBackupFolder_() {
  const root = getRoot_();
  const it = root.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : root.createFolder(BACKUP_FOLDER);
}

function backupInternal_(note) {
  const ss = getDb_();
  const stamp = Utilities.formatDate(new Date(), 'Asia/Baghdad', 'yyyy-MM-dd HH-mm');
  const copy = DriveApp.getFileById(ss.getId()).makeCopy('نسخة احتياطية ' + stamp + (note ? ' (' + note + ')' : ''), getBackupFolder_());
  // حذف الأقدم إذا زادت النسخ عن الحد
  const files = []; const it = getBackupFolder_().getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  files.slice(MAX_BACKUPS).forEach(f => f.setTrashed(true));
  return copy;
}

/** معلومات صفحة النسخ الاحتياطي: الإحصائيات وقائمة النسخ */
function getBackupInfo() {
  const ss = getDb_();
  const sh = ss.getSheetByName(RECORDS_SHEET);
  ensureHeaders_(sh);
  const last = sh.getLastRow();
  let books = 0, attachments = 0;
  if (last > 1) {
    sh.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues().forEach(r => {
      if (!r[COL['رابط الملف']]) return;
      books++; attachments += +r[COL['عدد المرفقات']] || 0;
    });
  }
  const backups = []; const it = getBackupFolder_().getFiles();
  while (it.hasNext()) {
    const f = it.next();
    backups.push({ id: f.getId(), name: f.getName(), date: Utilities.formatDate(f.getDateCreated(), 'Asia/Baghdad', 'yyyy/MM/dd HH:mm'), t: f.getDateCreated().getTime(), url: f.getUrl() });
  }
  backups.sort((a, b) => b.t - a.t);
  return {
    books: books, attachments: attachments, sizeBytes: archiveSize_(), departments: getDepartments_(ss).length,
    backups: backups, autoWeekly: ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'autoBackup')
  };
}

/** حجم كل ملفات الأرشيف في Drive (يُحفظ مؤقتاً 10 دقائق) */
function archiveSize_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('ARCHIVE_SIZE');
  if (c) return +c;
  let total = 0;
  const walk = folder => {
    const fi = folder.getFiles();
    while (fi.hasNext()) { const f = fi.next(); if (f.getMimeType() === MimeType.PDF) total += f.getSize(); }
    const fo = folder.getFolders();
    while (fo.hasNext()) { const sub = fo.next(); if (sub.getName() !== BACKUP_FOLDER) walk(sub); }
  };
  walk(getRoot_());
  cache.put('ARCHIVE_SIZE', String(total), 600);
  return total;
}

function createBackup() {
  const f = backupInternal_('يدوية');
  return { name: f.getName(), url: f.getUrl(), xlsxUrl: 'https://docs.google.com/spreadsheets/d/' + f.getId() + '/export?format=xlsx' };
}

/** استعادة نسخة: يأخذ نسخة من الوضع الحالي أولاً، ثم يرجّع السجل والأقسام من النسخة المختارة */
function restoreBackup(id) {
  const src = SpreadsheetApp.openById(id);
  if (DriveApp.getFileById(id).getParents().next().getId() !== getBackupFolder_().getId()) throw new Error('هذا الملف ليس نسخة احتياطية');
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    backupInternal_('تلقائية قبل الاستعادة');
    const ss = getDb_();
    [RECORDS_SHEET, SETTINGS_SHEET].forEach(name => {
      const from = src.getSheetByName(name), to = ss.getSheetByName(name);
      if (!from || !to) return;
      const data = from.getDataRange().getValues();
      to.clearContents();
      if (to.getMaxColumns() < data[0].length) to.insertColumnsAfter(to.getMaxColumns(), data[0].length - to.getMaxColumns());
      if (to.getMaxRows() < data.length) to.insertRowsAfter(to.getMaxRows(), data.length - to.getMaxRows());
      to.getRange(1, 1, data.length, data[0].length).setValues(data);
    });
    const sh = ss.getSheetByName(RECORDS_SHEET);
    migrateSheet_(sh); formatRecordsSheet_(sh, true);
    clearFolderCache_();
  } finally { lock.releaseLock(); }
  return getBackupInfo();
}

/** تشغيل/إيقاف النسخ التلقائي الأسبوعي (كل جمعة 2 فجراً) */
function setAutoBackup(on) {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoBackup').forEach(t => ScriptApp.deleteTrigger(t));
  if (on) ScriptApp.newTrigger('autoBackup').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(2).everyWeeks(1).create();
  return !!on;
}
function autoBackup() { backupInternal_('أسبوعية تلقائية'); }

/* ===================== القراءة الذكية (Gemini) ===================== */
/*
 * يقرأ صورة الكتاب بالذكاء الاصطناعي. إذا فشل لأي سبب (المفتاح، الحد اليومي، توقف الخدمة)
 * يرجع البرنامج تلقائياً إلى القراءة العادية (OCR) ولا يتوقف العمل.
 */
const GEMINI_BASE_ = 'https://generativelanguage.googleapis.com/v1beta';

function geminiConf_() {
  const p = PropertiesService.getScriptProperties();
  return { key: p.getProperty('GEMINI_KEY') || '', on: p.getProperty('GEMINI_ON') === '1', model: p.getProperty('GEMINI_MODEL') || '' };
}

function getGeminiStatus() {
  const c = geminiConf_();
  return { on: c.on, hasKey: !!c.key, keyHint: c.key ? '••••••' + c.key.slice(-4) : '', model: c.model || '' };
}

/** o = {key (اختياري), on} — المفتاح يُحفظ في خصائص السكربت، لا في قاعدة البيانات */
function saveGeminiSettings(o) {
  const p = PropertiesService.getScriptProperties();
  if (o && typeof o.key === 'string' && o.key.trim()) { p.setProperty('GEMINI_KEY', o.key.trim()); ['GEMINI_MODEL', 'GEMINI_MODELS'].forEach(k => p.deleteProperty(k)); CacheService.getScriptCache().remove('GEMINI_DOWN'); }
  if (o && o.removeKey) { p.deleteProperty('GEMINI_KEY'); p.deleteProperty('GEMINI_MODEL'); p.setProperty('GEMINI_ON', '0'); }
  if (o && typeof o.on === 'boolean') p.setProperty('GEMINI_ON', o.on ? '1' : '0');
  return getGeminiStatus();
}

/** قائمة نماذج Flash المتاحة لهذا المفتاح مرتبة من الأفضل (تُحفظ يوماً واحداً) */
function geminiModels_(key, force) {
  const p = PropertiesService.getScriptProperties();
  const cached = p.getProperty('GEMINI_MODELS'), ts = +p.getProperty('GEMINI_MODELS_TS') || 0;
  if (cached && !force && Date.now() - ts < 86400000) return JSON.parse(cached);
  const r = UrlFetchApp.fetch(GEMINI_BASE_ + '/models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw geminiError_(r.getResponseCode(), r.getContentText());
  const all = (JSON.parse(r.getContentText()).models || [])
    .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
    .map(m => m.name.replace(/^models\//, ''));
  const ver = n => { const m = n.match(/^gemini-(\d+(?:\.\d+)?)/); return m ? parseFloat(m[1]) : 0; };
  const byVer = a => a.sort((x, y) => ver(y) - ver(x));
  const stable = byVer(all.filter(n => /^gemini-\d+(\.\d+)?-flash$/.test(n)));
  const latest = all.filter(n => n === 'gemini-flash-latest');
  const other = byVer(all.filter(n => /flash/.test(n) && !/lite|image|tts|live|audio|embed|thinking/.test(n)
    && stable.indexOf(n) < 0 && latest.indexOf(n) < 0));
  const lite = byVer(all.filter(n => /^gemini-\d+(\.\d+)?-flash-lite$/.test(n)));
  let list = stable.concat(latest, other, lite);
  if (!list.length) list = ['gemini-flash-latest'];
  list = list.slice(0, 6);
  p.setProperty('GEMINI_MODELS', JSON.stringify(list)); p.setProperty('GEMINI_MODELS_TS', String(Date.now()));
  return list;
}

/**
 * يرسل الطلب لأول نموذج يعمل: إذا كان النموذج مزدحماً (5xx) أو انتهى حده (429) أو غير موجود (404)
 * يجرب النموذج التالي تلقائياً. يرجع {res, model}
 */
function geminiCall_(key, body, skip) {
  const p = PropertiesService.getScriptProperties();
  let list = geminiModels_(key).filter(m => !(skip || []).includes(m));
  const last = p.getProperty('GEMINI_MODEL');
  if (last && list.indexOf(last) > 0) list = [last].concat(list.filter(m => m !== last));   // آخر نموذج نجح أولاً
  let lastErr = null;
  // «مزدحم» (503) أو «انتهى الحد» (429) يرجع بسرعة: نجرب لحد 5 نماذج (ومنها الخفيفة lite) ما دام الوقت أقل من 40 ثانية
  const t0 = Date.now();
  for (let i = 0; i < Math.min(list.length, 5) && (i < 2 || Date.now() - t0 < 40000); i++) {
    const model = list[i];
    // تقليل «التفكير» يسرّع الرد كثيراً (القراءة لا تحتاج تفكيراً طويلاً)
    const fast = JSON.parse(JSON.stringify(body));
    fast.generationConfig = Object.assign({}, fast.generationConfig || {}, {
      thinkingConfig: /^gemini-2\./.test(model) ? { thinkingBudget: 0 } : { thinkingLevel: 'MINIMAL' } });   // أسرع: بدون تفكير
    const send = b => UrlFetchApp.fetch(GEMINI_BASE_ + '/models/' + model + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(b), muteHttpExceptions: true
    });
    let r;
    try { r = send(fast); } catch (e) { lastErr = new Error('انتهت مهلة الاتصال بـ Gemini'); lastErr.code = 504; continue; }
    if (r.getResponseCode() === 400 && /think/i.test(r.getContentText())) r = send(body);   // النموذج لا يدعم الإعداد
    const code = r.getResponseCode();
    if (code === 200) { p.setProperty('GEMINI_MODEL', model); return { res: r, model: model }; }
    lastErr = geminiError_(code, r.getContentText());
    if (code === 400 || code === 401 || code === 403) throw lastErr;      // مشكلة بالمفتاح: لا فائدة من نموذج آخر
    if (code === 404) { p.deleteProperty('GEMINI_MODELS'); }
  }
  throw lastErr || new Error('تعذّر الاتصال بـ Gemini');
}

/** يحوّل خطأ الصلاحية من Apps Script إلى رسالة عربية واضحة */
function permError_(e) {
  if (/permission|UrlFetchApp|external_request/i.test(String(e && e.message))) {
    return new Error('البرنامج يحتاج صلاحية «الاتصال بخدمة خارجية»: من محرر Apps Script اختاري الدالة testGemini واضغطي Run ووافقي على الصلاحية، ثم احفظي المفتاح مرة ثانية.');
  }
  return e;
}

function geminiError_(code, body) {
  let msg = '';
  try { msg = JSON.parse(body).error.message || ''; } catch (e) {}
  let ar;
  if (code === 400 && /API key|API_KEY/i.test(msg)) ar = 'مفتاح Gemini غير صحيح';
  else if (code === 400) ar = 'طلب غير صالح';
  else if (code === 401 || code === 403) ar = 'المفتاح لا يملك صلاحية أو الخدمة غير مفعّلة';
  else if (code === 404) ar = 'نموذج Gemini غير متاح';
  else if (code === 429) ar = 'انتهى الحد المسموح من Gemini حالياً (يتجدد يومياً)';
  else if (code >= 500) ar = 'خدمة Gemini متوقفة مؤقتاً';
  else ar = 'خطأ من Gemini (' + code + ')';
  const e = new Error(ar + (msg ? ' — [' + code + '] ' + msg.slice(0, 160) : ' [' + code + ']')); e.code = code; return e;
}

const CAT_RULES_ = {
  'كتب رسمية': 'الموضوع (subject): نص سطر «م/» أو «الموضوع» كما هو مكتوب، بدون «م/».',
  'أخرى': 'الموضوع (subject): نص سطر «م/» أو «الموضوع» كما هو مكتوب، بدون «م/».',
  'مذكرات داخلية': 'هذه مذكرة داخلية بين أقسام الشركة. الموضوع (subject): نص سطر «م/». الجهة المرسلة: القسم الذي أصدر المذكرة (من الترويسة أو «القسم:»). الجهة المرسل إليها: القسم أو الأقسام بعد «الى/».',
  'أوامر إدارية': 'هذا أمر إداري ولا يوجد فيه «م/». الموضوع (subject): اكتب أنت خلاصة الأمر بجملة واحدة واضحة (من 6 إلى 20 كلمة) تذكر القرار والأسماء المهمة، مثل: «منح الموظفة مريم نورس مصطفى إجازة أمومة لمدة سنة» أو «ترقية الموظفين المدرجة أسماؤهم في القائمة المرفقة». لا تبدأ بكلمة «استناداً».',
  'إضبارات العقود': 'هذا كتاب يخص عقداً. الموضوع (subject): نص سطر «م/» (مثل «عقد تجهيز خدمة الانترنت»). الجهة المرسل إليها غالباً هي الشركة العامة للفحص والتأهيل الهندسي.'
};

function geminiPrompt_(category) {
  return [
    'أنت موظف أرشيف خبير. أمامك صورة الصفحة الأولى من كتاب عراقي رسمي ممسوح ضوئياً، يخص «' + COMPANY_NAME + '».',
    'استخرج البيانات التالية بدقة من الصورة فقط، ولا تخترع أي معلومة. إذا لم تجد حقلاً اتركه فارغاً "".',
    '- number: رقم الكتاب الموجود بعد كلمة «العدد» في أعلى الكتاب تحت الترويسة، كاملاً بالجزء المطبوع والجزء المكتوب بخط اليد، مثل 4/12/01/26116 أو 07/3811. اكتبه بنفس ترتيب قراءته بالكتاب من اليمين لليسار: الأجزاء الصغيرة أولاً والرقم المتسلسل الطويل (المكتوب باليد غالباً) آخراً. حوّل الأرقام العربية إلى 0-9. لا تأخذ أبداً رقم ختم «رقم الواردة» ولا الأرقام المذكورة داخل نص الكتاب.',
    '- date: تاريخ الكتاب بعد كلمة «التاريخ» في أعلى الكتاب بصيغة YYYY/MM/DD. لا تأخذ تاريخ ختم «رقم الواردة» ولا تاريخ التوقيع ولا التواريخ داخل النص. إذا كان اليوم أو الشهر غير مقروء اترك الحقل فارغاً.',
    '- sender: الجهة المرسلة كاملة من الترويسة العربية بالتسلسل مفصولة بـ « / »: الوزارة / الدائرة / القسم، أو الشركة / القسم (أضف القسم من سطر «القسم:» أو «شعبة» إن وجد). إذا كانت الجهة شركة أو معهد فابدأ بها ولا تكتب الوزارة. لا تكتب «جمهورية العراق».',
    '- recipient: الجهة المرسل إليها كاملة من سطر «الى/» (مع السطر التالي إن كان تكملة). لا تأخذ قائمة «نسخة منه الى».',
    '- bookType: «صادر» إذا كانت الجهة المرسلة هي ' + COMPANY_NAME + '، و«وارد» إذا كانت جهة أخرى أو وُجد ختم «رقم الواردة»، وإلا «أخرى».',
    '- summary: خلاصة مضمون الكتاب بجملة أو جملتين.',
    CAT_RULES_[category] || 'الموضوع (subject): نص سطر «م/» إن وجد، وإلا خلاصة قصيرة لمضمون الكتاب.',
    'اكتب النصوص بالعربية كما وردت في الكتاب (وللكتب الإنجليزية بالإنجليزية).',
    '- upsideDown: true إذا كانت صورة الصفحة مقلوبة رأساً على عقب، وإلا false.'
  ].join('\n');
}

/** صور أعلى الكتاب المكبّرة والموضّحة (للعدد والتاريخ) */
function geminiZoomParts_(top) {
  const list = (Array.isArray(top) ? top : [top]).filter(Boolean).slice(0, 3);
  if (!list.length) return [];
  const LABELS = [
    'تكبير للجهة اليمنى من أعلى الكتاب (هنا «العدد» و«التاريخ» بكتب شركتنا والقسم).',
    'تكبير للجهة اليسرى من أعلى الكتاب (هنا «العدد» و«التاريخ» بكتب أغلب الجهات الأخرى).',
    'تكبير لمنطقة «الى/» و«م/» (الموضوع) والجهة المرسل إليها.'
  ];
  const out = [{ text: 'الصور التالية أجزاء مكبّرة وموضّحة من نفس الكتاب. اقرأ منها «العدد» و«التاريخ» رقماً رقماً (المطبوع والمكتوب بخط اليد)، ' +
    'واقرأ الموضوع والجهة المرسل إليها حرفاً حرفاً. إذا اختلفت عن الصورة الأولى فاعتمد الصور المكبّرة.' }];
  list.forEach((b, i) => { out.push({ text: 'صورة مكبّرة ' + (i + 1) + ': ' + (LABELS[i] || '') }); out.push({ inline_data: { mime_type: 'image/jpeg', data: b } }); });
  return out;
}

function geminiExtract_(imageB64, category, topB64) {
  const c = geminiConf_();
  if (!c.on || !c.key) throw new Error('القراءة الذكية غير مفعّلة');
  const body = {
    contents: [{ parts: [{ text: geminiPrompt_(category) }, { inline_data: { mime_type: 'image/jpeg', data: imageB64 } }].concat(geminiZoomParts_(topB64)) }],
    generationConfig: {
      temperature: 0, maxOutputTokens: 1024, responseMimeType: 'application/json',
      responseSchema: { type: 'OBJECT', properties: {
        number: { type: 'STRING' }, date: { type: 'STRING' }, subject: { type: 'STRING' }, sender: { type: 'STRING' },
        recipient: { type: 'STRING' }, bookType: { type: 'STRING', enum: BOOK_TYPES }, summary: { type: 'STRING' },
        upsideDown: { type: 'BOOLEAN' } } }
    }
  };
  // إذا رجع النموذج بدون نتيجة نجرب نموذجاً ثانياً، ونسجّل السبب حتى يظهر للمستخدم
  const tried = [];
  let f = null, model = '', reason = '';
  for (let k = 0; k < 2 && !f; k++) {
    let got;
    try { got = geminiCall_(c.key, body, tried); } catch (e) { if (tried.length) break; throw e; }
    model = got.model; tried.push(model);
    const j = JSON.parse(got.res.getContentText());
    const cand = (j.candidates || [])[0] || {};
    const txt = ((cand.content || {}).parts || []).filter(x => !x.thought).map(x => x.text || '').join('').trim();
    if (txt) {
      try { f = JSON.parse(txt.replace(/^```(?:json)?\s*|\s*```$/g, '')); break; }
      catch (e) { reason = 'رد غير مكتمل'; }
    } else {
      const fb = (j.promptFeedback || {}).blockReason;
      reason = (cand.finishReason ? 'السبب: ' + cand.finishReason : 'بدون سبب') + (fb ? ' / ' + fb : '');
    }
    Logger.log('Gemini بدون نتيجة: ' + model + ' — ' + reason);
    PropertiesService.getScriptProperties().deleteProperty('GEMINI_MODEL');   // لا نبدأ بهذا النموذج مرة ثانية
  }
  if (!f) { const e = new Error('لم يُرجع Gemini نتيجة (' + model + ' — ' + reason + ')'); e.code = 422; throw e; }
  const norm = v => clean_(toWesternDigits_(v || ''));
  const out = {
    number: normNum_(norm(f.number)), date: '', title: norm(f.subject), sender: norm(f.sender),
    recipient: norm(f.recipient), subject: norm(f.summary), bookType: BOOK_TYPES.indexOf(f.bookType) >= 0 ? f.bookType : ''
  };
  const d = toWesternDigits_(f.date || '').match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (d) out.date = fmtDate_(d[1], d[2], d[3]);
  PropertiesService.getScriptProperties().setProperty('GEMINI_MODEL', model);
  return { fields: out, model: model, text: JSON.stringify(f, null, 2), upsideDown: f.upsideDown === true };
}

/** زر «اختبار» في الإعدادات */
function testGemini() {
  CacheService.getScriptCache().remove('GEMINI_DOWN');
  try { return testGeminiInner_(); } catch (e) { throw permError_(e); }
}
function testGeminiInner_() {
  const c = geminiConf_();
  if (!c.key) throw new Error('لم يُحفظ مفتاح Gemini بعد');
  geminiModels_(c.key, true);
  const got = geminiCall_(c.key, { contents: [{ parts: [{ text: 'أجب بكلمة واحدة: جاهز' }] }] });
  Logger.log('Gemini يعمل — النموذج: ' + got.model);
  return { ok: true, model: got.model };
}

/**
 * القراءة الذكية: Gemini فقط. إذا لم يكن مفعّلاً أو فشل، يرجع needOcr
 * فيجهّز المتصفح صور القراءة العادية ويستدعي ocrImage (هكذا لا تُرسل صور زائدة)
 */
function readBook(page, category, force, top) {
  const c = geminiConf_();
  if (!c.on || !c.key) return { needOcr: true, notice: '' };
  // «استراحة»: إذا فشل Gemini قبل قليل لا نجربه 10 دقائق (حتى لا ينتظر كل كتاب دقيقة)
  const cache = CacheService.getScriptCache();
  if (force) cache.remove('GEMINI_DOWN');            // زر «إعادة القراءة التلقائية»
  const down = cache.get('GEMINI_DOWN');
  if (down) return { needOcr: true, notice: down + ' — سنعيد تجربة القراءة الذكية بعد دقائق', paused: true };
  const t0 = Date.now();
  try {
    const g = geminiExtract_(page, category, top);
    return { engine: 'gemini', model: g.model, fields: g.fields, text: g.text, ms: Date.now() - t0, rotated: g.upsideDown ? 180 : 0 };
  } catch (e) {
    const err = permError_(e);
    // انتهى الحد اليومي: استراحة 10 دقائق. خدمة مزدحمة: استراحة دقيقة وحدة بس
    if (e.code === 429) cache.put('GEMINI_DOWN', err.message.slice(0, 200), 600);
    else if (!e.code || e.code >= 500) cache.put('GEMINI_DOWN', err.message.slice(0, 200), 60);
    return { needOcr: true, notice: err.message, ms: Date.now() - t0, retry: !!(e.code && (e.code >= 500 || e.code === 422)) };
  }
}

/**
 * يضيف أقسام الشركة الرسمية (21 قسماً) مرة واحدة.
 * الأقسام التجريبية القديمة تُحذف فقط إذا لم يُؤرشف فيها أي كتاب، وإلا تبقى في آخر القائمة.
 * الأقسام التي أضافها المستخدم بنفسه تبقى كما هي.
 */
function importCompanyDepartments_(ss) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('DEPTS_2013') === '1') return;
  const cur = getDepartments_(ss);
  const used = {};
  const sh = ss.getSheetByName(RECORDS_SHEET), last = sh.getLastRow();
  if (last > 1) sh.getRange(2, COL['القسم'] + 1, last - 1, 1).getDisplayValues().forEach(r => used[r[0]] = true);
  const oldDefaults = PREV_DEFAULT_DEPARTMENTS.concat(OLD_DEFAULT_DEPARTMENTS);
  const keep = cur.filter(d => COMPANY_DEPARTMENTS.indexOf(d) < 0 && (used[d] || oldDefaults.indexOf(d) < 0));
  writeDepartments_(ss, COMPANY_DEPARTMENTS.concat(keep));
  props.setProperty('DEPTS_2013', '1');
  Logger.log('تمت إضافة أقسام الشركة (' + COMPANY_DEPARTMENTS.length + ' قسماً)' + (keep.length ? '، وبقيت: ' + keep.join('، ') : ''));
}

/* ===================== السكانر (Avision AV332U) ===================== */
/*
 * المتصفح لا يستطيع تشغيل السكانر مباشرة. الحل:
 * Avision Button Manager V2 يحفظ كل مسح (PDF) في مجلد «صندوق السكانر»
 * المتزامن مع Google Drive (عبر Google Drive للحاسبة)، والبرنامج يعرض آخر المسوحات منه.
 * بعد حفظ الكتاب في الأرشيف تُنقل مسوحاته إلى «تمت أرشفتها» داخل نفس الصندوق.
 */
const SCAN_INBOX = 'صندوق السكانر';
const SCAN_DONE = 'تمت أرشفتها';

function childFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function scanInbox_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SCAN_INBOX_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = childFolder_(getRoot_(), SCAN_INBOX);
  props.setProperty('SCAN_INBOX_ID', f.getId());
  return f;
}

/** آخر المسوحات الموجودة في الصندوق (الأحدث أولاً) */
function getScanInbox() {
  const inbox = scanInbox_();
  const files = []; const it = inbox.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (!/pdf|image/i.test(f.getMimeType())) continue;
    const t = f.getDateCreated();
    files.push({ id: f.getId(), name: f.getName(), size: f.getSize(), t: t.getTime(),
      date: Utilities.formatDate(t, 'Asia/Baghdad', 'yyyy/MM/dd HH:mm') });
  }
  files.sort((a, b) => b.t - a.t);
  return { files: files.slice(0, 40), url: inbox.getUrl(), name: inbox.getName() };
}

/** محتوى مسح واحد (للمتصفح) */
function getScanFile(id) {
  const f = DriveApp.getFileById(id);
  const inboxId = scanInbox_().getId(); let ok = false; const ps = f.getParents();
  while (ps.hasNext()) if (ps.next().getId() === inboxId) ok = true;
  if (!ok) throw new Error('الملف ليس في صندوق السكانر');
  if (f.getSize() > 35 * 1024 * 1024) throw new Error('الملف كبير جداً (أكثر من 35 ميگا) — قلّلي الدقة في إعدادات السكانر');
  return { name: f.getName(), mime: f.getMimeType(), b64: Utilities.base64Encode(f.getBlob().getBytes()) };
}

function markScansDone_(ids) {
  const inbox = scanInbox_(), done = childFolder_(inbox, SCAN_DONE);
  ids.forEach(id => { try { DriveApp.getFileById(id).moveTo(done); } catch (e) {} });
}

/* شعار الشركة العامة للفحص والتأهيل الهندسي (WebP بخلفية شفافة، 320 بكسل) */
const COMPANY_LOGO = 'data:image/webp;base64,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';

/** مرة وحدة: أرقام الكتب المحفوظة سابقاً ترجع لترتيب قراءتها (من اليمين) وتُعرض صح بالجدول */
function fixOldNumbers_(ss) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('NUM_RTL_1') === '1') return;
  const sh = ss.getSheetByName(RECORDS_SHEET), last = sh.getLastRow();
  if (last > 1) {
    const rng = sh.getRange(2, COL['رقم الكتاب'] + 1, last - 1, 1);
    rng.setValues(rng.getDisplayValues().map(r => [r[0] ? rtlNum_(normNum_(r[0])) : '']));
  }
  props.setProperty('NUM_RTL_1', '1');
}

/* ===================== اسم القسم (من الإعدادات) ===================== */
/** القسم اللي يستعمل البرنامج: يظهر بالواجهة الرئيسية وينحفظ ويا كل كتاب */
function deptName_() { return PropertiesService.getScriptProperties().getProperty('DEPT_NAME') || ''; }
function saveDeptName(name) {
  name = String(name || '').replace(/\s+/g, ' ').trim().slice(0, 80);
  const p = PropertiesService.getScriptProperties();
  if (name) p.setProperty('DEPT_NAME', name); else p.deleteProperty('DEPT_NAME');
  return name;
}

/* ===================== مساحة Google Drive ===================== */
const STORAGE_FULL_MSG_ = 'مساحة Google Drive ممتلئة، فما انحفظ الكتاب. فرّغي مساحة (احذفي ملفات غير مهمة وفرّغي سلة المهملات) أو زيدي المساحة، وبعدها اضغطي «إعادة المحاولة».';
/** المساحة المستعملة من Drive: used/limit بالبايت (limit = 0 يعني بلا حد) */
function storageInfo_() {
  try {
    const used = DriveApp.getStorageUsed(), limit = DriveApp.getStorageLimit();
    return { used: used, limit: limit > 0 ? limit : 0 };
  } catch (e) { return null; }
}

/* ===================== دخول الأقسام (اسم القسم + الباسوورد) ===================== */
/*
 * كل قسم إله باسوورد. الدخول يرجّع «رمز جلسة» يبقى بالمتصفح لحد ما يضغط «خروج».
 * إدارة الأقسام (إضافة، تعديل، حذف، تغيير الباسوورد) بباسوورد «مدير النظام».
 * الباسووردات تنحفظ مشفّرة (SHA-256) بخصائص السكربت، مو بقاعدة البيانات.
 */
function hash_(pw) {
  const salt = 'arsheef:' + ScriptApp.getScriptId();
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(pw), Utilities.Charset.UTF_8));
}
function deptPw_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('DEPT_PW') || '{}'); } catch (e) { return {}; } }
function saveDeptPw_(m) { PropertiesService.getScriptProperties().setProperty('DEPT_PW', JSON.stringify(m)); }
function checkPw_(pw) { pw = String(pw || ''); if (pw.length < 4) throw new Error('الباسوورد لازم يكون 4 أحرف أو أرقام على الأقل'); return pw; }
function setPw_(name, pw) { const m = deptPw_(); m[name] = hash_(checkPw_(pw)); saveDeptPw_(m); }
/** تغيير اسم القسم (أو حذفه إذا الاسم الجديد فارغ) بالباسووردات والجلسات المفتوحة */
function renamePw_(oldName, newName) {
  const m = deptPw_();
  if (m[oldName]) { if (newName) m[newName] = m[oldName]; delete m[oldName]; saveDeptPw_(m); }
  const props = PropertiesService.getScriptProperties(), all = props.getProperties();
  Object.keys(all).filter(k => k.indexOf('TK_') === 0).forEach(k => {
    try { const t = JSON.parse(all[k]); if (t.d === oldName) { if (newName) { t.d = newName; props.setProperty(k, JSON.stringify(t)); } else props.deleteProperty(k); } } catch (e) {}
  });
}
function newToken_(d, admin) {
  const tok = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('TK_' + tok, JSON.stringify({ d: d, a: admin ? 1 : 0, t: Date.now() }));
  return tok;
}
function readToken_(tok) {
  if (!tok || !/^[0-9a-f]{32}$/.test(tok)) return null;
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('TK_' + tok) || 'null'); } catch (e) { return null; }
}
/* خروج تلقائي: كل دخول ينتهي الساعة 2 الظهر (بتوقيت بغداد) حتى لو المستخدم نسى يضغط «خروج» */
const LOGOUT_HOUR = 14;
function sessionExpiry_(t) {
  const d = new Date(t), utcHour = LOGOUT_HOUR - 3;          // بغداد = UTC+3
  let exp = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), utcHour, 0, 0);
  while (exp <= t) exp += 86400000;
  return exp;
}
function sessionInfo_(tok) {
  const t = readToken_(tok);
  if (!t || !t.u) return null;
  const exp = sessionExpiry_(t.t);
  if (Date.now() >= exp) { logout(tok); return null; }
  const u = findUser_(getUsers_(), t.u);
  if (!u) return null;
  return { dept: u.d || deptName_(), user: u.u, admin: !!u.a, exp: exp };
}
function sessDeptSoft_(tok) { const s = sessionInfo_(tok); return s ? s.dept : ''; }
function sessDept_(tok) { const s = sessionInfo_(tok); if (s) return s.dept || deptName_(); const d = ''; if (!d) throw new Error('انتهى الدخول — ارجعي للرئيسية وادخلي للقسم مرة ثانية'); return d; }

/** دخول القسم: اسم القسم + الباسوورد */
function loginDept(name, pw) {
  if (getDepartments_().indexOf(name) < 0) throw new Error('القسم غير موجود');
  const h = deptPw_()[name];
  if (!h) throw new Error('هذا القسم ما إله باسوورد بعد — مدير النظام يحدده من «إدارة الأقسام»');
  Utilities.sleep(400);                       // يبطّئ تجربة الباسووردات
  if (h !== hash_(pw)) throw new Error('الباسوورد غلط');
  return { token: newToken_(name, false), dept: name };
}
function logout(tok) { if (tok && /^[0-9a-f]{32}$/.test(tok)) PropertiesService.getScriptProperties().deleteProperty('TK_' + tok); return true; }

/** دخول مدير النظام. أول مرة: الباسوورد اللي ينكتب يصير باسوورد المدير */
function adminLogin(pw) {
  const props = PropertiesService.getScriptProperties(), cur = props.getProperty('ADMIN_PW');
  if (!cur) { props.setProperty('ADMIN_PW', hash_(checkPw_(pw))); }
  else { Utilities.sleep(400); if (cur !== hash_(pw)) throw new Error('باسوورد مدير النظام غلط'); }
  // جلسات المدير القديمة (أكثر من 3 ساعات) تنمسح
  const all = props.getProperties();
  Object.keys(all).filter(k => k.indexOf('TK_') === 0).forEach(k => { try { const t = JSON.parse(all[k]); if (t.a && Date.now() - t.t > 3 * 3600000) props.deleteProperty(k); } catch (e) {} });
  return { token: newToken_('', true) };
}
function requireAdmin_(tok) {
  const t = readToken_(tok);
  if (!t || !t.a || Date.now() - t.t > 3 * 3600000) throw new Error('لازم تدخلين بباسوورد مدير النظام مرة ثانية');
}
/** المدير يحدد أو يغيّر باسوورد قسم */
function setDeptPassword(tok, name, pw) {
  requireAdmin_(tok);
  if (getDepartments_().indexOf(name) < 0) throw new Error('القسم غير موجود');
  setPw_(name, pw);
  return Object.keys(deptPw_());
}
/** المدير يغيّر باسوورده */
function changeAdminPassword(tok, pw) {
  requireAdmin_(tok);
  PropertiesService.getScriptProperties().setProperty('ADMIN_PW', hash_(checkPw_(pw)));
  return true;
}

/* ===================== حساب البرنامج: اسم القسم + اسم المستخدم + كلمة المرور ===================== */
/*
 * أول مرة: تنكتب البيانات الثلاثة وتنحفظ. بعدها أي حاسبة تفتح البرنامج تطلع لها شاشة الدخول
 * (اسم القسم مكتوب فوق، وتنكتب اسم المستخدم وكلمة المرور).
 */
/* ---- المستخدمين: كل مستخدم إله قسم واسم مستخدم وكلمة مرور. أول حساب ينحفظ هو «المدير» ---- */
function getUsers_() {
  const props = PropertiesService.getScriptProperties();
  let list = [];
  try { list = JSON.parse(props.getProperty('USERS') || '[]'); } catch (e) {}
  if (!list.length && props.getProperty('APP_PW'))            // الحساب القديم يصير المدير
    list = [{ d: deptName_(), u: props.getProperty('APP_USER') || '', h: props.getProperty('APP_PW'), a: 1 }];
  return list;
}
function saveUsers_(list) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('USERS', JSON.stringify(list));
  const adm = list.filter(x => x.a)[0];
  if (adm) { props.setProperty('APP_USER', adm.u); props.setProperty('APP_PW', adm.h); props.setProperty('DEPT_NAME', adm.d); }
}
function findUser_(list, name) { const k = String(name || '').trim().toLowerCase(); return list.filter(x => x.u.toLowerCase() === k)[0]; }
function authOn_() { return getUsers_().length > 0; }
function userToken_(user) {
  const tok = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('TK_' + tok, JSON.stringify({ u: user, t: Date.now() }));
  return tok;
}
function cleanUser_(u) { u = String(u || '').trim().slice(0, 40); if (!u) throw new Error('اكتبي اسم المستخدم'); return u; }
function cleanDept_(d) { d = String(d || '').replace(/\s+/g, ' ').trim().slice(0, 80); if (!d) throw new Error('اكتبي اسم القسم'); return d; }
function requireAppAdmin_(tok) { const s = sessionInfo_(tok); if (!s || !s.admin) throw new Error('هاي الصلاحية للمدير بس'); return s; }

/** أول مرة فقط: حفظ اسم القسم واسم المستخدم وكلمة المرور (يصير المدير) */
function setupAccount(dept, user, pw) {
  if (authOn_()) throw new Error('الحساب محفوظ من قبل — ادخلي باسم المستخدم وكلمة المرور');
  const u = { d: cleanDept_(dept), u: cleanUser_(user), h: hash_(checkPw_(pw)), a: 1 };
  saveUsers_([u]);
  return { token: userToken_(u.u), dept: u.d, user: u.u, admin: true, exp: sessionExpiry_(Date.now()) };
}
/** الدخول */
function appLogin(user, pw) {
  if (!authOn_()) throw new Error('ما محفوظ حساب بعد');
  Utilities.sleep(400);
  const u = findUser_(getUsers_(), user);
  if (!u || hash_(pw) !== u.h) throw new Error('اسم المستخدم أو كلمة المرور غلط');
  return { token: userToken_(u.u), dept: u.d, user: u.u, admin: !!u.a, exp: sessionExpiry_(Date.now()) };
}
/** من الإعدادات (المدير): تغيير قسمه واسمه، وكلمة المرور إذا انكتبت. أول مرة: يسوي حساب المدير */
function saveAccount(tok, dept, user, pw) {
  const first = !authOn_();
  if (first) { if (!pw) throw new Error('اكتبي كلمة المرور'); const r = setupAccount(dept, user, pw); return r; }
  const s = requireAppAdmin_(tok), list = getUsers_(), me = findUser_(list, s.user);
  const nu = cleanUser_(user), other = findUser_(list, nu);
  if (other && other !== me) throw new Error('اسم المستخدم «' + nu + '» موجود');
  me.d = cleanDept_(dept); if (me.u !== nu) { renameTokens_(me.u, nu); me.u = nu; }
  if (pw) me.h = hash_(checkPw_(pw));
  saveUsers_(list);
  return { dept: me.d, user: me.u, admin: true, token: '', exp: 0 };
}
function renameTokens_(oldU, newU) {
  const props = PropertiesService.getScriptProperties(), all = props.getProperties();
  Object.keys(all).filter(k => k.indexOf('TK_') === 0).forEach(k => {
    try { const t = JSON.parse(all[k]); if (t.u === oldU) { if (newU) { t.u = newU; props.setProperty(k, JSON.stringify(t)); } else props.deleteProperty(k); } } catch (e) {}
  });
}
/** قائمة المستخدمين (للمدير) */
function listUsers(tok) { requireAppAdmin_(tok); return getUsers_().map(x => ({ dept: x.d, user: x.u, admin: !!x.a })); }
/** إضافة مستخدم: اسم القسم + اسم المستخدم + كلمة المرور */
function addUser(tok, dept, user, pw) {
  requireAppAdmin_(tok);
  const list = getUsers_(), u = { d: cleanDept_(dept), u: cleanUser_(user), h: hash_(checkPw_(pw)), a: 0 };
  if (findUser_(list, u.u)) throw new Error('اسم المستخدم «' + u.u + '» موجود');
  list.push(u); saveUsers_(list);
  return listUsers(tok);
}
/** تعديل مستخدم (كلمة المرور اختيارية) */
function updateUser(tok, oldUser, dept, user, pw) {
  requireAppAdmin_(tok);
  const list = getUsers_(), u = findUser_(list, oldUser);
  if (!u) throw new Error('المستخدم غير موجود');
  const nu = cleanUser_(user), other = findUser_(list, nu);
  if (other && other !== u) throw new Error('اسم المستخدم «' + nu + '» موجود');
  u.d = cleanDept_(dept);
  if (u.u !== nu) { renameTokens_(u.u, nu); u.u = nu; }
  if (pw) u.h = hash_(checkPw_(pw));
  saveUsers_(list);
  return listUsers(tok);
}
/** حذف مستخدم (المدير ما ينحذف) */
function deleteUser(tok, user) {
  requireAppAdmin_(tok);
  const list = getUsers_(), u = findUser_(list, user);
  if (!u) throw new Error('المستخدم غير موجود');
  if (u.a) throw new Error('ما يصير تحذفين حساب المدير');
  saveUsers_(list.filter(x => x !== u)); renameTokens_(u.u, '');
  return listUsers(tok);
}

/* ===================== حذف كتاب من الأرشيف ===================== */
/** يمسح سطر الكتاب من الجدول، ويودي ملف PDF لسلة المهملات بالدرايف (يرجع خلال 30 يوم) */
function deleteRecord(tok, url) {
  if (authOn_()) sessDept_(tok);
  url = String(url || ''); if (!url) throw new Error('الكتاب غير محدد');
  const sh = getDb_().getSheetByName(RECORDS_SHEET), lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const last = sh.getLastRow(); if (last < 2) throw new Error('الكتاب غير موجود');
    const urls = sh.getRange(2, COL['رابط الملف'] + 1, last - 1, 1).getDisplayValues();
    const i = urls.findIndex(r => r[0] === url);
    if (i < 0) throw new Error('الكتاب غير موجود — يمكن انحذف من قبل');
    const id = (url.match(/\/d\/([\w-]+)/) || [])[1];
    if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }
    sh.deleteRow(i + 2);
  } finally { lock.releaseLock(); }
  return true;
}

/* صورة الواجهة الرئيسية (صورتين أرشفة متداخلات، JPEG 1600×480) — تنرسل مرة وحدة وتنحفظ بالمتصفح */
function getBanner() { return HOME_BANNER; }
const HOME_BANNER = 'data:image/jpeg;base64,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';
