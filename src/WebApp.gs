/**
 * Сургалтын төлөвлөгөөний вэб систем — сервер тал.
 * Нийтлэх: Deploy → New deployment → Web app; Execute as: Me; Who has access: Anyone within ach.edu.mn
 */
const ROLES = { ADMIN: 'Админ', REVIEWER: 'Хянагч', APPROVER: 'Батлагч', VIEWER: 'Хэрэглэгч' };
const CC_FIELDS = ['course_code', 'name_mn', 'name_en', 'semester', 'lecture_h', 'seminar_h', 'practice_h', 'self_study_h',
  'course_type', 'course_group', 'dept_code', 'credit_rule', 'credit_override', 'credit_override_note'];
const CATALOG_FIELDS = ['name_mn', 'name_en', 'dept_code', 'course_group', 'course_type', 'credit_rule',
  'lecture_h', 'seminar_h', 'practice_h', 'self_study_h', 'prereq_codes', 'description_mn', 'description_en', 'active'];
const SYNC_FIELDS = ['name_mn', 'name_en', 'dept_code', 'course_group', 'course_type', 'credit_rule', 'lecture_h', 'seminar_h', 'practice_h', 'self_study_h'];

function doGet() {
  const me = currentUser_();
  if (!me.role) return HtmlService.createHtmlOutput(
    `<p style="font-family:Arial;padding:24px">${me.email || 'Таны мэйл'} системд бүртгэлгүй байна. Сургуулийн админд хандана уу.</p>`).setTitle('Сургалтын төлөвлөгөө');
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Сургалтын төлөвлөгөө — Ач АУИС').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- өгөгдлийн туслах ---------- */
function read_(name) {
  const sh = ss_().getSheetByName(name), v = sh.getDataRange().getValues(), head = v[0].map(h => String(h).trim());
  const rows = [];
  v.slice(1).forEach((r, i) => { if (r.some(x => String(x).trim() !== '')) { const o = { _row: i + 2 }; head.forEach((h, j) => { if (h) o[h] = r[j] instanceof Date ? fmtDate_(r[j]) : r[j]; }); rows.push(o); } });
  return { sh, head, rows, values: v };
}
function fmtDate_(d) { return Utilities.formatDate(d, ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }
function s_(v) { return String(v === null || v === undefined ? '' : v).trim(); }
function n_(v) { return Number(v) || 0; }
/** Хүснэгтэд багана байхгүй бол толгойд нэмнэ. */
function ensureCols_(name, cols) {
  const sh = ss_().getSheetByName(name), head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(s_);
  cols.filter(c => !head.includes(c)).forEach(c => { const col = sh.getLastColumn() + 1; if (col > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns()); sh.getRange(1, col).setValue(c); });
}
/** Мөрийн тоо хүрэлцэхгүй бол нэмнэ (Sheets-ийн grid хязгаар). */
function ensureRows_(sh, last) { if (sh.getMaxRows() < last) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows() + 100); }
function setCells_(t, row, obj) {
  Object.keys(obj).forEach(k => { const c = t.head.indexOf(k); if (c >= 0) t.sh.getRange(row, c + 1).setValue(obj[k]); });
}
let LOGBUF_ = [];
function log_(sheet, rid, field, oldV, newV, reason) {
  LOGBUF_.push([now_(), currentUser_().email, sheet, rid, field, s_(oldV), s_(newV), reason || '']);
}
function flushLog_() {
  if (!LOGBUF_.length) return;
  const sh = ss_().getSheetByName('change_log');
  ensureRows_(sh, sh.getLastRow() + LOGBUF_.length);
  sh.getRange(sh.getLastRow() + 1, 1, LOGBUF_.length, 8).setValues(LOGBUF_);
  LOGBUF_ = [];
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Өөр хэрэглэгч засвар хийж байна, дахин оролдоно уу.');
  try { const r = fn(); flushLog_(); return r; } finally { LOGBUF_ = []; SpreadsheetApp.flush(); lock.releaseLock(); }
}

/* ---------- хэрэглэгч, эрх ---------- */
let ME_ = null;
function currentUser_() {
  if (ME_) return ME_;
  const email = s_(Session.getActiveUser().getEmail()).toLowerCase();
  const users = read_('user').rows;
  const u = users.find(o => s_(o.email).toLowerCase() === email);
  let role = u ? s_(u.role) : '';
  // user хуудас хоосон бол эзэмшигч админ (түгжигдэхээс сэргийлж)
  if (!users.length && email && email === s_(Session.getEffectiveUser().getEmail()).toLowerCase()) role = ROLES.ADMIN;
  ME_ = { email, role, program_index: u ? s_(u.program_index) : '', dept_code: u ? s_(u.dept_code) : '' };
  return ME_;
}
function need_(...roles) {
  const me = currentUser_();
  if (!roles.includes(me.role)) throw new Error('Энэ үйлдлийг хийх эрхгүй байна (' + (me.role || 'бүртгэлгүй') + ').');
  return me;
}

/* ---------- ачаалах ---------- */
function api_bootstrap() {
  const me = currentUser_();
  if (!me.role) throw new Error('Бүртгэлгүй хэрэглэгч');
  if (ss_().getSheetByName('course').getLastRow() < 2) withLock_(() => refreshCourseCatalog_());
  const lang = PropertiesService.getScriptProperties().getProperty('lang:' + me.email) || 'mn';
  const i18n = {}; read_('i18n').rows.forEach(o => i18n[s_(o.key)] = { mn: s_(o.mn), en: s_(o.en) });
  return { me, lang, i18n, settings: settings_(), plans: plans_(me), programs: read_('program').rows, depts: read_('department').rows,
    url: ss_().getUrl() };
}
// Вэб апп эзэмшигчийн нэрээр ажилладаг тул хэлний сонголтыг хэрэглэгчийн мэйлээр хадгална
function api_setLang(lang) { lang = lang === 'en' ? 'en' : 'mn'; PropertiesService.getScriptProperties().setProperty('lang:' + currentUser_().email, lang); return lang; }

/** Төлөвлөгөөний жагсаалт + нийт БЦ. Хэрэглэгч дүр зөвхөн Батлагдсан/Архив харна. */
function plans_(me) {
  const prog = {}; read_('program').rows.forEach(p => prog[s_(p.program_index)] = p);
  const cc = read_('curriculum_course').rows;
  const st = settings_();
  return read_('curriculum').rows.map(c => {
    const code = s_(c.curriculum_code), list = cc.filter(r => s_(r.curriculum_code) === code), p = prog[s_(c.program_index)] || {};
    const comp = list.filter(r => s_(r.course_type) === 'Заавал').reduce((a, r) => a + credit_(r, st), 0);
    const total = Math.round((comp + n_(c.required_elective_credits)) * 100) / 100;
    return { code, program_index: s_(c.program_index), abbr: s_(p.abbr), year: s_(c.year), status: s_(c.status) || 'Төсөл',
      label: s_(c.year) + ' ' + s_(p.abbr), profession_mn: s_(p.profession_mn), profession_en: s_(p.profession_en),
      maxSem: n_(p.duration_years) * 2 || 12, total, bench: c.benchmark_total_credits === '' ? null : n_(c.benchmark_total_credits),
      reqEl: n_(c.required_elective_credits), courses: list.length, version: s_(c.version), reviewed_by: s_(c.reviewed_by),
      decision_no: s_(c.decision_no), approved_date: s_(c.approved_date), effective_date: s_(c.effective_date) };
  }).filter(p => me.role !== ROLES.VIEWER || ['Батлагдсан', 'Архив'].includes(p.status));
}
function credit_(r, st) {
  if (s_(r.credit_override) !== '') return n_(r.credit_override);
  const L = n_(r.lecture_h), S = n_(r.seminar_h), P = n_(r.practice_h);
  const v = s_(r.credit_rule) === 'Зуны дадлага' ? P / (n_(st.summer_h_per_credit) || 80) : L / (n_(st.lecture_h_per_credit) || 16) + (S + P) / (n_(st.contact_h_per_credit) || 32);
  return Math.round(v * 100) / 100;
}

/* ---------- төлөвлөгөө ---------- */
function api_plan(code) {
  const me = currentUser_(), plan = plans_(me).find(p => p.code === code);
  if (!plan) throw new Error('Төлөвлөгөө олдсонгүй эсвэл харах эрхгүй.');
  const st = settings_();
  const rows = read_('curriculum_course').rows.filter(r => s_(r.curriculum_code) === code).map(r => {
    const o = { id: s_(r.id), _row: r._row }; CC_FIELDS.forEach(f => o[f] = r[f] === undefined ? '' : r[f]);
    o.total_h = n_(r.lecture_h) + n_(r.seminar_h) + n_(r.practice_h) + n_(r.self_study_h); o.credit = credit_(r, st); return o;
  }).sort((a, b) => n_(a.semester) - n_(b.semester) || s_(a.course_code).localeCompare(s_(b.course_code)));
  return { plan, rows, canEdit: me.role === ROLES.ADMIN && plan.status === 'Төсөл' };
}

function assertEditable_(code) {
  const c = read_('curriculum').rows.find(o => s_(o.curriculum_code) === code);
  if (!c) throw new Error('Төлөвлөгөө олдсонгүй: ' + code);
  if ((s_(c.status) || 'Төсөл') !== 'Төсөл') throw new Error(`${code} "${c.status}" төлөвтэй тул түгжээтэй (P-01). Шинэ хувилбар үүсгэнэ үү.`);
}

/** Хичээл нэмэх/засах. obj.id хоосон бол шинэ. Каталогт байхгүй код бол каталогт нэмнэ. */
function api_saveCourse(code, obj, reason) {
  need_(ROLES.ADMIN);
  return withLock_(() => {
    assertEditable_(code);
    const t = read_('curriculum_course'), cc = s_(obj.course_code).toUpperCase();
    if (!cc) throw new Error('Хичээлийн код хоосон');
    if (!(n_(obj.semester) >= 1)) throw new Error('Улирал буруу');
    const dup = t.rows.find(r => s_(r.curriculum_code) === code && s_(r.course_code) === cc && s_(r.id) !== s_(obj.id));
    if (dup) throw new Error(`${cc} энэ төлөвлөгөөнд аль хэдийн байна (D-03).`);
    const cat = read_('course'), catRow = cat.rows.find(r => s_(r.course_code) === cc);
    const val = {}; CC_FIELDS.forEach(f => { if (obj[f] !== undefined) val[f] = obj[f]; }); val.course_code = cc;
    ['semester', 'lecture_h', 'seminar_h', 'practice_h', 'self_study_h'].forEach(f => val[f] = n_(val[f]));
    if (s_(val.credit_override) !== '' && !s_(val.credit_override_note)) throw new Error('credit_override-д тайлбар заавал (L-13).');
    let rid;
    if (!s_(obj.id)) {
      const maxId = t.rows.reduce((m, r) => Math.max(m, n_(r.id)), 0); rid = String(maxId + 1);
      const row = t.head.map(h => h === 'id' ? rid : h === 'curriculum_code' ? code : (h === 'total_h' || h === 'credit') ? '' : (val[h] !== undefined ? val[h] : ''));
      const at = t.values.length + 1; ensureRows_(t.sh, at);
      t.sh.getRange(at, 2, 1, 2).setNumberFormat('@');
      // L:M (total_h, credit) нь ARRAYFORMULA тул хоосон үлдээнэ
      t.head.forEach((h, j) => { if (h !== 'total_h' && h !== 'credit' && row[j] !== '') t.sh.getRange(at, j + 1).setValue(row[j]); });
      log_('curriculum_course', `${code} / ${cc}`, '(нэмсэн)', '', JSON.stringify(val), reason);
    } else {
      const r = t.rows.find(o => s_(o.id) === s_(obj.id) && s_(o.curriculum_code) === code);
      if (!r) throw new Error('Мөр олдсонгүй');
      rid = s_(r.id);
      const ch = {};
      Object.keys(val).forEach(f => { if (s_(r[f]) !== s_(val[f])) { ch[f] = val[f]; log_('curriculum_course', `${code} / ${cc}`, f, r[f], val[f], reason); } });
      setCells_(t, r._row, ch);
    }
    if (!catRow) {   // каталогт шинэ хичээл
      const row = COURSE_HEAD.map(h => h === 'active' ? 'тийм' : (h === 'total_h' || h === 'credit' || h === 'used_in' || h === 'warning') ? '' : (val[h] !== undefined ? val[h] : ''));
      const at = cat.values.length + 1; ensureRows_(cat.sh, at);
      cat.sh.getRange(at, 1).setNumberFormat('@');
      COURSE_HEAD.forEach((h, j) => { if (row[j] !== '') cat.sh.getRange(at, j + 1).setValue(row[j]); });
      log_('course', cc, '(нэмсэн)', '', val.name_mn, reason);
    }
    return { id: rid, findings: rowFindings_(code, cc) };
  });
}

function api_deleteCourse(code, id, reason) {
  need_(ROLES.ADMIN);
  return withLock_(() => {
    assertEditable_(code);
    const t = read_('curriculum_course'), r = t.rows.find(o => s_(o.id) === s_(id) && s_(o.curriculum_code) === code);
    if (!r) throw new Error('Мөр олдсонгүй');
    const cc = s_(r.course_code);
    const deps = read_('course').rows.filter(o => s_(o.prereq_codes).split(/[,;\s]+/).includes(cc)).map(o => s_(o.course_code));
    const inPlan = new Set(t.rows.filter(o => s_(o.curriculum_code) === code).map(o => s_(o.course_code)));
    const warn = deps.filter(d => inPlan.has(d));
    // ARRAYFORMULA-г эвдэхгүйн тулд мөрийг бүхэлд нь устгана (L:M нь мөр 1-ийн томьёо)
    t.sh.deleteRow(r._row);
    log_('curriculum_course', `${code} / ${cc}`, '(хассан)', JSON.stringify(CC_FIELDS.reduce((o, f) => (o[f] = r[f], o), {})), '', reason);
    return { warn: warn.length ? `${cc} нь ${warn.join(', ')} хичээлийн өмнөх холбоо байсан.` : '' };
  });
}

function api_moveCourse(code, id, sem, reason) {
  const p = api_plan(code), r = p.rows.find(o => o.id === s_(id));
  if (!r) throw new Error('Мөр олдсонгүй');
  return api_saveCourse(code, Object.assign({}, r, { semester: sem }), reason || 'Улирал зөөсөн');
}

/** Нэг мөрийн шалгалт (хадгалсны дараа). */
function rowFindings_(code, cc) {
  const D = {};
  ['program', 'curriculum', 'department', 'curriculum_course', 'cohort', 'course'].forEach(n => D[n] = ss_().getSheetByName(n).getDataRange().getValues());
  return runChecks_(D, settings_()).filter(f => String(f[4]).indexOf(code + ' / ' + cc) === 0 || f[4] === cc)
    .map(f => ({ rule: f[0], severity: f[1], msg: f[5] }));
}

/* ---------- хичээлийн бүртгэл ---------- */
function api_catalog() {
  // Бүртгэлийг төлөвлөгөөнүүдтэй тааруулна: шинэ код нэмэгдэж, used_in/анхааруулга шинэчлэгдэнэ (засварласан утга хэвээр)
  withLock_(() => refreshCourseCatalog_());
  const st = settings_();
  return read_('course').rows.map(r => {
    const o = { course_code: s_(r.course_code), used_in: s_(r.used_in), warning: s_(r.warning) };
    CATALOG_FIELDS.forEach(f => o[f] = r[f] === undefined ? '' : r[f]);
    o.total_h = n_(r.lecture_h) + n_(r.seminar_h) + n_(r.practice_h) + n_(r.self_study_h); o.credit = credit_(r, st);
    return o;
  });
}
/** Каталог засах: Төсөл төлөвтэй бүх төлөвлөгөөнд тусна. Түгжээтэйд тусахгүй. */
function api_saveCatalog(obj, reason) {
  need_(ROLES.ADMIN);
  return withLock_(() => {
    const code = s_(obj.course_code).toUpperCase(), cat = read_('course');
    const r = cat.rows.find(o => s_(o.course_code) === code);
    const val = {}; CATALOG_FIELDS.forEach(f => { if (obj[f] !== undefined) val[f] = obj[f]; });
    ['lecture_h', 'seminar_h', 'practice_h', 'self_study_h'].forEach(f => { if (val[f] !== undefined) val[f] = n_(val[f]); });
    if (!r) {
      const at = cat.values.length + 1; ensureRows_(cat.sh, at); cat.sh.getRange(at, 1).setNumberFormat('@').setValue(code);
      setCells_(cat, at, Object.assign({ active: 'тийм' }, val)); log_('course', code, '(нэмсэн)', '', val.name_mn, reason);
    }
    const changed = {};   // зөвхөн бүртгэлд өөрчилсөн талбарыг тараана (зөрчилтэй мөрүүдийг санамсаргүй дарахгүй)
    if (r) {
      Object.keys(val).forEach(f => { if (s_(r[f]) !== s_(val[f])) { changed[f] = val[f]; log_('course', code, f, r[f], val[f], reason); } });
      setCells_(cat, r._row, changed);
    }
    // Төсөл төлөвлөгөөнд тараах
    const open = new Set(read_('curriculum').rows.filter(c => (s_(c.status) || 'Төсөл') === 'Төсөл').map(c => s_(c.curriculum_code)));
    const t = read_('curriculum_course'); let n = 0;
    t.rows.filter(o => s_(o.course_code) === code && open.has(s_(o.curriculum_code))).forEach(o => {
      const ch = {};
      SYNC_FIELDS.forEach(f => { if (changed[f] !== undefined && s_(o[f]) !== s_(changed[f])) { ch[f] = changed[f]; log_('curriculum_course', `${s_(o.curriculum_code)} / ${code}`, f, o[f], changed[f], 'Бүртгэлээс: ' + (reason || '')); } });
      if (Object.keys(ch).length) { setCells_(t, o._row, ch); n++; }
    });
    refreshCourseCatalog_();
    return { updatedRows: n };
  });
}

/* ---------- шалгалт ---------- */
function api_checks() {
  const cnt = runAllChecks_();
  return { counts: { E: cnt.E, W: cnt.W, I: cnt.I, A: cnt.A }, rows: cnt.rows };
}
function api_acceptWarning(row, note) {
  need_(ROLES.ADMIN);
  const t = read_('check_result'), r = t.rows.find(o => o._row === row);
  if (!r || s_(r.severity) === 'Алдаа') throw new Error('Зөвхөн анхааруулга/мэдээллийг зөвшөөрнө.');
  if (!s_(note)) throw new Error('Тайлбар заавал');
  setCells_(t, row, { accepted_note: note + ' — ' + currentUser_().email + ' ' + now_() });
  return true;
}
function planErrors_(code) {
  const D = {};
  ['program', 'curriculum', 'department', 'curriculum_course', 'cohort', 'course'].forEach(n => D[n] = ss_().getSheetByName(n).getDataRange().getValues());
  return runChecks_(D, settings_()).filter(f => f[1] === 'Алдаа' && String(f[4]).indexOf(code) === 0 && !/^P-0[45]$/.test(f[0]));
}

/* ---------- ажлын урсгал ---------- */
function api_workflow(code, action, info) {
  info = info || {};
  ensureCols_('curriculum', ['status', 'locked_by', 'locked_at', 'reviewed_by', 'reviewed_at']);
  return withLock_(() => {
    const t = read_('curriculum'), c = t.rows.find(o => s_(o.curriculum_code) === code);
    if (!c) throw new Error('Төлөвлөгөө олдсонгүй');
    const st = s_(c.status) || 'Төсөл', set = {}, me = currentUser_();
    const change = (to, why) => { set.status = to; log_('curriculum', code, 'status', st, to, why || ''); };
    if (action === 'submit') {                     // Төсөл → Хянагдаж буй
      need_(ROLES.ADMIN);
      if (st !== 'Төсөл') throw new Error('Зөвхөн Төсөл төлөвийг илгээнэ.');
      const errs = planErrors_(code);
      if (errs.length) throw new Error(`${errs.length} алдаатай тул илгээх боломжгүй: ` + errs.slice(0, 5).map(e => e[0] + ' ' + e[5]).join('; '));
      change('Хянагдаж буй', info.reason); Object.assign(set, { locked_by: me.email, locked_at: now_(), reviewed_by: '', reviewed_at: '' });
    } else if (action === 'review') {              // Хянагч зөвшөөрөх
      need_(ROLES.REVIEWER);
      if (st !== 'Хянагдаж буй') throw new Error('Хянагдаж буй төлөвлөгөөг л хянана.');
      Object.assign(set, { reviewed_by: me.email, reviewed_at: now_() }); log_('curriculum', code, 'reviewed_by', '', me.email, info.reason);
    } else if (action === 'approve') {             // Батлагч батлах
      need_(ROLES.APPROVER);
      if (st !== 'Хянагдаж буй' || !s_(c.reviewed_by)) throw new Error('СБЗА-ны дарга хянаж зөвшөөрсний дараа батална.');
      if (!s_(info.decision_no) || !s_(info.approved_date) || !s_(info.effective_date)) throw new Error('Тушаалын дугаар, батласан огноо, мөрдөх огноо заавал (P-02).');
      const errs = planErrors_(code);
      if (errs.length) throw new Error(`${errs.length} алдаатай тул батлах боломжгүй.`);
      const total = plans_({ role: ROLES.ADMIN }).find(p => p.code === code).total;
      change('Батлагдсан', info.reason);
      Object.assign(set, { decision_no: info.decision_no, approved_date: info.approved_date, effective_date: info.effective_date, approved_total_credits: total, locked_by: me.email, locked_at: now_() });
      // Ижил хөтөлбөр, оны өмнөх батлагдсан хувилбар → Архив
      t.rows.filter(o => o !== c && s_(o.program_index) === s_(c.program_index) && s_(o.year) === s_(c.year) && s_(o.status) === 'Батлагдсан')
        .forEach(o => { setCells_(t, o._row, { status: 'Архив' }); log_('curriculum', s_(o.curriculum_code), 'status', 'Батлагдсан', 'Архив', 'Шинэ хувилбар ' + code + ' батлагдсан'); });
    } else if (action === 'return') {              // буцаах
      need_(ROLES.REVIEWER, ROLES.APPROVER);
      if (st !== 'Хянагдаж буй') throw new Error('Хянагдаж буй төлөвлөгөөг л буцаана.');
      if (!s_(info.reason)) throw new Error('Буцаах шалтгаан заавал.');
      change('Төсөл', info.reason); Object.assign(set, { locked_by: '', locked_at: '', reviewed_by: '', reviewed_at: '' });
    } else throw new Error('Үл мэдэх үйлдэл');
    setCells_(t, c._row, set);
    return true;
  });
}

/** Шинэ төлөвлөгөө (хуулбар) эсвэл шинэ хувилбар. */
function api_copyPlan(from, year, asVersion) {
  need_(ROLES.ADMIN);
  return withLock_(() => {
    const t = read_('curriculum'), c = t.rows.find(o => s_(o.curriculum_code) === from);
    if (!c) throw new Error('Эх төлөвлөгөө олдсонгүй');
    let code, ver = 1;
    if (asVersion) {
      const base = s_(c.year) + '-' + s_(c.program_index);
      const same = t.rows.filter(o => s_(o.curriculum_code).indexOf(base) === 0);
      ver = same.reduce((m, o) => Math.max(m, n_(o.version) || 1), 1) + 1; code = base + '-v' + ver; year = s_(c.year);
    } else { code = s_(year) + '-' + s_(c.program_index); }
    if (t.rows.some(o => s_(o.curriculum_code) === code)) throw new Error(code + ' аль хэдийн байна');
    const over = { curriculum_code: code, year: n_(year), version: ver, status: 'Төсөл', approved_date: '', decision_no: '', approved_total_credits: '', effective_date: '', locked_by: '', locked_at: '', reviewed_by: '', reviewed_at: '' };
    const row = t.head.map(h => h in over ? over[h] : (c[h] === undefined ? '' : c[h]));
    const at = t.values.length + 1; ensureRows_(t.sh, at); t.sh.getRange(at, 1, 1, 2).setNumberFormat('@'); t.sh.getRange(at, 1, 1, row.length).setValues([row]);
    const cc = read_('curriculum_course'), src = cc.rows.filter(o => s_(o.curriculum_code) === from);
    let id = cc.rows.reduce((m, r) => Math.max(m, n_(r.id)), 0);
    const out = src.map(o => cc.head.map(h => h === 'id' ? String(++id) : h === 'curriculum_code' ? code : (h === 'total_h' || h === 'credit') ? '' : (o[h] === undefined ? '' : o[h])));
    if (out.length) {
      const at2 = cc.values.length + 1, L = cc.head.indexOf('total_h'); ensureRows_(cc.sh, at2 + out.length);
      cc.sh.getRange(at2, 1, out.length, 3).setNumberFormat('@');
      cc.sh.getRange(at2, 1, out.length, L).setValues(out.map(r => r.slice(0, L)));
      cc.sh.getRange(at2, L + 3, out.length, cc.head.length - L - 2).setValues(out.map(r => r.slice(L + 2)));
    }
    log_('curriculum', code, '(үүсгэсэн)', from, code, asVersion ? 'Шинэ хувилбар' : 'Хуулж үүсгэсэн');
    return code;
  });
}

/** Дамжаанд оноох (зөвхөн Батлагдсан). */
function api_cohorts() { return read_('cohort').rows.map(r => ({ cohort_code: s_(r.cohort_code), academic_year: s_(r.academic_year), curriculum_code: s_(r.curriculum_code), _row: r._row })); }
function api_assignCohort(row, code) {
  need_(ROLES.ADMIN);
  const p = read_('curriculum').rows.find(o => s_(o.curriculum_code) === code);
  if (!p || s_(p.status) !== 'Батлагдсан') throw new Error('Зөвхөн Батлагдсан төлөвлөгөө оноох боломжтой (P-05).');
  const t = read_('cohort'), r = t.rows.find(o => o._row === row);
  log_('cohort', s_(r.cohort_code), 'curriculum_code', r.curriculum_code, code, '');
  setCells_(t, row, { curriculum_code: code }); return true;
}

/* ---------- харьцуулах ---------- */
function api_compare(a, b) {
  const pa = api_plan(a), pb = api_plan(b), ma = {}, mb = {};
  pa.rows.forEach(r => ma[r.course_code] = r); pb.rows.forEach(r => mb[r.course_code] = r);
  const out = [];
  Object.keys(ma).forEach(k => {
    if (!mb[k]) out.push({ kind: 'Хасагдсан', code: k, name: ma[k].name_mn, a: `${ma[k].semester}-р ул, ${ma[k].credit} БЦ`, b: '' });
    else {
      const d = ['semester', 'lecture_h', 'seminar_h', 'practice_h', 'self_study_h', 'credit', 'course_type', 'course_group', 'name_mn'].filter(f => s_(ma[k][f]) !== s_(mb[k][f]));
      if (d.length) out.push({ kind: 'Өөрчлөгдсөн', code: k, name: mb[k].name_mn, a: d.map(f => `${f}: ${ma[k][f]}`).join(', '), b: d.map(f => `${f}: ${mb[k][f]}`).join(', ') });
    }
  });
  Object.keys(mb).forEach(k => { if (!ma[k]) out.push({ kind: 'Нэмэгдсэн', code: k, name: mb[k].name_mn, a: '', b: `${mb[k].semester}-р ул, ${mb[k].credit} БЦ` }); });
  return { a: pa.plan, b: pb.plan, rows: out };
}

/* ---------- түүх, хэрэглэгч, тохиргоо ---------- */
function api_log(filter) {
  filter = filter || {};
  return read_('change_log').rows.filter(r => (!filter.user || s_(r.user).indexOf(filter.user) >= 0) && (!filter.text || JSON.stringify(r).indexOf(filter.text) >= 0) &&
    (!filter.from || s_(r.timestamp) >= filter.from)).slice(-500).reverse().map(r => ({ ts: s_(r.timestamp), user: s_(r.user), sheet: s_(r.sheet), record: s_(r.record_id), field: s_(r.field), old: s_(r.old_value), nw: s_(r.new_value), reason: s_(r.reason) }));
}
function api_users() { need_(ROLES.ADMIN); return read_('user').rows.map(r => ({ email: s_(r.email), role: s_(r.role), program_index: s_(r.program_index), dept_code: s_(r.dept_code), _row: r._row })); }
function api_saveUser(u) {
  need_(ROLES.ADMIN);
  const email = s_(u.email).toLowerCase();
  if (!/@ach\.edu\.mn$/.test(email)) throw new Error('Зөвхөн @ach.edu.mn мэйл бүртгэнэ.');
  if (!Object.values(ROLES).includes(u.role)) throw new Error('Дүр буруу');
  return withLock_(() => {
    const t = read_('user'), r = t.rows.find(o => s_(o.email).toLowerCase() === email);
    if (u.remove) { if (r) { t.sh.deleteRow(r._row); log_('user', email, '(хассан)', r.role, '', ''); } return true; }
    if (r) { log_('user', email, 'role', r.role, u.role, ''); setCells_(t, r._row, { role: u.role, program_index: u.program_index || '', dept_code: u.dept_code || '' }); }
    else { t.sh.appendRow([email, u.role, u.program_index || '', u.dept_code || '']); log_('user', email, '(нэмсэн)', '', u.role, ''); }
    return true;
  });
}
function api_saveSettings(obj) {
  need_(ROLES.ADMIN);
  const t = read_('settings');
  t.rows.forEach(r => { const k = s_(r.key); if (obj[k] !== undefined && s_(obj[k]) !== s_(r.value)) { log_('settings', k, 'value', r.value, obj[k], ''); setCells_(t, r._row, { value: obj[k] }); } });
  return settings_();
}

/* ---------- нөөц хуулбар ---------- */
function installBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyBackup').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(3).create();
  toast_('Өдөр бүр 03:00-д нөөц хуулбар авна', 'Нөөц');
}
function dailyBackup() {
  const file = DriveApp.getFileById(ss_().getId()), parent = file.getParents().hasNext() ? file.getParents().next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName('Нөөц'), folder = it.hasNext() ? it.next() : parent.createFolder('Нөөц');
  file.makeCopy(file.getName() + ' — нөөц ' + Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd'), folder);
  const limit = Date.now() - 30 * 24 * 3600 * 1000, files = folder.getFiles();
  while (files.hasNext()) { const f = files.next(); if (f.getDateCreated().getTime() < limit) f.setTrashed(true); }
}

/** Excel татах холбоос */
function api_xlsxUrl() { return 'https://docs.google.com/spreadsheets/d/' + ss_().getId() + '/export?format=xlsx'; }
