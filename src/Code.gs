/**
 * Сургалтын төлөвлөгөөний бааз: цэс, хичээлийн бүртгэл, шалгалт (35 дүрэм).
 * Вэб апп: WebApp.gs, Report.gs, Index.html (тусдаа файлууд).
 * Суулгах: Sheet → Extensions → Apps Script → энэ кодыг Code.gs-д хуулж хадгална → Sheet-ийг дахин нээнэ.
 * "Бааз" цэс гарч ирнэ.
 */
// Эх файлын ID-г нийтийн repo-д хадгалахгүй: Project Settings → Script properties → SOURCE_ID
const HOURS_PER_CREDIT = 48;

/**
 * Баазын Spreadsheet. Вэб апп болон trigger-ийн үед getActive() null буцаадаг тул
 * Sheet нээгдэх бүрт (onOpen) ID-г Script property SPREADSHEET_ID-д хадгалж, түүгээр нээнэ.
 * ID-г нийтийн repo-д бичихгүй.
 */
let SS_ = null;
function ss_() {
  if (SS_) return SS_;
  SS_ = SpreadsheetApp.getActive();
  if (SS_) return SS_;
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') ||
    (typeof DEFAULT_SPREADSHEET_ID !== 'undefined' ? DEFAULT_SPREADSHEET_ID : '');
  if (!id) throw new Error('Баазын Sheet-ийг нэг удаа нээж (эсвэл Script property SPREADSHEET_ID-г тохируулж) дахин оролдоно уу.');
  return (SS_ = SpreadsheetApp.openById(id));
}
/** Sheet нээлттэй үед л мэдэгдэл харуулна (вэб апп, trigger, редакторт алдаа гаргахгүй). */
function toast_(msg, title) { try { const a = SpreadsheetApp.getActive(); if (a) a.toast(msg, title); else Logger.log(title + ': ' + msg); } catch (e) { Logger.log(msg); } }
function rememberSpreadsheet_() {
  const ss = SpreadsheetApp.getActive(), props = PropertiesService.getScriptProperties();
  if (ss && props.getProperty('SPREADSHEET_ID') !== ss.getId()) props.setProperty('SPREADSHEET_ID', ss.getId());
}

function onOpen() {
  try { rememberSpreadsheet_(); } catch (e) { /* simple trigger-т эрх хүрэхгүй бол цэсийн үйлдэл хадгална */ }
  SpreadsheetApp.getUi().createMenu('Бааз')
    .addItem('Шалгах', 'checkAll')
    .addItem('Хичээлийн бүртгэл шинэчлэх', 'refreshCourseCatalog')
    .addSeparator()
    .addItem('Шөнийн шалгалт асаах', 'installNightlyCheck')
    .addItem('Өдөр бүрийн нөөц асаах', 'installBackup')
    .addSeparator()
    .addItem('Excel-ээр татах', 'exportXlsx')
    .addToUi();
  // "Эх файлаас дахин импортлох" цэснээс хасагдсан: засваруудыг устгадаг.
}

/* ---------- Excel татах ---------- */
function exportXlsx() {
  const ss = ss_();
  const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd_HHmm');
  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const html = HtmlService.createHtmlOutput(
    '<p style="font-family:Arial">Засварласан бүх хуудсыг .xlsx файлаар татна (' + stamp + ').</p>' +
    '<p><a href="' + url + '" target="_blank" style="font-family:Arial">Татах</a></p>')
    .setWidth(320).setHeight(120);
  SpreadsheetApp.getUi().showModalDialog(html, 'Excel-ээр татах');
}

/* ---------- Хичээлийн бүртгэл (course) ---------- */
// Засварлах боломжтой багана: A:K, N:Q. L:M томьёо (мөр 1), R:S скрипт бөглөнө.
const COURSE_HEAD = ['course_code', 'name_mn', 'name_en', 'dept_code', 'course_group', 'course_type', 'credit_rule',
  'lecture_h', 'seminar_h', 'practice_h', 'self_study_h', 'total_h', 'credit',
  'prereq_codes', 'description_mn', 'description_en', 'active', 'used_in', 'warning'];

function refreshCourseCatalog() {
  rememberSpreadsheet_();
  const res = refreshCourseCatalog_();
  toast_(`${res.length} хичээл, ${res.filter(r => r[18]).length} хичээлд анхааруулга`, 'Хичээлийн бүртгэл');
}
function refreshCourseCatalog_() {
  const ss = ss_();
  const vals = n => ss.getSheetByName(n).getDataRange().getValues();
  const sh = ss.getSheetByName('course');
  const res = buildCatalog_(vals('curriculum_course'), vals('curriculum'), vals('program'), sh.getDataRange().getValues(), settings_());
  const n = res.length;
  if (sh.getMaxRows() < n + 1) sh.insertRowsAfter(sh.getMaxRows(), n + 1 - sh.getMaxRows());
  sh.getRange(2, 1, sh.getMaxRows() - 1, 11).clearContent();
  sh.getRange(2, 14, sh.getMaxRows() - 1, 6).clearContent();
  sh.getRange(2, 1, n, 1).setNumberFormat('@');
  sh.getRange(2, 1, n, 11).setValues(res.map(r => r.slice(0, 11)));
  sh.getRange(2, 14, n, 6).setValues(res.map(r => r.slice(13, 19)));
  return res;
}

function settings_() {
  const s = {};
  ss_().getSheetByName('settings').getDataRange().getValues().slice(1)
    .forEach(r => { if (String(r[0]).trim()) s[String(r[0]).trim()] = r[1]; });
  return s;
}

/** Цэвэр функц: curriculum_course-оос каталог үүсгэх/шинэчлэх. Байгаа мөрийн утгыг өөрчлөхгүй, зөвхөн used_in, warning-ийг шинэчилнэ. */
function buildCatalog_(ccV, curV, progV, courseV, st) {
  const idx = h => { const o = {}; h.forEach((k, i) => o[String(k).trim()] = i); return o; };
  const s = v => String(v === null || v === undefined ? '' : v).trim();
  const num = v => Number(v) || 0;
  const LPC = num(st.lecture_h_per_credit) || 16, CPC = num(st.contact_h_per_credit) || 32, SPC = num(st.summer_h_per_credit) || 80;
  const credit = (rule, L, S, P) => Math.round((rule === 'Зуны дадлага' ? P / SPC : L / LPC + (S + P) / CPC) * 100) / 100;

  const P = idx(progV[0]), abbr = {};
  progV.slice(1).forEach(r => abbr[s(r[P.program_index])] = s(r[P.abbr]));
  const C = idx(curV[0]), planLabel = {};
  curV.slice(1).forEach(r => planLabel[s(r[C.curriculum_code])] = s(r[C.year]) + ' ' + (abbr[s(r[C.program_index])] || s(r[C.program_index])));

  const I = idx(ccV[0]), byCode = {}, order = [];
  ccV.slice(1).forEach((r, i) => {
    const code = s(r[I.course_code]);
    if (!code) return;
    const plan = s(r[I.curriculum_code]);
    const o = {
      row: i + 2, plan, label: planLabel[plan] || plan, sem: s(r[I.semester]),
      name_mn: s(r[I.name_mn]), name_en: s(r[I.name_en]), dept_code: s(r[I.dept_code]),
      course_group: s(r[I.course_group]), course_type: s(r[I.course_type]), credit_rule: s(r[I.credit_rule]),
      h: [num(r[I.lecture_h]), num(r[I.seminar_h]), num(r[I.practice_h]), num(r[I.self_study_h])]
    };
    if (!byCode[code]) { byCode[code] = []; order.push(code); }
    byCode[code].push(o);
  });

  // Байгаа каталог
  const K = idx(courseV[0] && courseV[0].length ? courseV[0] : COURSE_HEAD), existing = {};
  courseV.slice(1).forEach(r => { const c = s(r[K.course_code]); if (c && !existing[c]) existing[c] = r.slice(0, COURSE_HEAD.length); });

  const majority = (list, f) => {           // олонхийн утга, тэнцвэл эхнийх
    const cnt = {}, first = {};
    list.forEach((o, i) => { const v = f(o); cnt[v] = (cnt[v] || 0) + 1; if (!(v in first)) first[v] = i; });
    return Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a] || first[a] - first[b])[0];
  };
  const hoursTxt = (h, rule) => `${h.join('/')} цаг = ${credit(rule, h[0], h[1], h[2])} БЦ`;
  const FIELDS = [['name_mn', 'Нэр (MN)'], ['name_en', 'Нэр (EN)'], ['dept_code', 'Тэнхим'],
                  ['course_group', 'Бүлэг'], ['course_type', 'Төрөл'], ['credit_rule', 'Кредитийн дүрэм']];

  const out = [];
  const codes = Object.keys(existing).concat(order.filter(c => !existing[c])).sort();
  codes.forEach(code => {
    const list = byCode[code] || [];
    let r = existing[code];
    if (!r) {
      const hk = majority(list, o => o.h.join('|') + '|' + o.credit_rule).split('|');
      r = [code].concat(FIELDS.map(([f]) => majority(list, o => o[f])));
      r[6] = hk[4];
      r = r.concat(hk.slice(0, 4).map(Number), '', '', '', '', '', 'тийм', '', '');
    }
    while (r.length < COURSE_HEAD.length) r.push('');
    r[11] = ''; r[12] = '';                  // томьёоны багана
    r[17] = list.map(o => `${o.label}:${o.sem}`).join(', ');

    // Анхааруулга: бүртгэлийн утга ба төлөвлөгөөний мөрүүдийн зөрүү
    const warn = [];
    const where = o => `${o.label} ${o.sem}-р улирал (curriculum_course ${o.row}-р мөр)`;
    const describe = (cat, key, txt) => {
      const groups = {};
      list.forEach(o => { const k = key(o); (groups[k] = groups[k] || { txt: txt(o) || '(хоосон)', at: [] }).at.push(where(o)); });
      const keys = Object.keys(groups);
      if (!list.length || (keys.length === 1 && keys[0] === cat)) return null;
      return Object.keys(groups).map(k => `«${groups[k].txt}»${k === cat ? ' [бүртгэлд]' : ''}: ${groups[k].at.join('; ')}`).join(' | ');
    };
    FIELDS.forEach(([f, lbl], i) => {
      const d = describe(s(r[i + 1]), o => o[f], o => o[f]);
      if (d) warn.push(`${lbl} зөрүүтэй — ${d}`);
    });
    const catH = [r[7], r[8], r[9], r[10]].map(num), catRule = s(r[6]);
    const dh = describe(catH.join('|') + '|' + catRule, o => o.h.join('|') + '|' + o.credit_rule, o => hoursTxt(o.h, o.credit_rule));
    if (dh) warn.push(`Цаг (лекц/семинар/дадлага/бие даалт) зөрүүтэй — ${dh}`);
    r[18] = warn.length ? `${warn.length} зөрчил: ` + warn.map((w, i) => `(${i + 1}) ${w}`).join('\n') : '';
    out.push(r);
  });
  return out;
}

/* ---------- Шалгалтын хөдөлгүүр (35 дүрэм) ---------- */
const SEV = { E: 'Алдаа', W: 'Анхааруулга', I: 'Мэдээлэл' };
const TYPES = ['Заавал', 'Сонгон'], GROUPS = ['Ерөнхий суурь', 'Мэргэжлийн суурь', 'Мэргэшүүлэх'];
const LOCKED = ['Хянагдаж буй', 'Батлагдсан', 'Архив'];

/** Хүснэгтийг {idx, rows:[{r,row}]} болгох. */
function table_(v) {
  v = v || [[]];
  const idx = {};
  (v[0] || []).forEach((h, i) => idx[String(h).trim()] = i);
  const rows = v.slice(1).map((r, i) => ({ r, row: i + 2 })).filter(o => String(o.r[0]).trim() !== '' || o.r.some(x => String(x).trim() !== ''));
  const g = (o, c) => idx[c] === undefined ? '' : o.r[idx[c]];
  const gs = (o, c) => String(g(o, c) === null || g(o, c) === undefined ? '' : g(o, c)).trim();
  return { idx, rows, g, gs };
}

/** Цэвэр функц: D = {program, curriculum, department, curriculum_course, cohort, course, change_log, user} (2D массив), st = settings. */
function runChecks_(D, st) {
  const out = [];
  const add = (id, sev, sheet, row, rec, mn, en) => out.push([id, SEV[sev], sheet, row || '', rec || '', mn, en]);
  const num = v => (v === '' || v === null || v === undefined) ? 0 : Number(v);
  const isNum = v => v === '' || v === null || v === undefined || (!isNaN(Number(v)) && String(v).trim() !== '');
  const setv = k => st[k] !== '' && st[k] !== undefined && st[k] !== null;
  const LPC = num(st.lecture_h_per_credit) || 16, CPC = num(st.contact_h_per_credit) || 32, SPC = num(st.summer_h_per_credit) || 80;
  const SPL = setv('self_per_lecture_h') ? num(st.self_per_lecture_h) : 2, SPCt = setv('self_per_contact_h') ? num(st.self_per_contact_h) : 0.5;
  const r2 = x => Math.round(x * 100) / 100;

  const P = table_(D.program), C = table_(D.curriculum), T = table_(D.department), CC = table_(D.curriculum_course),
        H = table_(D.cohort), K = table_(D.course), LG = table_(D.change_log), U = table_(D.user);

  // D-01 түлхүүр давхардал
  [[P, 'program', 'program_index'], [C, 'curriculum', 'curriculum_code'], [T, 'department', 'dept_code'],
   [H, 'cohort', 'cohort_code'], [K, 'course', 'course_code']].forEach(([t, name, col]) => {
    const seen = {};
    t.rows.forEach(o => {
      const k = t.gs(o, col); if (!k) return;
      if (seen[k]) add('D-01', 'E', name, o.row, k, `${col} "${k}" давхардсан (${seen[k]}-р мөрөнд бас байна)`, `Duplicate ${col} "${k}" (also row ${seen[k]})`);
      else seen[k] = o.row;
    });
  });

  const progKeys = new Set(P.rows.map(o => P.gs(o, 'program_index'))), depKeys = new Set(T.rows.map(o => T.gs(o, 'dept_code'))),
        curKeys = new Set(C.rows.map(o => C.gs(o, 'curriculum_code'))), courseKeys = new Set(K.rows.map(o => K.gs(o, 'course_code')));
  const prog = {}; P.rows.forEach(o => prog[P.gs(o, 'program_index')] = { abbr: P.gs(o, 'abbr'), years: num(P.g(o, 'duration_years')) });
  const cur = {};
  C.rows.forEach(o => {
    const code = C.gs(o, 'curriculum_code'), pi = C.gs(o, 'program_index');
    cur[code] = { o, row: o.row, pi, year: C.gs(o, 'year'), status: C.gs(o, 'status') || 'Төсөл',
      label: C.gs(o, 'year') + ' ' + ((prog[pi] || {}).abbr || pi), maxSem: ((prog[pi] || {}).years || 6) * 2,
      reqEl: num(C.g(o, 'required_elective_credits')), bench: C.g(o, 'benchmark_total_credits'),
      approvedTotal: C.g(o, 'approved_total_credits'), lockedAt: C.g(o, 'locked_at') };
  });

  // D-02 холбоос
  C.rows.forEach(o => { const v = C.gs(o, 'program_index'); if (!progKeys.has(v)) add('D-02', 'E', 'curriculum', o.row, C.gs(o, 'curriculum_code'), `program_index "${v}" program хуудсанд алга`, `program_index "${v}" not found in program`); });
  H.rows.forEach(o => { const v = H.gs(o, 'curriculum_code'); if (!curKeys.has(v)) add('D-02', 'E', 'cohort', o.row, H.gs(o, 'cohort_code'), `curriculum_code "${v}" curriculum хуудсанд алга`, `curriculum_code "${v}" not found in curriculum`); });
  K.rows.forEach(o => { const v = K.gs(o, 'dept_code'); if (v && !depKeys.has(v)) add('D-02', 'E', 'course', o.row, K.gs(o, 'course_code'), `dept_code "${v}" department хуудсанд алга`, `dept_code "${v}" not found in department`); });

  // D-08 төлөвлөгөөний код
  C.rows.forEach(o => {
    const code = C.gs(o, 'curriculum_code'), exp = C.gs(o, 'year') + '-' + C.gs(o, 'program_index');
    if (!new RegExp('^' + exp + '(-v\\d+)?$').test(code)) add('D-08', 'E', 'curriculum', o.row, code, `Код "${code}" нь "он-program_index" (${exp}) хэлбэртэй биш`, `Code "${code}" does not match year-program_index (${exp})`);
  });

  // curriculum_course мөрүүд
  const codeRe = /^[A-Z]{3,4}[0-9]{3}$/;
  const byPlan = {}, byCode = {}, seen = {};
  CC.rows.forEach(o => {
    const plan = CC.gs(o, 'curriculum_code'), code = CC.gs(o, 'course_code'), rec = plan + ' / ' + code;
    const c = cur[plan];
    const L = num(CC.g(o, 'lecture_h')), S = num(CC.g(o, 'seminar_h')), Pr = num(CC.g(o, 'practice_h')), SS = num(CC.g(o, 'self_study_h'));
    const rule = CC.gs(o, 'credit_rule'), summer = rule === 'Зуны дадлага';
    const credit = CC.gs(o, 'credit_override') !== '' ? num(CC.g(o, 'credit_override')) : r2(summer ? Pr / SPC : L / LPC + (S + Pr) / CPC);
    const x = { o, row: o.row, plan, code, rec, sem: num(CC.g(o, 'semester')), L, S, Pr, SS, credit, rule, summer,
      type: CC.gs(o, 'course_type'), group: CC.gs(o, 'course_group'), name_mn: CC.gs(o, 'name_mn'), name_en: CC.gs(o, 'name_en'),
      label: c ? c.label : plan };
    (byPlan[plan] = byPlan[plan] || []).push(x);
    (byCode[code] = byCode[code] || []).push(x);

    if (!curKeys.has(plan)) add('D-02', 'E', 'curriculum_course', o.row, rec, `curriculum_code "${plan}" алга`, `curriculum_code "${plan}" not found`);
    const dc = CC.gs(o, 'dept_code');
    if (dc && !depKeys.has(dc)) add('D-02', 'E', 'curriculum_course', o.row, rec, `dept_code "${dc}" алга`, `dept_code "${dc}" not found`);
    if (code && K.rows.length && !courseKeys.has(code)) add('D-02', 'E', 'curriculum_course', o.row, rec, `${code} хичээлийн бүртгэлд (course) алга`, `${code} not in course catalog`);

    const key = plan + '|' + code;
    if (code && seen[key]) add('D-03', 'E', 'curriculum_course', o.row, rec, `${code} ${x.label}-д давхардсан (${seen[key]}-р мөрөнд бас байна)`, `${code} appears twice in ${plan} (also row ${seen[key]})`);
    else seen[key] = o.row;

    const miss = [['course_code', 'код'], ['name_mn', 'MN нэр'], ['semester', 'улирал'], ['course_type', 'төрөл'], ['course_group', 'бүлэг'], ['dept_code', 'тэнхим']]
      .filter(([f]) => CC.gs(o, f) === '').map(([, l]) => l);
    if (miss.length) add('D-04', 'E', 'curriculum_course', o.row, rec, `Хоосон талбар: ${miss.join(', ')}`, `Missing: ${miss.join(', ')}`);

    ['lecture_h', 'seminar_h', 'practice_h', 'self_study_h'].forEach(f => {
      const v = CC.g(o, f);
      if (!isNum(v) || num(v) < 0 || num(v) % 1 !== 0) add('D-05', 'E', 'curriculum_course', o.row, rec, `${f} = "${v}" (тоо, ≥0, бүхэл байх ёстой)`, `${f} = "${v}" must be a non-negative integer`);
    });
    const tot = L + S + Pr + SS, totCell = CC.g(o, 'total_h');
    if (tot <= 0 || (totCell !== '' && totCell !== undefined && num(totCell) !== tot))
      add('D-06', 'E', 'curriculum_course', o.row, rec, `Нийт цаг ${totCell === '' ? tot : totCell}, цагуудын нийлбэр ${tot} (0-ээс их, тэнцүү байх ёстой)`, `Total hours ${totCell} vs sum ${tot} (must be equal and > 0)`);

    if (x.type && !TYPES.includes(x.type)) add('D-07', 'E', 'curriculum_course', o.row, rec, `Төрөл "${x.type}" буруу (${TYPES.join('/')})`, `Invalid type "${x.type}"`);
    if (x.group && !GROUPS.includes(x.group)) add('D-07', 'E', 'curriculum_course', o.row, rec, `Бүлэг "${x.group}" буруу (${GROUPS.join('/')})`, `Invalid group "${x.group}"`);

    const maxSem = c ? c.maxSem : 12;
    if (!(x.sem >= 1 && x.sem <= maxSem && x.sem % 1 === 0)) add('D-09', 'E', 'curriculum_course', o.row, rec, `Улирал ${CC.g(o, 'semester')} нь 1–${maxSem}-д багтахгүй`, `Semester ${CC.g(o, 'semester')} outside 1–${maxSem}`);

    if (code && !codeRe.test(code)) add('D-10', 'W', 'curriculum_course', o.row, rec, `Кодын формат "${code}" ^[A-Z]{3,4}[0-9]{3}$ биш`, `Code format "${code}" is irregular`);

    if (!x.name_en || x.name_en === x.name_mn) add('L-07', 'W', 'curriculum_course', o.row, rec, `Англи нэр ${x.name_en ? 'Монгол нэртэй ижил' : 'хоосон'}`, `English name ${x.name_en ? 'same as Mongolian' : 'missing'}`);
    if ((x.credit * 2) % 1 !== 0) add('L-08', 'W', 'curriculum_course', o.row, rec, `БЦ ${x.credit} нь 0.5-ын үржвэр биш`, `Credit ${x.credit} is not a multiple of 0.5`);
    const maxC = num(st.max_course_credits) || Infinity;
    if (!rule && (x.credit < 1 || x.credit > maxC)) add('L-09', 'W', 'curriculum_course', o.row, rec, `БЦ ${x.credit} нь 1–${maxC} хооронд биш`, `Credit ${x.credit} outside 1–${maxC}`);
    const selfExp = summer ? 0 : SPL * L + SPCt * (S + Pr);
    if (Math.abs(SS - selfExp) > 0.001) add('L-10', 'W', 'curriculum_course', o.row, rec, `Бие даалт ${SS}, дүрмээр ${selfExp} (лекц ${L}, семинар ${S}, дадлага ${Pr})`, `Self-study ${SS}, expected ${selfExp}`);
    const lv = (code.match(/^[A-Z]{3,4}(\d)/) || [])[1];
    if (lv && Number(lv) > Math.ceil(x.sem / 2)) add('L-11', 'W', 'curriculum_course', o.row, rec, `Кодын түвшин ${lv}, гэтэл ${Math.ceil(x.sem / 2)}-р курст (${x.sem}-р улирал)`, `Code level ${lv} taught in year ${Math.ceil(x.sem / 2)}`);
    const src = CC.g(o, 'credit_source');
    if (src !== '' && src !== undefined && Math.abs(num(src) - x.credit) > 0.001) add('L-12', 'I', 'curriculum_course', o.row, rec, `Цагаас бодсон БЦ ${x.credit}, эх файлд ${src}`, `Computed credit ${x.credit}, source file ${src}`);
    if (CC.gs(o, 'credit_override') !== '' && !CC.gs(o, 'credit_override_note')) add('L-13', 'E', 'curriculum_course', o.row, rec, `credit_override (${CC.gs(o, 'credit_override')}) тайлбаргүй`, `credit_override without note`);
  });

  K.rows.forEach(o => { const code = K.gs(o, 'course_code'); if (code && !codeRe.test(code)) add('D-10', 'W', 'course', o.row, code, `Кодын формат "${code}" ^[A-Z]{3,4}[0-9]{3}$ биш`, `Code format "${code}" is irregular`); });

  // L-01, L-02 нэг код — өөр нэр / цаг
  const where = x => `${x.label} (${x.row}-р мөр)`;
  Object.keys(byCode).forEach(code => {
    const list = byCode[code]; if (list.length < 2) return;
    ['name_mn', 'name_en'].forEach(f => {
      const vals = {}; list.forEach(x => (vals[x[f]] = vals[x[f]] || []).push(where(x)));
      if (Object.keys(vals).length > 1) add('L-01', 'W', 'curriculum_course', list[0].row, code,
        `${code} ${f === 'name_mn' ? 'MN' : 'EN'} нэр зөрүүтэй: ` + Object.keys(vals).map(k => `«${k}» — ${vals[k].join(', ')}`).join('; '),
        `${code} has different ${f}: ` + Object.keys(vals).map(k => `"${k}"`).join(', '));
    });
    const hv = {}; list.forEach(x => { const k = `${x.L}/${x.S}/${x.Pr}/${x.SS} цаг = ${x.credit} БЦ`; (hv[k] = hv[k] || []).push(where(x)); });
    if (Object.keys(hv).length > 1) add('L-02', 'W', 'curriculum_course', list[0].row, code,
      `${code} цаг/БЦ зөрүүтэй: ` + Object.keys(hv).map(k => `${k} — ${hv[k].join(', ')}`).join('; '),
      `${code} has different hours/credits across plans: ${Object.keys(hv).join('; ')}`);
  });
  // L-03 ижил нэр, өөр код
  // (нэг оны төлөвлөгөөнүүд дотор; 2021→2022 код солигдсоныг тооцохгүй)
  const byName = {};
  Object.keys(byCode).forEach(code => byCode[code].forEach(x => {
    const y = cur[x.plan] ? cur[x.plan].year : '';
    if (x.name_mn) (byName[y + '|' + x.name_mn] = byName[y + '|' + x.name_mn] || new Set()).add(code);
  }));
  Object.keys(byName).forEach(k => { const [y, n] = k.split('|'), s = byName[k]; if (s.size > 1) add('L-03', 'I', 'curriculum_course', '', n, `${y} оны төлөвлөгөөнд «${n}» нэртэй ${s.size} код: ${[...s].sort().join(', ')}`, `${y}: "${n}" is used by codes ${[...s].sort().join(', ')}`); });

  // L-04 өмнөх холбоо (course.prereq_codes)
  const prereq = {};
  K.rows.forEach(o => { const p = K.gs(o, 'prereq_codes'); if (p) prereq[K.gs(o, 'course_code')] = { row: o.row, list: p.split(/[,;\s]+/).map(s => s.trim()).filter(Boolean) }; });
  Object.keys(prereq).forEach(code => {
    const pr = prereq[code];
    pr.list.forEach(pc => {
      if (!courseKeys.has(pc)) add('L-04', 'E', 'course', pr.row, code, `Өмнөх холбоо ${pc} бүртгэлд алга`, `Prerequisite ${pc} not in catalog`);
      else if (pc === code) add('L-04', 'E', 'course', pr.row, code, `Өөрөө өөрийнхөө өмнөх холбоо`, `Course is its own prerequisite`);
    });
    (byCode[code] || []).forEach(x => pr.list.forEach(pc => {
      const p = (byPlan[x.plan] || []).find(y => y.code === pc);
      if (!p) add('L-04', 'E', 'curriculum_course', x.row, x.rec, `Өмнөх холбоо ${pc} ${x.label} төлөвлөгөөнд алга`, `Prerequisite ${pc} missing in ${x.plan}`);
      else if (p.sem >= x.sem) add('L-04', 'E', 'curriculum_course', x.row, x.rec, `Өмнөх холбоо ${pc} ${p.sem}-р улиралд, ${code} ${x.sem}-р улиралд (өмнө нь байх ёстой)`, `Prerequisite ${pc} (sem ${p.sem}) not before ${code} (sem ${x.sem})`);
    }));
  });
  // тойрог холбоо
  const state = {};
  const visit = (c, path) => {
    if (state[c] === 2) return; if (state[c] === 1) { const cyc = path.slice(path.indexOf(c)).concat(c); add('L-04', 'E', 'course', (prereq[c] || {}).row, c, `Тойрог өмнөх холбоо: ${cyc.join(' → ')}`, `Circular prerequisites: ${cyc.join(' -> ')}`); return; }
    state[c] = 1; ((prereq[c] || {}).list || []).forEach(p => visit(p, path.concat(c))); state[c] = 2;
  };
  Object.keys(prereq).forEach(c => visit(c, []));

  // Төлөвлөгөө бүрийн дүрэм
  Object.keys(cur).forEach(plan => {
    const c = cur[plan], list = byPlan[plan] || [], rec = plan;
    const el = list.filter(x => x.type === 'Сонгон');
    // L-05
    const elGen = el.filter(x => x.group === 'Ерөнхий суурь'), elAvail = r2(el.reduce((a, x) => a + x.credit, 0));
    const l05 = [];
    if (c.reqEl > 0 && !elGen.length) l05.push('Ерөнхий суурийн сонгон хичээл алга');
    el.filter(x => x.group !== 'Ерөнхий суурь').forEach(x => l05.push(`${x.code} сонгон боловч "${x.group}" бүлэгт`));
    if (new Set(el.map(x => x.credit)).size > 1) l05.push('сонгон хичээлүүдийн БЦ ялгаатай: ' + el.map(x => `${x.code} ${x.credit}`).join(', '));
    if (new Set(el.map(x => x.sem)).size > 1) l05.push('сонгон хичээлүүд өөр улиралд: ' + el.map(x => `${x.code} ${x.sem}`).join(', '));
    if (elAvail < c.reqEl) l05.push(`боломжит ${elAvail} БЦ < шаардлагатай ${c.reqEl} БЦ`);
    if (l05.length) add('L-05', 'E', 'curriculum', c.row, rec, `${c.label}: ` + l05.join('; '), `${plan}: elective group rule violated (${l05.length})`);
    // L-06
    if (c.reqEl > 0 && elAvail === c.reqEl) add('L-06', 'W', 'curriculum', c.row, rec, `${c.label}: боломжит сонгон БЦ (${elAvail}) = шаардлагатай БЦ, оюутанд бодит сонголт алга`, `${plan}: no real elective choice`);

    const comp = r2(list.filter(x => x.type === 'Заавал').reduce((a, x) => a + x.credit, 0));
    const total = r2(comp + c.reqEl);
    // B-01, B-02
    if (c.bench !== '' && c.bench !== undefined) {
      const b = num(c.bench), tol = num(st.benchmark_tolerance);
      if (total - b > tol) add('B-01', 'W', 'curriculum', c.row, rec, `${c.label}: нийт ${total} БЦ жишгээс (${b}) ${r2(total - b)} БЦ илүү (зөвшөөрөх ${tol})`, `${plan}: total ${total} exceeds benchmark ${b} by ${r2(total - b)}`);
      if (total < b) add('B-02', 'E', 'curriculum', c.row, rec, `${c.label}: нийт ${total} БЦ жишгээс (${b}) бага`, `${plan}: total ${total} below benchmark ${b}`);
    }
    // B-03, B-06
    const semC = {};
    list.filter(x => x.type === 'Заавал').forEach(x => semC[x.sem] = (semC[x.sem] || 0) + x.credit);
    for (let s = 1; s <= c.maxSem; s++) {
      if (!list.some(x => x.sem === s)) add('B-06', 'E', 'curriculum', c.row, rec, `${c.label}: ${s}-р улиралд хичээл алга`, `${plan}: semester ${s} is empty`);
      const v = r2(semC[s] || 0);
      if (setv('max_credits_per_semester') && v > num(st.max_credits_per_semester)) add('B-03', 'W', 'curriculum', c.row, rec, `${c.label}: ${s}-р улирал ${v} БЦ > ${st.max_credits_per_semester}`, `${plan}: semester ${s} has ${v} credits`);
      if (setv('min_credits_per_semester') && v < num(st.min_credits_per_semester)) add('B-03', 'W', 'curriculum', c.row, rec, `${c.label}: ${s}-р улирал ${v} БЦ < ${st.min_credits_per_semester}`, `${plan}: semester ${s} has ${v} credits`);
    }
    // B-04 хичээлийн жилийн БЦ дунджаас ±25%
    const yrs = c.maxSem / 2, yC = [];
    for (let y = 1; y <= yrs; y++) yC.push(r2((semC[2 * y - 1] || 0) + (semC[2 * y] || 0)));
    const avg = yC.reduce((a, b) => a + b, 0) / (yC.length || 1);
    yC.forEach((v, i) => { if (avg && Math.abs(v - avg) / avg > 0.25) add('B-04', 'W', 'curriculum', c.row, rec, `${c.label}: ${i + 1}-р курс ${v} БЦ, дундаж ${r2(avg)} (${Math.round((v - avg) / avg * 100)}%)`, `${plan}: year ${i + 1} has ${v} credits vs average ${r2(avg)}`); });
    // B-05 бүлгийн хувь (settings хоосон бол унтраастай)
    [['Ерөнхий суурь', 'min_pct_general'], ['Мэргэжлийн суурь', 'min_pct_foundation'], ['Мэргэшүүлэх', 'min_pct_specialization']].forEach(([g, k]) => {
      if (!setv(k) || !total) return;
      const pct = r2(list.filter(x => x.type === 'Заавал' && x.group === g).reduce((a, x) => a + x.credit, 0) / total * 100);
      if (pct < num(st[k])) add('B-05', 'W', 'curriculum', c.row, rec, `${c.label}: ${g} ${pct}% < ${st[k]}%`, `${plan}: ${g} ${pct}% below ${st[k]}%`);
    });
    // P-02, P-03
    if (c.status === 'Батлагдсан') {
      const miss = [['decision_no', 'шийдвэрийн дугаар'], ['approved_date', 'батласан огноо'], ['effective_date', 'хүчин төгөлдөр болох огноо']].filter(([f]) => C.gs(c.o, f) === '').map(([, l]) => l);
      if (miss.length) add('P-02', 'E', 'curriculum', c.row, rec, `${c.label} батлагдсан боловч хоосон: ${miss.join(', ')}`, `${plan} approved but missing: ${miss.join(', ')}`);
      if (c.approvedTotal !== '' && c.approvedTotal !== undefined && Math.abs(num(c.approvedTotal) - total) > 0.001)
        add('P-03', 'E', 'curriculum', c.row, rec, `${c.label}: батлагдсан ${c.approvedTotal} БЦ, одоо ${total} БЦ`, `${plan}: approved ${c.approvedTotal}, now ${total}`);
    }
  });

  // P-04 нэг хөтөлбөр, нэг онд олон Батлагдсан
  const appr = {};
  Object.keys(cur).forEach(p => { const c = cur[p]; if (c.status === 'Батлагдсан') (appr[c.pi + '|' + c.year] = appr[c.pi + '|' + c.year] || []).push(p); });
  Object.keys(appr).forEach(k => { if (appr[k].length > 1) add('P-04', 'E', 'curriculum', cur[appr[k][1]].row, appr[k].join(', '), `Нэг хөтөлбөр, нэг онд ${appr[k].length} батлагдсан хувилбар: ${appr[k].join(', ')}`, `Multiple approved versions: ${appr[k].join(', ')}`); });

  // P-05 дамжаанд батлагдаагүй төлөвлөгөө
  H.rows.forEach(o => { const p = H.gs(o, 'curriculum_code'); if (cur[p] && cur[p].status !== 'Батлагдсан') add('P-05', 'E', 'cohort', o.row, H.gs(o, 'cohort_code'), `${H.gs(o, 'cohort_code')} дамжаанд "${cur[p].status}" төлөвтэй ${p} оноосон`, `Cohort assigned to non-approved plan ${p}`); });

  // P-01, P-06 change_log
  const editors = new Set(U.rows.filter(o => U.gs(o, 'role') === 'Админ').map(o => U.gs(o, 'email').toLowerCase()));
  LG.rows.forEach(o => {
    const sheet = LG.gs(o, 'sheet'), rid = LG.gs(o, 'record_id'), field = LG.gs(o, 'field'), who = LG.gs(o, 'user').toLowerCase();
    const ts = LG.g(o, 'timestamp');
    if (sheet === 'curriculum_course') {
      const plan = rid.split(' / ')[0], c = cur[plan];
      if (c && LOCKED.includes(c.status) && c.lockedAt && ts && new Date(ts) > new Date(c.lockedAt))
        add('P-01', 'E', 'change_log', o.row, rid, `${c.label} (${c.status}) түгжигдсэний дараа ${field} өөрчлөгдсөн (${who})`, `${plan} edited after lock`);
    }
    if (field !== 'status' && who && !editors.has(who)) add('P-06', 'W', 'change_log', o.row, rid, `${who} засварын эрхгүй (user хуудсанд Админ биш) боловч ${sheet}.${field} өөрчилсөн`, `${who} edited without permission`);
  });

  return out;
}

/** Цэснээс: бүх шалгалт → check_result. Зөвшөөрсөн (accepted_note бөглөсөн) анхааруулга хадгалагдана. */
function checkAll() {
  rememberSpreadsheet_();
  const ss = ss_();
  const res = runAllChecks_();
  try { ss.setActiveSheet(ss.getSheetByName('check_result')); } catch (e) { /* Sheet UI-гүй */ }
  toast_(`Алдаа ${res.E}, Анхааруулга ${res.W}, Мэдээлэл ${res.I}` + (res.A ? `, зөвшөөрсөн ${res.A}` : ''), 'Шалгалт');
}
function runAllChecks_() {
  const ss = ss_(), D = {};
  ['program', 'curriculum', 'department', 'curriculum_course', 'cohort', 'course', 'change_log', 'user']
    .forEach(n => { const sh = ss.getSheetByName(n); D[n] = sh ? sh.getDataRange().getValues() : [[]]; });
  return writeCheckResult_(runChecks_(D, settings_()));
}

function writeCheckResult_(found) {
  const ss = ss_(), sh = ss.getSheetByName('check_result');
  const head = ['rule_id', 'severity', 'sheet', 'row', 'record', 'message_mn', 'message_en', 'checked_at', 'accepted_note'];
  const old = sh.getDataRange().getValues(), oi = {};
  (old[0] || []).forEach((h, i) => oi[h] = i);
  const keyOf = r => [r[0], r[2], r[4], r[5]].join('|');
  const accepted = {};
  if (oi.accepted_note !== undefined) old.slice(1).forEach(r => { const n = String(r[oi.accepted_note] || '').trim(); if (n) accepted[[r[oi.rule_id], r[oi.sheet], r[oi.record], r[oi.message_mn]].join('|')] = n; });
  const now = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm');
  const gid = {}; ss.getSheets().forEach(s => gid[s.getName()] = s.getSheetId());
  const rank = { 'Алдаа': 0, 'Анхааруулга': 1, 'Мэдээлэл': 2 };
  const rows = found.map(r => {
    const note = r[1] !== 'Алдаа' ? (accepted[keyOf(r)] || '') : '';
    const link = r[3] && gid[r[2]] !== undefined ? `=HYPERLINK("#gid=${gid[r[2]]}&range=A${r[3]}";"${r[3]}")` : r[3];
    return [r[0], r[1], r[2], link, r[4], r[5], r[6], now, note, r[3]];
  }).sort((a, b) => (a[8] ? 1 : 0) - (b[8] ? 1 : 0) || rank[a[1]] - rank[b[1]] || String(a[0]).localeCompare(String(b[0])));
  const plainRow = rows.map(r => r.pop());
  sh.clear();
  if (sh.getMaxColumns() < head.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
  sh.setFrozenRows(1);
  const cnt = { E: 0, W: 0, I: 0, A: 0 };
  rows.forEach(r => { if (r[8]) cnt.A++; else cnt[{ 'Алдаа': 'E', 'Анхааруулга': 'W', 'Мэдээлэл': 'I' }[r[1]]]++; });
  cnt.rows = rows.map((r, i) => ({ rule: r[0], severity: r[1], sheet: r[2], row: plainRow[i], record: r[4], msg: r[5], msg_en: r[6], accepted: r[8], _row: i + 2 }));
  return cnt;
}

/** Шөнийн автомат шалгалт: шинэ алдаа гарвал админуудад имэйл. */
function installNightlyCheck() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'nightlyCheck').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('nightlyCheck').timeBased().everyDays(1).atHour(2).create();
  toast_('Шөнө бүр 02:00-д шалгана', 'Шалгалт');
}
function nightlyCheck() {
  const props = PropertiesService.getScriptProperties();
  const prev = Number(props.getProperty('lastErrors') || 0);
  const res = runAllChecks_();
  props.setProperty('lastErrors', String(res.E));
  if (res.E > prev) {
    const ss = ss_();
    const admins = table_(ss.getSheetByName('user').getDataRange().getValues());
    const to = admins.rows.filter(o => admins.gs(o, 'role') === 'Админ').map(o => admins.gs(o, 'email')).filter(Boolean);
    if (to.length) MailApp.sendEmail(to.join(','), 'Сургалтын төлөвлөгөө: шинэ алдаа ' + (res.E - prev),
      `Шөнийн шалгалтаар ${res.E} алдаа (өмнө ${prev}), ${res.W} анхааруулга олдлоо.\n${ss.getUrl()}#gid=${ss.getSheetByName('check_result').getSheetId()}`);
  }
}

/* ---------- Импорт ---------- */
function importFromSource() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Дахин импортлох', 'Энэ баазын бүх мөрийг эх файлын өгөгдлөөр солино. Гараар хийсэн засвар устна. Үргэлжлүүлэх үү?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const SOURCE_ID = PropertiesService.getScriptProperties().getProperty('SOURCE_ID');
  if (!SOURCE_ID) throw new Error('Script property SOURCE_ID тохируулаагүй');
  const src = SpreadsheetApp.openById(SOURCE_ID);
  const get = n => src.getSheetByName(n).getDataRange().getValues();
  const t = v => typeof v === 'string' ? v.trim() : v;
  const num = v => (v === '' || v === null) ? 0 : Number(v);

  const lav = get('Lav-Curr').filter(r => /^\d{4}-\d{6}$/.test(String(r[0]).trim()));
  const prog = {};
  lav.forEach(r => { const k = String(r[2]).trim(); if (!prog[k]) prog[k] = [k, r[5], r[3], r[4], r[9], r[6], r[7], r[8], num(r[10])].map(t); });
  const cur = lav.map(r => [r[0], String(r[2]).trim(), Number(r[1]), r[11], r[12], r[13], r[14], r[15], r[16], r[17], r[18], r[20], r[19], r[21], r[22]].map(t));
  const dep = get('Lav-Dept').slice(1).filter(r => String(r[0]).trim()).map(r => [r[0], r[1], r[2]].map(t));
  const all = get('All_curr').slice(1).filter(r => String(r[1]).trim());
  const ccLeft = all.map(r => [r[0], r[15], r[1], r[2], r[3], r[4], r[5], num(r[8]), num(r[9]), num(r[10]), num(r[11])].map(t)); // A:K
  const ccRight = all.map(r => [r[12], r[13], r[14], r[6]].map(t)); // N:Q
  const coh = get('Lav-SD').filter(r => String(r[0]).trim()).map(r => [t(r[0]), '2026-2027', t(r[1])]);

  const ss = ss_();
  const write = (name, col, data, textCols) => {
    const sh = ss.getSheetByName(name);
    if (!data.length) return;
    (textCols || []).forEach(c => sh.getRange(2, c, Math.max(sh.getMaxRows() - 1, data.length), 1).setNumberFormat('@'));
    sh.getRange(2, col, data.length, data[0].length).setValues(data);
  };
  const clear = (name, ranges) => { const sh = ss.getSheetByName(name); const last = sh.getMaxRows(); if (last > 1) ranges.forEach(([c1, n]) => sh.getRange(2, c1, last - 1, n).clearContent()); };

  clear('program', [[1, 9]]); clear('curriculum', [[1, 15]]); clear('department', [[1, 3]]);
  clear('curriculum_course', [[1, 11], [14, 4]]); clear('cohort', [[1, 3]]);   // L:M томьёо хэвээр
  write('program', 1, Object.values(prog), [1]);
  write('curriculum', 1, cur, [1, 2]);
  write('department', 1, dep, [1]);
  write('curriculum_course', 1, ccLeft, [2, 3]);
  write('curriculum_course', 14, ccRight, [16]);
  write('cohort', 1, coh, [1, 2, 3]);
  ss.toast(`program ${Object.keys(prog).length}, curriculum ${cur.length}, department ${dep.length}, curriculum_course ${all.length}, cohort ${coh.length}`, 'Импорт дууслаа');
}
