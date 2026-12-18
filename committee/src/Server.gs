/**
 * Хөтөлбөрийн хорооны систем — сервер тал (Google Apps Script).
 * Анхны тохиргоо: setup() → installTriggers() → Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone within ach.edu.mn).
 * Script properties: SPREADSHEET_ID (setup үүсгэнэ), CURRICULUM_SPREADSHEET_ID (сургалтын төлөвлөгөөний бааз, унших).
 */
const DEFAULT_CURRICULUM_ID = '1ETJ50gjcT5gx2HCp7FLLs5VmBevk04qwkCq_k8EzMRI';
const HEAD = {
  committee: ['committee_id', 'name_mn', 'name_en', 'program_index', 'quorum_pct', 'active'],
  member: ['id', 'committee_id', 'email', 'name', 'role', 'position', 'start_date', 'end_date'],
  proposal: ['proposal_no', 'type', 'committee_id', 'program_index', 'course_codes', 'title', 'current_state', 'proposed_change',
    'rationale', 'credit_impact', 'plo_impact', 'attachments', 'escalate', 'submitted_by', 'submitted_at', 'status', 'reviewer',
    'review_note', 'return_note', 'meeting_no', 'decision_no', 'updated_at'],
  meeting: ['meeting_no', 'committee_id', 'date', 'time', 'place', 'status', 'minutes_note', 'closed_by', 'closed_at'],
  agenda_item: ['id', 'meeting_no', 'order', 'proposal_no', 'summary', 'vote_for', 'vote_against', 'vote_abstain', 'outcome'],
  attendance: ['meeting_no', 'email', 'presence'],
  decision: ['decision_no', 'meeting_no', 'committee_id', 'proposal_no', 'date', 'text_mn', 'text_en', 'owner', 'due_date',
    'status', 'evidence', 'done_at', 'closed_at'],
  user: ['email', 'role'],
  settings: ['key', 'value', 'description'],
  change_log: ['timestamp', 'user', 'sheet', 'record_id', 'field', 'old_value', 'new_value', 'reason']
};
const SEED_COMMITTEES = [
  [MAIN_COMMITTEE, 'Хөтөлбөрийн хороо', 'Curriculum Committee', '', 66.67, 'тийм'],
  ['НАС', 'Нүүр ам судлалын дэд хороо', 'Dentistry Subcommittee', '091101', 66.67, 'тийм'],
  ['АНА', 'Анагаах ухааны дэд хороо', 'Medicine Subcommittee', '091201', 66.67, 'тийм'],
  ['СУВ', 'Сувилахуйн дэд хороо', 'Nursing Subcommittee', '091301', 66.67, 'тийм'],
  ['УАУ', 'Уламжлалт анагаах ухааны дэд хороо', 'Traditional Medicine Subcommittee', '091701', 66.67, 'тийм'],
  ['НЭМ', 'Нийгмийн эрүүл мэндийн дэд хороо', 'Public Health Subcommittee', '098801', 66.67, 'тийм']
];
const SEED_SETTINGS = [
  ['default_due_days', 30, 'Шийдвэрийн хэрэгжүүлэх хугацаа (хоног), анхдагч'],
  ['reminder_enabled', 'тийм', 'Хугацаа хэтэрсэн даалгаврыг долоо хоног бүр мэйлээр сануулах']
];

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('Хөтөлбөрийн хороо — Ач АУИС').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- тохиргоо ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
let SS_ = null;
function ss_() {
  if (SS_) return SS_;
  const id = props_().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Бааз тохируулаагүй байна. Apps Script дээр setup() функцийг ажиллуулна уу.');
  SS_ = SpreadsheetApp.openById(id);
  return SS_;
}

/** Нэг удаа ажиллуулна: бааз (Sheet) үүсгэж, хуудас, толгой, анхны өгөгдлийг оруулна. Дахин ажиллуулахад дутууг л нэмнэ. */
function setup() {
  let id = props_().getProperty('SPREADSHEET_ID');
  if (!id) { id = SpreadsheetApp.create('Хөтөлбөрийн хороо — бааз').getId(); props_().setProperty('SPREADSHEET_ID', id); }
  if (!props_().getProperty('CURRICULUM_SPREADSHEET_ID')) props_().setProperty('CURRICULUM_SPREADSHEET_ID', DEFAULT_CURRICULUM_ID);
  SS_ = null;
  const ss = ss_();
  Object.keys(HEAD).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.appendRow(HEAD[name]); sh.setFrozenRows(1); }
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[name].length).setNumberFormat('@');   // огноо, цагийг текстээр хадгална
  });
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Хуудас1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  const seed = (name, rows) => { const sh = ss.getSheetByName(name); if (sh.getLastRow() < 2) rows.forEach(r => sh.appendRow(r)); };
  seed('committee', SEED_COMMITTEES);
  seed('settings', SEED_SETTINGS);
  seed('user', [[s_(Session.getEffectiveUser().getEmail()).toLowerCase(), SYS_ROLES.ADMIN]]);
  return ss.getUrl();
}

/** Долоо хоног бүрийн сануулга (Даваа 08:00). */
function installTriggers() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'weeklyReminder').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('weeklyReminder').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
}

/* ---------- өгөгдлийн туслах ---------- */
function s_(v) { return String(v === null || v === undefined ? '' : v).trim(); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Asia/Ulaanbaatar'; }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'); }
function read_(name) {
  const sh = ss_().getSheetByName(name), v = sh.getDataRange().getValues(), head = v[0].map(s_);
  const rows = [];
  v.slice(1).forEach((r, i) => {
    if (!r.some(x => s_(x) !== '')) return;
    const o = { _row: i + 2 };
    head.forEach((h, j) => { if (h) o[h] = r[j] instanceof Date ? Utilities.formatDate(r[j], tz_(), 'yyyy-MM-dd') : s_(r[j]); });
    rows.push(o);
  });
  return rows;
}
function clean_(o) { const r = {}; Object.keys(o).forEach(k => { if (k !== '_row') r[k] = o[k]; }); return r; }
function insert_(name, obj, rid) {
  const sh = ss_().getSheetByName(name);
  sh.appendRow(HEAD[name].map(h => obj[h] === undefined ? '' : obj[h]));
  log_(name, rid, '*', '', 'шинэ', '');
}
/** Мөрийг шинэчилнэ; өөрчлөгдсөн талбар бүрийг change_log-д бичнэ. */
function update_(name, row, obj, rid, reason) {
  const sh = ss_().getSheetByName(name), cur = sh.getRange(row, 1, 1, HEAD[name].length).getValues()[0].map(s_);
  const next = HEAD[name].map((h, i) => obj[h] === undefined ? cur[i] : s_(obj[h]));
  next.forEach((v, i) => { if (v !== cur[i]) log_(name, rid, HEAD[name][i], cur[i], v, reason); });
  sh.getRange(row, 1, 1, next.length).setValues([next]);
}
function delete_(name, row, rid, reason) { ss_().getSheetByName(name).deleteRow(row); log_(name, rid, '*', 'устгасан', '', reason); }

let LOGBUF_ = [];
function log_(sheet, rid, field, oldV, newV, reason) { LOGBUF_.push([now_(), me_().email, sheet, rid, field, s_(oldV), s_(newV), reason || '']); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Өөр хэрэглэгч засвар хийж байна, дахин оролдоно уу.');
  try {
    const r = fn();
    if (LOGBUF_.length) { const sh = ss_().getSheetByName('change_log'); LOGBUF_.forEach(l => sh.appendRow(l)); }
    return r;
  } finally { LOGBUF_ = []; SpreadsheetApp.flush(); lock.releaseLock(); }
}
function settings_() { const o = {}; read_('settings').forEach(r => o[r.key] = r.value); return o; }

/* ---------- хэрэглэгч, эрх ---------- */
let ME_ = null;
function me_() {
  if (ME_) return ME_;
  const email = s_(Session.getActiveUser().getEmail()).toLowerCase();
  if (!email) throw new Error('Сургуулийн мэйлээр нэвтэрнэ үү.');
  const users = read_('user'), u = users.find(o => o.email.toLowerCase() === email);
  let role = u ? u.role : SYS_ROLES.USER;
  if (!users.length && email === s_(Session.getEffectiveUser().getEmail()).toLowerCase()) role = SYS_ROLES.ADMIN;
  ME_ = { email, sysRole: role };
  return ME_;
}
function isAdmin_() { return me_().sysRole === SYS_ROLES.ADMIN; }
/** Тухайн хороонд өнөөдөр эзэлж буй дүр. */
function cRole_(committeeId, members) {
  const m = activeMembers_(members || read_('member'), committeeId, today_()).find(x => x.email.toLowerCase() === me_().email);
  return m ? m.role : '';
}
function who_(committeeId, members) { const me = me_(); return { email: me.email, sysRole: me.sysRole, cRole: cRole_(committeeId, members) }; }
function needOfficer_(committeeId) {
  const r = cRole_(committeeId);
  if (!isAdmin_() && r !== C_ROLES.CHAIR && r !== C_ROLES.SECRETARY) throw new Error('Энэ үйлдлийг тухайн хорооны ахлагч, нарийн бичиг эсвэл админ хийнэ.');
}
function needAdmin_() { if (!isAdmin_()) throw new Error('Зөвхөн админ.'); }

/* ---------- сургалтын төлөвлөгөөний баазаас унших (зөвхөн унших) ---------- */
function curriculumRef_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('curriculum_ref');
  if (hit) return JSON.parse(hit);
  const out = { programs: [], courses: [], error: '' };
  try {
    const ss = SpreadsheetApp.openById(props_().getProperty('CURRICULUM_SPREADSHEET_ID') || DEFAULT_CURRICULUM_ID);
    const tab = (name, cols) => {
      const sh = ss.getSheetByName(name); if (!sh) return [];
      const v = sh.getDataRange().getValues(), h = v[0].map(s_);
      return v.slice(1).filter(r => s_(r[0])).map(r => { const o = {}; cols.forEach(c => o[c] = s_(r[h.indexOf(c)])); return o; });
    };
    out.programs = tab('program', ['program_index', 'abbr', 'profession_mn', 'profession_en']);
    out.courses = tab('course', ['course_code', 'name_mn', 'name_en']);
    cache.put('curriculum_ref', JSON.stringify(out), 21600);
  } catch (e) { out.error = 'Сургалтын төлөвлөгөөний баазыг уншиж чадсангүй: ' + e.message; }
  return out;
}

/* ---------- ачаалах, нүүр ---------- */
function api_bootstrap() {
  const me = me_(), members = read_('member'), today = today_();
  const roles = {};
  members.filter(m => m.email.toLowerCase() === me.email && (!m.start_date || m.start_date <= today) && (!m.end_date || m.end_date >= today))
    .forEach(m => roles[m.committee_id] = m.role);
  return {
    me, roles, committees: read_('committee').map(clean_), settings: settings_(), ref: curriculumRef_(),
    types: P_TYPES, P: P_STATUS, M: M_STATUS, D: D_STATUS, O: OUTCOMES, PR: PRESENCE, CR: C_ROLES, main: MAIN_COMMITTEE,
    lang: props_().getProperty('lang:' + me.email) || 'mn', url: isAdmin_() ? ss_().getUrl() : ''
  };
}
function api_setLang(lang) { lang = lang === 'en' ? 'en' : 'mn'; props_().setProperty('lang:' + me_().email, lang); return lang; }

/** Миний хийх ажил. */
function api_home() {
  const me = me_(), today = today_(), members = read_('member');
  const officerOf = c => isAdmin_() || [C_ROLES.CHAIR, C_ROLES.SECRETARY].indexOf(cRole_(c, members)) >= 0;
  const myCommittees = read_('committee').map(c => c.committee_id).filter(c => isAdmin_() || cRole_(c, members));
  const props = read_('proposal'), decs = read_('decision');
  return {
    toReview: props.filter(p => p.status === P_STATUS.REVIEW && p.reviewer === me.email).map(clean_),
    toAssign: props.filter(p => p.status === P_STATUS.SUBMITTED && officerOf(p.committee_id)).map(clean_),
    ready: props.filter(p => p.status === P_STATUS.READY && !p.meeting_no && officerOf(p.committee_id)).map(clean_),
    myDrafts: props.filter(p => p.submitted_by === me.email && proposalEditable_(p.status)).map(clean_),
    meetings: read_('meeting').filter(m => m.status === M_STATUS.PLANNED && myCommittees.indexOf(m.committee_id) >= 0).map(clean_),
    myTasks: decs.filter(d => d.owner === me.email && d.status === D_STATUS.ACTIVE).map(clean_),
    overdue: overdue_(decs, today).map(clean_),
    today
  };
}

/* ---------- санал ---------- */
function api_proposals() {
  const own = me_().email;
  return read_('proposal').filter(p => p.status !== P_STATUS.DRAFT || p.submitted_by === own || isAdmin_()).map(clean_);
}
function api_proposal(no) {
  const p = read_('proposal').find(x => x.proposal_no === no);
  if (!p) throw new Error('Санал олдсонгүй: ' + no);
  const items = read_('agenda_item').filter(i => i.proposal_no === no).map(clean_);
  const history = read_('change_log').filter(l => l.record_id === no).map(clean_);
  return { p: clean_(p), items, history, who: who_(p.committee_id) };
}
const P_EDIT = ['type', 'committee_id', 'program_index', 'course_codes', 'title', 'current_state', 'proposed_change', 'rationale',
  'credit_impact', 'plo_impact', 'attachments', 'escalate'];
function api_saveProposal(obj) {
  return withLock_(() => {
    const all = read_('proposal'), me = me_();
    const data = {}; P_EDIT.forEach(k => { if (obj[k] !== undefined) data[k] = s_(obj[k]); });
    if (data.credit_impact && isNaN(Number(data.credit_impact))) throw new Error('Кредитийн нөлөө тоо байна.');
    if (data.committee_id && !read_('committee').some(c => c.committee_id === data.committee_id)) throw new Error('Хороо олдсонгүй.');
    if (!obj.proposal_no) {
      const no = nextNo_('САН-' + today_().slice(0, 4) + '-', all.map(p => p.proposal_no), 3);
      insert_('proposal', Object.assign(data, { proposal_no: no, submitted_by: me.email, status: P_STATUS.DRAFT, updated_at: now_() }), no);
      return no;
    }
    const p = all.find(x => x.proposal_no === obj.proposal_no);
    if (!p) throw new Error('Санал олдсонгүй.');
    if (!proposalEditable_(p.status)) throw new Error('Зөвхөн Ноорог/Буцаасан саналыг засна.');
    if (p.submitted_by !== me.email && !isAdmin_()) throw new Error('Зөвхөн санал гаргагч засна.');
    update_('proposal', p._row, Object.assign(data, { updated_at: now_() }), p.proposal_no, '');
    return p.proposal_no;
  });
}
function api_deleteProposal(no) {
  return withLock_(() => {
    const p = read_('proposal').find(x => x.proposal_no === no);
    if (!p || p.status !== P_STATUS.DRAFT) throw new Error('Зөвхөн ноорог саналыг устгана.');
    if (p.submitted_by !== me_().email && !isAdmin_()) throw new Error('Зөвхөн санал гаргагч устгана.');
    delete_('proposal', p._row, no, '');
  });
}
/** action: submit | assign | review | return */
function api_proposalAction(no, action, info) {
  info = info || {};
  return withLock_(() => {
    const p = read_('proposal').find(x => x.proposal_no === no);
    if (!p) throw new Error('Санал олдсонгүй.');
    const r = proposalTransition_(p, action, who_(p.committee_id), info);
    if (r.error) throw new Error(r.error);
    const upd = { status: r.to, updated_at: now_() };
    if (action === 'submit') upd.submitted_at = now_();
    if (action === 'assign') upd.reviewer = s_(info.reviewer).toLowerCase();
    if (action === 'review') upd.review_note = s_(info.note);
    if (action === 'return') { upd.return_note = s_(info.note); upd.meeting_no = ''; }
    update_('proposal', p._row, upd, no, s_(info.note));
    return r.to;
  });
}

/* ---------- хурал ---------- */
function api_meetings() { return read_('meeting').map(clean_).sort((a, b) => a.date < b.date ? 1 : -1); }
function api_meeting(no) {
  const m = read_('meeting').find(x => x.meeting_no === no);
  if (!m) throw new Error('Хурал олдсонгүй: ' + no);
  const members = read_('member'), com = read_('committee').find(c => c.committee_id === m.committee_id) || {};
  const att = read_('attendance').filter(a => a.meeting_no === no);
  const items = read_('agenda_item').filter(i => i.meeting_no === no).sort((a, b) => Number(a.order) - Number(b.order)).map(clean_);
  const props = read_('proposal');
  return {
    m: clean_(m), committee: clean_(com), items, attendance: att.map(clean_),
    members: activeMembers_(members, m.committee_id, m.date).map(clean_),
    quorum: quorum_(members, att, com, m.date),
    proposals: props.filter(p => items.some(i => i.proposal_no === p.proposal_no)).map(clean_),
    candidates: props.filter(p => p.committee_id === m.committee_id && p.status === P_STATUS.READY && (!p.meeting_no || p.meeting_no === no)).map(clean_),
    officer: isAdmin_() || [C_ROLES.CHAIR, C_ROLES.SECRETARY].indexOf(cRole_(m.committee_id, members)) >= 0
  };
}
function api_saveMeeting(obj) {
  return withLock_(() => {
    needOfficer_(obj.committee_id);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(s_(obj.date))) throw new Error('Огноо yyyy-mm-dd хэлбэртэй байна.');
    const all = read_('meeting'), data = { date: s_(obj.date), time: s_(obj.time), place: s_(obj.place) };
    if (!obj.meeting_no) {
      const no = nextNo_('ХУР-' + obj.committee_id + '-' + data.date.slice(0, 4) + '-', all.map(m => m.meeting_no), 2);
      insert_('meeting', Object.assign(data, { meeting_no: no, committee_id: obj.committee_id, status: M_STATUS.PLANNED }), no);
      return no;
    }
    const m = all.find(x => x.meeting_no === obj.meeting_no);
    if (!m || m.status !== M_STATUS.PLANNED) throw new Error('Зөвхөн төлөвлөсөн хурлыг засна.');
    update_('meeting', m._row, data, m.meeting_no, '');
    return m.meeting_no;
  });
}
function plannedMeeting_(no) {
  const m = read_('meeting').find(x => x.meeting_no === no);
  if (!m) throw new Error('Хурал олдсонгүй.');
  needOfficer_(m.committee_id);
  if (m.status !== M_STATUS.PLANNED) throw new Error('Хурал аль хэдийн ' + m.status + ' төлөвтэй.');
  return m;
}
/** Хэлэлцэх асуудлыг тогтооно (Хэлэлцэхэд бэлэн, тухайн хорооны саналууд). */
function api_setAgenda(no, proposalNos) {
  return withLock_(() => {
    const m = plannedMeeting_(no), props = read_('proposal');
    proposalNos.forEach(pn => {
      const p = props.find(x => x.proposal_no === pn);
      if (!p || p.committee_id !== m.committee_id || p.status !== P_STATUS.READY) throw new Error(pn + ': энэ хорооны хэлэлцэхэд бэлэн санал биш.');
      if (p.meeting_no && p.meeting_no !== no) throw new Error(pn + ': өөр хуралд (' + p.meeting_no + ') орсон байна.');
    });
    const items = read_('agenda_item').filter(i => i.meeting_no === no);
    items.filter(i => proposalNos.indexOf(i.proposal_no) < 0).sort((a, b) => b._row - a._row).forEach(i => {
      delete_('agenda_item', i._row, no + '/' + i.proposal_no, 'хэлэлцэх асуудлаас хасав');
      const p = read_('proposal').find(x => x.proposal_no === i.proposal_no); if (p) update_('proposal', p._row, { meeting_no: '' }, p.proposal_no, '');
    });
    const left = read_('agenda_item').filter(i => i.meeting_no === no);
    proposalNos.forEach((pn, k) => {
      const it = left.find(i => i.proposal_no === pn);
      if (it) update_('agenda_item', it._row, { order: k + 1 }, no + '/' + pn, '');
      else {
        insert_('agenda_item', { id: no + '/' + pn, meeting_no: no, order: k + 1, proposal_no: pn }, no + '/' + pn);
        const p = read_('proposal').find(x => x.proposal_no === pn); update_('proposal', p._row, { meeting_no: no }, pn, '');
      }
    });
  });
}
/** Ирц, асуудал бүрийн товч яриа, санал хураалт, үр дүн, тэмдэглэлийг хадгална. */
function api_saveMinutes(no, data) {
  return withLock_(() => {
    const m = plannedMeeting_(no), valid = activeMembers_(read_('member'), m.committee_id, m.date).map(x => x.email);
    const att = read_('attendance').filter(a => a.meeting_no === no);
    (data.attendance || []).forEach(a => {
      if (valid.indexOf(a.email) < 0) throw new Error(a.email + ' энэ хорооны гишүүн биш.');
      if ([PRESENCE.PRESENT, PRESENCE.EXCUSED, PRESENCE.ABSENT].indexOf(a.presence) < 0) throw new Error('Ирцийн утга буруу.');
      const cur = att.find(x => x.email === a.email);
      if (cur) update_('attendance', cur._row, { presence: a.presence }, no + '/' + a.email, '');
      else insert_('attendance', { meeting_no: no, email: a.email, presence: a.presence }, no + '/' + a.email);
    });
    const items = read_('agenda_item').filter(i => i.meeting_no === no);
    (data.items || []).forEach(x => {
      const it = items.find(i => i.proposal_no === x.proposal_no); if (!it) return;
      const upd = {}; ['summary', 'vote_for', 'vote_against', 'vote_abstain', 'outcome'].forEach(k => { if (x[k] !== undefined) upd[k] = s_(x[k]); });
      update_('agenda_item', it._row, upd, it.id, '');
    });
    if (data.minutes_note !== undefined) update_('meeting', m._row, { minutes_note: s_(data.minutes_note) }, no, '');
  });
}
/** Хурлыг хааж (Болсон), үр дүнг саналд хэрэглэж, шийдвэр үүсгэнэ. */
function api_closeMeeting(no) {
  return withLock_(() => {
    const m = plannedMeeting_(no), members = read_('member'), com = read_('committee').find(c => c.committee_id === m.committee_id);
    const q = quorum_(members, read_('attendance').filter(a => a.meeting_no === no), com, m.date);
    if (!q.ok) throw new Error(`Ирц хүрэлцэхгүй: ${q.present}/${q.total} (${q.pct}%), шаардлагатай ${q.need}%. Хурал хүчингүй тул шийдвэр бүртгэхгүй.`);
    const items = read_('agenda_item').filter(i => i.meeting_no === no);
    if (!items.length) throw new Error('Хэлэлцэх асуудал алга.');
    items.forEach(i => { const e = checkVote_(i, q.present); if (e) throw new Error(i.proposal_no + ': ' + e); });
    const props = read_('proposal'), res = applyOutcomes_(items, props), st = settings_();
    const decNos = read_('decision').map(d => d.decision_no), year = m.date.slice(0, 4), made = [];
    res.forEach(r => {
      const p = props.find(x => x.proposal_no === r.proposal_no), it = items.find(i => i.proposal_no === r.proposal_no);
      const upd = { status: r.status, meeting_no: '', updated_at: now_() };
      if (r.committee_id) { upd.committee_id = r.committee_id; upd.escalate = 'тийм'; }
      if (r.decision) {
        const dn = nextNo_('ШИЙ-' + m.committee_id + '-' + year + '-', decNos, 2); decNos.push(dn); made.push(dn);
        insert_('decision', {
          decision_no: dn, meeting_no: no, committee_id: m.committee_id, proposal_no: p.proposal_no, date: m.date,
          text_mn: (r.outcome === OUTCOMES.SUPPORT ? 'Дэмжив: ' : 'Татгалзав: ') + p.title + '. ' + (r.outcome === OUTCOMES.SUPPORT ? p.proposed_change : (it.summary || '')),
          owner: r.decisionStatus === D_STATUS.ACTIVE ? p.submitted_by : '', status: r.decisionStatus,
          due_date: r.decisionStatus === D_STATUS.ACTIVE ? addDays_(m.date, Number(st.default_due_days) || 30) : '',
          closed_at: r.decisionStatus === D_STATUS.CLOSED ? now_() : ''
        }, dn);
        upd.decision_no = dn;
      } else if (r.outcome === OUTCOMES.RETURN) upd.return_note = it.summary || 'Хурлаас буцаав';
      if (r.outcome !== it.outcome) update_('agenda_item', it._row, { outcome: r.outcome }, it.id, '');
      update_('proposal', p._row, upd, p.proposal_no, no);
    });
    update_('meeting', m._row, { status: M_STATUS.HELD, closed_by: me_().email, closed_at: now_() }, no, '');
    return { decisions: made, quorum: q };
  });
}
function api_cancelMeeting(no, reason) {
  return withLock_(() => {
    const m = plannedMeeting_(no);
    if (!s_(reason)) throw new Error('Цуцлах шалтгаан заавал.');
    read_('proposal').filter(p => p.meeting_no === no).forEach(p => update_('proposal', p._row, { meeting_no: '' }, p.proposal_no, reason));
    update_('meeting', m._row, { status: M_STATUS.CANCELLED, minutes_note: reason }, no, reason);
  });
}

/* ---------- шийдвэр, даалгавар ---------- */
function api_decisions() { return read_('decision').map(clean_).sort((a, b) => a.decision_no < b.decision_no ? 1 : -1); }
/** Хэрэгжүүлж буй шийдвэрийн текст, хариуцагч, хугацааг засна (ахлагч, нарийн бичиг). */
function api_saveDecision(no, obj) {
  return withLock_(() => {
    const d = read_('decision').find(x => x.decision_no === no);
    if (!d) throw new Error('Шийдвэр олдсонгүй.');
    needOfficer_(d.committee_id);
    if (d.status !== D_STATUS.ACTIVE) throw new Error('Зөвхөн хэрэгжүүлж буй шийдвэрийг засна.');
    if (obj.due_date && !/^\d{4}-\d{2}-\d{2}$/.test(s_(obj.due_date))) throw new Error('Хугацаа yyyy-mm-dd хэлбэртэй байна.');
    const upd = {}; ['text_mn', 'text_en', 'owner', 'due_date'].forEach(k => { if (obj[k] !== undefined) upd[k] = k === 'owner' ? s_(obj[k]).toLowerCase() : s_(obj[k]); });
    update_('decision', d._row, upd, no, s_(obj.reason));
  });
}
/** action: done | close | reopen */
function api_decisionAction(no, action, info) {
  info = info || {};
  return withLock_(() => {
    const d = read_('decision').find(x => x.decision_no === no);
    if (!d) throw new Error('Шийдвэр олдсонгүй.');
    const r = decisionTransition_(d, action, who_(d.committee_id), info);
    if (r.error) throw new Error(r.error);
    const upd = { status: r.to };
    if (action === 'done') { upd.evidence = s_(info.evidence); upd.done_at = now_(); }
    if (action === 'close') upd.closed_at = now_();
    if (action === 'reopen') upd.done_at = '';
    update_('decision', d._row, upd, no, s_(info.note || info.evidence));
    return r.to;
  });
}
/** Дүрэм 6: хугацаа хэтэрсэн даалгаврыг хариуцагчид мэйлээр сануулна. */
function weeklyReminder() {
  if (settings_().reminder_enabled !== 'тийм') return 0;
  const by = {};
  overdue_(read_('decision'), today_()).forEach(d => { if (d.owner) (by[d.owner] = by[d.owner] || []).push(d); });
  Object.keys(by).forEach(email => MailApp.sendEmail(email, 'Хөтөлбөрийн хороо: хугацаа хэтэрсэн шийдвэр (' + by[email].length + ')',
    by[email].map(d => `${d.decision_no} · хугацаа ${d.due_date}\n${d.text_mn}`).join('\n\n') + '\n\nСистем: ' + ScriptApp.getService().getUrl()));
  return Object.keys(by).length;
}

/* ---------- хороо, гишүүн, хэрэглэгч, тохиргоо (админ) ---------- */
function api_members() { return read_('member').map(clean_); }
function api_saveCommittee(obj) {
  return withLock_(() => {
    needAdmin_();
    const q = Number(obj.quorum_pct);
    if (!(q > 0 && q <= 100)) throw new Error('Ирцийн хувь 1–100 байна.');
    const c = read_('committee').find(x => x.committee_id === obj.committee_id);
    const data = { name_mn: s_(obj.name_mn), name_en: s_(obj.name_en), program_index: s_(obj.program_index), quorum_pct: q, active: s_(obj.active) || 'тийм' };
    if (c) update_('committee', c._row, data, c.committee_id, '');
    else { if (!/^[А-ЯӨҮЁA-Z]{2,6}$/.test(s_(obj.committee_id))) throw new Error('Хорооны код 2–6 том үсэг.'); insert_('committee', Object.assign(data, { committee_id: s_(obj.committee_id) }), obj.committee_id); }
  });
}
function api_saveMember(obj) {
  return withLock_(() => {
    needAdmin_();
    const email = s_(obj.email).toLowerCase();
    if (!/^[^@\s]+@ach\.edu\.mn$/.test(email)) throw new Error('Мэйл @ach.edu.mn байна.');
    if ([C_ROLES.CHAIR, C_ROLES.SECRETARY, C_ROLES.MEMBER].indexOf(obj.role) < 0) throw new Error('Дүр буруу.');
    if (!read_('committee').some(c => c.committee_id === obj.committee_id)) throw new Error('Хороо олдсонгүй.');
    const all = read_('member');
    const data = { committee_id: obj.committee_id, email, name: s_(obj.name), role: obj.role, position: s_(obj.position), start_date: s_(obj.start_date), end_date: s_(obj.end_date) };
    const overlap = all.filter(m => m.id !== s_(obj.id) && m.committee_id === obj.committee_id && m.role === C_ROLES.CHAIR && obj.role === C_ROLES.CHAIR &&
      (!m.end_date || !data.start_date || m.end_date >= data.start_date) && (!data.end_date || !m.start_date || data.end_date >= m.start_date));
    if (overlap.length) throw new Error('Энэ хороонд ижил хугацаанд өөр ахлагч бүртгэлтэй: ' + overlap[0].email);
    const m = all.find(x => x.id === s_(obj.id));
    if (m) { update_('member', m._row, data, m.id, ''); return m.id; }
    const id = nextNo_('M', all.map(x => x.id), 4);
    insert_('member', Object.assign(data, { id }), id);
    return id;
  });
}
function api_deleteMember(id) {
  return withLock_(() => { needAdmin_(); const m = read_('member').find(x => x.id === id); if (!m) throw new Error('Олдсонгүй.'); delete_('member', m._row, id, ''); });
}
function api_users() { needAdmin_(); return read_('user').map(clean_); }
function api_saveUser(u) {
  return withLock_(() => {
    needAdmin_();
    const email = s_(u.email).toLowerCase(), cur = read_('user').find(x => x.email.toLowerCase() === email);
    if ([SYS_ROLES.ADMIN, SYS_ROLES.USER, ''].indexOf(u.role) < 0) throw new Error('Дүр буруу.');
    if (cur && !u.role) delete_('user', cur._row, email, '');
    else if (cur) update_('user', cur._row, { role: u.role }, email, '');
    else if (u.role) insert_('user', { email, role: u.role }, email);
  });
}
function api_saveSettings(obj) {
  return withLock_(() => {
    needAdmin_();
    read_('settings').forEach(r => { if (obj[r.key] !== undefined) update_('settings', r._row, { value: s_(obj[r.key]) }, r.key, ''); });
  });
}
function api_log(recordId) {
  needAdmin_();
  return read_('change_log').filter(l => !recordId || l.record_id.indexOf(recordId) >= 0).slice(-500).reverse().map(clean_);
}
