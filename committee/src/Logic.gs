/**
 * Хөтөлбөрийн хорооны систем — цэвэр логик (Google API ашиглахгүй, тестлэгдэнэ).
 */
const MAIN_COMMITTEE = 'ҮНД';
const SYS_ROLES = { ADMIN: 'Админ', USER: 'Хэрэглэгч' };
const C_ROLES = { CHAIR: 'ахлагч', SECRETARY: 'нарийн бичиг', MEMBER: 'гишүүн' };

const P_STATUS = {
  DRAFT: 'Ноорог', SUBMITTED: 'Ирүүлсэн', REVIEW: 'Хянагдаж буй', READY: 'Хэлэлцэхэд бэлэн',
  RETURNED: 'Буцаасан', SUPPORTED: 'Дэмжсэн', REJECTED: 'Татгалзсан'
};
const P_TYPES = ['Хичээл нэмэх', 'Хичээл хасах', 'Кредит/цаг өөрчлөх', 'Улирал өөрчлөх', 'Хичээлийн хөтөлбөр шинэчлэх', 'Шинэ хөтөлбөр', 'Бусад'];
const M_STATUS = { PLANNED: 'Төлөвлөсөн', HELD: 'Болсон', CANCELLED: 'Цуцалсан' };
const OUTCOMES = { SUPPORT: 'Дэмжсэн', REJECT: 'Татгалзсан', POSTPONE: 'Хойшлуулсан', RETURN: 'Буцаасан', ESCALATED: 'Үндсэн хороонд шилжсэн' };
const PRESENCE = { PRESENT: 'Ирсэн', EXCUSED: 'Чөлөөтэй', ABSENT: 'Тасалсан' };
const D_STATUS = { ACTIVE: 'Хэрэгжүүлж буй', DONE: 'Хэрэгжсэн', CLOSED: 'Хаагдсан' };

/** Санал засагдах боломжтой төлөв (дүрэм 1). */
function proposalEditable_(status) { return status === P_STATUS.DRAFT || status === P_STATUS.RETURNED || status === ''; }

/**
 * Саналын төлөвийн шилжилт. who = { email, sysRole, cRole (тухайн хорооны дүр) }.
 * Буцаах утга: { to, error }.
 */
function proposalTransition_(p, action, who, info) {
  info = info || {};
  const st = p.status || P_STATUS.DRAFT, admin = who.sysRole === SYS_ROLES.ADMIN;
  const officer = admin || who.cRole === C_ROLES.CHAIR || who.cRole === C_ROLES.SECRETARY;
  const fail = m => ({ error: m });
  switch (action) {
    case 'submit': {
      if (!proposalEditable_(st)) return fail('Зөвхөн Ноорог/Буцаасан саналыг ирүүлнэ.');
      if (!admin && p.submitted_by && p.submitted_by !== who.email) return fail('Зөвхөн санал гаргагч ирүүлнэ.');
      const miss = validateProposal_(p);
      if (miss.length) return fail('Дутуу талбар: ' + miss.join(', '));
      return { to: P_STATUS.SUBMITTED };
    }
    case 'assign':
      if (st !== P_STATUS.SUBMITTED && st !== P_STATUS.REVIEW) return fail('Зөвхөн Ирүүлсэн саналд хянагч томилно.');
      if (!officer) return fail('Хянагчийг хорооны ахлагч, нарийн бичиг томилно.');
      if (!info.reviewer) return fail('Хянагчийн мэйл хоосон байна.');
      return { to: P_STATUS.REVIEW };
    case 'review':   // дүрэм 2: дүгнэлтгүй бол хэлэлцэхэд бэлэн болохгүй
      if (st !== P_STATUS.REVIEW) return fail('Санал хянагдаж буй төлөвт биш байна.');
      if (!admin && who.email !== p.reviewer) return fail('Зөвхөн томилогдсон хянагч дүгнэлт бичнэ.');
      if (!String(info.note || '').trim()) return fail('Хянагчийн дүгнэлт заавал.');
      return { to: P_STATUS.READY };
    case 'return':
      if ([P_STATUS.SUBMITTED, P_STATUS.REVIEW, P_STATUS.READY].indexOf(st) < 0) return fail('Энэ төлөвөөс буцаах боломжгүй.');
      if (!officer && who.email !== p.reviewer) return fail('Буцаах эрхгүй.');
      if (!String(info.note || '').trim()) return fail('Буцаах шалтгаан заавал.');
      return { to: P_STATUS.RETURNED };
    default: return fail('Үл мэдэх үйлдэл: ' + action);
  }
}

function validateProposal_(p) {
  const need = { type: 'төрөл', committee_id: 'хороо', title: 'гарчиг', proposed_change: 'санал болгож буй өөрчлөлт', rationale: 'үндэслэл' };
  const miss = Object.keys(need).filter(k => !String(p[k] || '').trim()).map(k => need[k]);
  if (p.type && P_TYPES.indexOf(p.type) < 0) miss.push('төрлийн утга буруу');
  return miss;
}

/** Дүрэм 5: үндсэн хороонд шилжих эсэх. */
function needsEscalation_(p) {
  if (p.committee_id === MAIN_COMMITTEE) return false;
  if (String(p.escalate || '') === 'тийм') return true;
  if (p.type === 'Шинэ хөтөлбөр') return true;
  if (String(p.program_index || '').split(',').map(s => s.trim()).filter(Boolean).length > 1) return true;
  return Number(p.credit_impact || 0) !== 0;
}

/** Хурлын өдөр тухайн хороонд идэвхтэй гишүүд. */
function activeMembers_(members, committeeId, date) {
  return members.filter(m => m.committee_id === committeeId &&
    (!m.start_date || String(m.start_date) <= date) && (!m.end_date || String(m.end_date) >= date));
}

/** Дүрэм 3: ирц. Буцаах: { total, present, pct, ok }. */
function quorum_(members, attendance, committee, date) {
  const act = activeMembers_(members, committee.committee_id, date), emails = act.map(m => m.email);
  const present = attendance.filter(a => a.presence === PRESENCE.PRESENT && emails.indexOf(a.email) >= 0).length;
  const pct = act.length ? Math.round(present / act.length * 10000) / 100 : 0;
  const need = Number(committee.quorum_pct || 0);
  return { total: act.length, present, pct, need, ok: act.length > 0 && pct >= need };
}

/** Хэлэлцсэн асуудлын санал хураалтын шалгалт. Дэмжсэн бол ирсэн гишүүдийн талаас олон "зөвшөөрсөн" байна. */
function checkVote_(item, present) {
  const f = Number(item.vote_for || 0), a = Number(item.vote_against || 0), b = Number(item.vote_abstain || 0);
  if ([f, a, b].some(x => x < 0 || x !== Math.floor(x))) return 'Санал хураалтын тоо сөрөг биш бүхэл байна.';
  if (f + a + b > present) return 'Санал өгсөн тоо (' + (f + a + b) + ') ирсэн гишүүнээс (' + present + ') их байна.';
  const allowed = [OUTCOMES.SUPPORT, OUTCOMES.REJECT, OUTCOMES.POSTPONE, OUTCOMES.RETURN];
  if (allowed.indexOf(item.outcome) < 0) return 'Үр дүн сонгоогүй байна.';
  if (item.outcome === OUTCOMES.SUPPORT && !(f * 2 > present)) return 'Дэмжихэд ирсэн гишүүдийн олонх (' + (Math.floor(present / 2) + 1) + ') зөвшөөрөх ёстой.';
  return '';
}

/**
 * Хурлыг хаахад асуудал бүрийн үр дүнг саналд хэрэглэнэ (дүрэм 4, 5).
 * Буцаах: [{ proposal_no, status, committee_id?, outcome, decision: bool, decisionStatus? }]
 */
function applyOutcomes_(items, proposals) {
  return items.map(it => {
    const p = proposals.find(x => x.proposal_no === it.proposal_no) || {};
    switch (it.outcome) {
      case OUTCOMES.SUPPORT:
        if (needsEscalation_(p)) return { proposal_no: p.proposal_no, status: P_STATUS.READY, committee_id: MAIN_COMMITTEE, outcome: OUTCOMES.ESCALATED, decision: false };
        return { proposal_no: p.proposal_no, status: P_STATUS.SUPPORTED, outcome: it.outcome, decision: true, decisionStatus: D_STATUS.ACTIVE };
      case OUTCOMES.REJECT:
        return { proposal_no: p.proposal_no, status: P_STATUS.REJECTED, outcome: it.outcome, decision: true, decisionStatus: D_STATUS.CLOSED };
      case OUTCOMES.RETURN:
        return { proposal_no: p.proposal_no, status: P_STATUS.RETURNED, outcome: it.outcome, decision: false };
      default:   // Хойшлуулсан: дараагийн хуралд дахин орно
        return { proposal_no: p.proposal_no, status: P_STATUS.READY, outcome: OUTCOMES.POSTPONE, decision: false };
    }
  });
}

/** Шийдвэрийн төлөвийн шилжилт. */
function decisionTransition_(d, action, who, info) {
  info = info || {};
  const admin = who.sysRole === SYS_ROLES.ADMIN, officer = admin || who.cRole === C_ROLES.CHAIR || who.cRole === C_ROLES.SECRETARY;
  if (action === 'done') {
    if (d.status !== D_STATUS.ACTIVE) return { error: 'Зөвхөн хэрэгжүүлж буй шийдвэрийг хэрэгжсэн болгоно.' };
    if (!officer && who.email !== d.owner) return { error: 'Хариуцагч эсвэл хорооны ахлагч, нарийн бичиг тэмдэглэнэ.' };
    if (!String(info.evidence || '').trim()) return { error: 'Хэрэгжилтийн нотолгоо (тайлбар эсвэл холбоос) заавал.' };
    return { to: D_STATUS.DONE };
  }
  if (action === 'close') {
    if (d.status !== D_STATUS.DONE) return { error: 'Зөвхөн хэрэгжсэн шийдвэрийг хаана.' };
    if (!officer) return { error: 'Хорооны ахлагч, нарийн бичиг хаана.' };
    return { to: D_STATUS.CLOSED };
  }
  if (action === 'reopen') {
    if (d.status !== D_STATUS.DONE) return { error: 'Зөвхөн хэрэгжсэн шийдвэрийг дахин нээнэ.' };
    if (!officer) return { error: 'Хорооны ахлагч, нарийн бичиг дахин нээнэ.' };
    return { to: D_STATUS.ACTIVE };
  }
  return { error: 'Үл мэдэх үйлдэл: ' + action };
}

/** Дүрэм 6: хугацаа хэтэрсэн шийдвэрүүд. */
function overdue_(decisions, today) {
  return decisions.filter(d => d.status === D_STATUS.ACTIVE && d.due_date && String(d.due_date) < today);
}

/**
 * Дугаарлалт. prefix жишээ: 'САН-2026-' → САН-2026-001; 'ХУР-НАС-2026-' → ХУР-НАС-2026-01.
 */
function nextNo_(prefix, existing, width) {
  let max = 0;
  existing.forEach(x => { x = String(x || ''); if (x.indexOf(prefix) === 0) { const n = parseInt(x.slice(prefix.length), 10); if (n > max) max = n; } });
  return prefix + String(max + 1).padStart(width, '0');
}

/** Огноонд хоног нэмэх (yyyy-MM-dd). */
function addDays_(date, days) {
  const d = new Date(date + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}
