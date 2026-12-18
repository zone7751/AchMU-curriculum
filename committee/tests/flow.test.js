// Бүтэн урсгал: санал → хянах → хурал → шийдвэр → хэрэгжсэн → хаагдсан (+ шилжүүлэх, ирц, эрх)
const { load } = require('./mock');
const g = load();
let ok = 0, fail = 0;
const T = (name, cond) => { if (cond) ok++; else { fail++; console.log('FAIL', name); } };
const throws = (name, fn, re) => { try { fn(); fail++; console.log('FAIL (алдаа гараагүй)', name); } catch (e) { if (!re || re.test(e.message)) ok++; else { fail++; console.log('FAIL', name, e.message); } } };
const ADMIN = 'owner@ach.edu.mn', CH = 'chair@ach.edu.mn', SEC = 'sec@ach.edu.mn', M1 = 'm1@ach.edu.mn', M2 = 'm2@ach.edu.mn', AUTH = 'teacher@ach.edu.mn', REV = 'rev@ach.edu.mn';
const MCH = 'mainchair@ach.edu.mn', MM = 'mainm@ach.edu.mn';

g.as(ADMIN).setup();
T('setup: 6 хороо', g.sheet('committee').length === 6);
T('setup: админ', g.sheet('user')[0].email === ADMIN);
g.as(ADMIN).setup();   // давтан ажиллуулахад давхардахгүй
T('setup давтан', g.sheet('committee').length === 6 && g.sheet('user').length === 1);

// Гишүүд (админ бүртгэнэ)
[[CH, 'ахлагч'], [SEC, 'нарийн бичиг'], [M1, 'гишүүн'], [M2, 'гишүүн'], [REV, 'гишүүн']].forEach(([e, r]) => g.as(ADMIN).api_saveMember({ committee_id: 'НАС', email: e, name: e.split('@')[0], role: r, start_date: '2026-01-01' }));
[[MCH, 'ахлагч'], [MM, 'гишүүн']].forEach(([e, r]) => g.as(ADMIN).api_saveMember({ committee_id: 'ҮНД', email: e, role: r, start_date: '2026-01-01' }));
throws('гишүүн: админ биш', () => g.as(CH).api_saveMember({ committee_id: 'НАС', email: 'x@ach.edu.mn', role: 'гишүүн' }), /админ/);
throws('гишүүн: домэйн', () => g.as(ADMIN).api_saveMember({ committee_id: 'НАС', email: 'x@gmail.com', role: 'гишүүн' }), /ach\.edu\.mn/);
throws('гишүүн: давхар ахлагч', () => g.as(ADMIN).api_saveMember({ committee_id: 'НАС', email: 'x@ach.edu.mn', role: 'ахлагч', start_date: '2026-06-01' }), /ахлагч/);

// 1. Санал
const no = g.as(AUTH).api_saveProposal({ type: 'Кредит/цаг өөрчлөх', committee_id: 'НАС', title: 'DNUR201 цаг засах', course_codes: 'DNUR201',
  current_state: 'Л32 С16', proposed_change: 'Л32 С32', rationale: 'Дадлага нэмэх', credit_impact: 0 });
T('санал дугаар', no === 'САН-2026-001');
throws('ирүүлэхээс өмнө хянагч', () => g.as(SEC).api_proposalAction(no, 'assign', { reviewer: REV }), /Ирүүлсэн/);
g.as(AUTH).api_proposalAction(no, 'submit');
throws('ирүүлсний дараа засах', () => g.as(AUTH).api_saveProposal({ proposal_no: no, title: 'өөр' }), /Ноорог/);
throws('гишүүн хянагч томилох', () => g.as(M1).api_proposalAction(no, 'assign', { reviewer: REV }), /ахлагч/);
g.as(SEC).api_proposalAction(no, 'assign', { reviewer: REV });
throws('дүгнэлтгүй', () => g.as(REV).api_proposalAction(no, 'review', { note: '' }), /заавал/);
// буцааж, засаж, дахин ирүүлэх
g.as(REV).api_proposalAction(no, 'return', { note: 'Үндэслэлийг дэлгэрэнгүй' });
g.as(AUTH).api_saveProposal({ proposal_no: no, rationale: 'Дадлага нэмэх, оюутны санал асуулга' });
g.as(AUTH).api_proposalAction(no, 'submit');
g.as(SEC).api_proposalAction(no, 'assign', { reviewer: REV });
g.as(REV).api_proposalAction(no, 'review', { note: 'Дэмжих нь зүйтэй' });
T('хэлэлцэхэд бэлэн', g.sheet('proposal')[0].status === 'Хэлэлцэхэд бэлэн');
T('нүүр: нарийн бичигт бэлэн санал', g.as(SEC).api_home().ready.length === 1);

// 2. Хурал (ирц хүрэлцээгүй → хаахгүй)
const mt = g.as(SEC).api_saveMeeting({ committee_id: 'НАС', date: '2026-12-18', time: '14:00', place: '301' });
T('хурлын дугаар', mt === 'ХУР-НАС-2026-01');
throws('гишүүн хурал үүсгэх', () => g.as(M1).api_saveMeeting({ committee_id: 'НАС', date: '2026-12-20' }), /ахлагч/);
g.as(SEC).api_setAgenda(mt, [no]);
T('асуудал тогтоосон', g.sheet('agenda_item').length === 1 && g.sheet('proposal')[0].meeting_no === mt);
g.as(SEC).api_saveMinutes(mt, { attendance: [{ email: CH, presence: 'Ирсэн' }, { email: SEC, presence: 'Ирсэн' }, { email: M1, presence: 'Чөлөөтэй' }],
  items: [{ proposal_no: no, summary: 'Хэлэлцэв', vote_for: 2, vote_against: 0, vote_abstain: 0, outcome: 'Дэмжсэн' }] });
throws('ирц 2/5 хүрэлцэхгүй', () => g.as(SEC).api_closeMeeting(mt), /Ирц хүрэлцэхгүй/);
T('ирц бүтэлгүйд шийдвэргүй', g.sheet('decision').length === 0);
throws('гишүүн биш ирцэд', () => g.as(SEC).api_saveMinutes(mt, { attendance: [{ email: AUTH, presence: 'Ирсэн' }] }), /гишүүн биш/);
g.as(SEC).api_saveMinutes(mt, { attendance: [{ email: M2, presence: 'Ирсэн' }, { email: REV, presence: 'Ирсэн' }],
  items: [{ proposal_no: no, vote_for: 2, vote_against: 1, vote_abstain: 1, outcome: 'Дэмжсэн' }] });
throws('олонх биш', () => g.as(SEC).api_closeMeeting(mt), /олонх/);
g.as(SEC).api_saveMinutes(mt, { items: [{ proposal_no: no, vote_for: 3, vote_against: 1, vote_abstain: 0, outcome: 'Дэмжсэн' }] });
const res = g.as(SEC).api_closeMeeting(mt);
T('шийдвэр үүссэн', res.decisions[0] === 'ШИЙ-НАС-2026-01');
const d = g.sheet('decision')[0], p = g.sheet('proposal')[0];
T('шийдвэр: хариуцагч, хугацаа', d.owner === AUTH && d.due_date === '2027-01-17' && d.status === 'Хэрэгжүүлж буй');
T('санал дэмжсэн', p.status === 'Дэмжсэн' && p.decision_no === d.decision_no);
T('хурал болсон', g.sheet('meeting')[0].status === 'Болсон');
throws('болсон хурлыг засах', () => g.as(SEC).api_saveMinutes(mt, { minutes_note: 'x' }), /Болсон/);

// 3. Хэрэгжилт, сануулга
g.setToday('2027-01-20');
T('хугацаа хэтэрсэн', g.as(CH).api_home().overdue.length === 1);
T('сануулга мэйл', g.as(ADMIN).weeklyReminder() === 1 && g.mails[0].to === AUTH);
throws('нотолгоогүй', () => g.as(AUTH).api_decisionAction(d.decision_no, 'done', {}), /нотолгоо/);
g.as(AUTH).api_decisionAction(d.decision_no, 'done', { evidence: 'Төлөвлөгөөний v2-т орсон' });
throws('хариуцагч хаах', () => g.as(AUTH).api_decisionAction(d.decision_no, 'close'), /ахлагч/);
g.as(CH).api_decisionAction(d.decision_no, 'close');
T('шийдвэр хаагдсан', g.sheet('decision')[0].status === 'Хаагдсан');

// 4. Шилжүүлэх: кредит өөрчлөх санал дэд хороонд дэмжигдвэл үндсэн хороонд очно
g.setToday('2027-02-01');
const no2 = g.as(AUTH).api_saveProposal({ type: 'Хичээл нэмэх', committee_id: 'НАС', title: 'Шинэ хичээл', proposed_change: 'DNUR299 нэмэх', rationale: 'r', credit_impact: 2 });
g.as(AUTH).api_proposalAction(no2, 'submit'); g.as(CH).api_proposalAction(no2, 'assign', { reviewer: REV }); g.as(REV).api_proposalAction(no2, 'review', { note: 'ok' });
const mt2 = g.as(CH).api_saveMeeting({ committee_id: 'НАС', date: '2027-02-01' });
g.as(CH).api_setAgenda(mt2, [no2]);
g.as(CH).api_saveMinutes(mt2, { attendance: [CH, SEC, M1, M2].map(e => ({ email: e, presence: 'Ирсэн' })), items: [{ proposal_no: no2, vote_for: 4, outcome: 'Дэмжсэн' }] });
const r2 = g.as(CH).api_closeMeeting(mt2);
const p2 = g.sheet('proposal').find(x => x.proposal_no === no2);
T('шилжсэн: шийдвэргүй', r2.decisions.length === 0);
T('шилжсэн: үндсэн хороонд', p2.committee_id === 'ҮНД' && p2.status === 'Хэлэлцэхэд бэлэн' && p2.escalate === 'тийм');
T('шилжсэн: тэмдэглэлд', g.sheet('agenda_item').find(i => i.meeting_no === mt2).outcome === 'Үндсэн хороонд шилжсэн');
throws('дэд хороо үндсэн хорооны асуудлыг авах', () => { const m = g.as(CH).api_saveMeeting({ committee_id: 'НАС', date: '2027-02-05' }); g.as(CH).api_setAgenda(m, [no2]); }, /энэ хорооны/);
const mt3 = g.as(MCH).api_saveMeeting({ committee_id: 'ҮНД', date: '2027-02-10' });
g.as(MCH).api_setAgenda(mt3, [no2]);
g.as(MCH).api_saveMinutes(mt3, { attendance: [{ email: MCH, presence: 'Ирсэн' }, { email: MM, presence: 'Ирсэн' }], items: [{ proposal_no: no2, vote_for: 2, outcome: 'Дэмжсэн' }] });
const r3 = g.as(MCH).api_closeMeeting(mt3);
T('үндсэн хорооны шийдвэр', r3.decisions[0] === 'ШИЙ-ҮНД-2027-01' && g.sheet('proposal').find(x => x.proposal_no === no2).status === 'Дэмжсэн');

// 5. Цуцлах, татгалзах
const no3 = g.as(AUTH).api_saveProposal({ type: 'Бусад', committee_id: 'НАС', title: 't', proposed_change: 'c', rationale: 'r' });
g.as(AUTH).api_proposalAction(no3, 'submit'); g.as(CH).api_proposalAction(no3, 'assign', { reviewer: REV }); g.as(REV).api_proposalAction(no3, 'review', { note: 'ok' });
const mt4 = g.as(CH).api_saveMeeting({ committee_id: 'НАС', date: '2027-03-01' });
g.as(CH).api_setAgenda(mt4, [no3]);
throws('шалтгаангүй цуцлах', () => g.as(CH).api_cancelMeeting(mt4, ''), /шалтгаан/);
g.as(CH).api_cancelMeeting(mt4, 'Ахлагч томилолттой');
T('цуцалсан хурлаас чөлөөлөгдсөн', g.sheet('proposal').find(x => x.proposal_no === no3).meeting_no === '');
const mt5 = g.as(CH).api_saveMeeting({ committee_id: 'НАС', date: '2027-03-05' });
T('хурлын дугаар дараалал', mt5 === 'ХУР-НАС-2027-04');
g.as(CH).api_setAgenda(mt5, [no3]);
g.as(CH).api_saveMinutes(mt5, { attendance: [CH, SEC, M1, M2].map(e => ({ email: e, presence: 'Ирсэн' })), items: [{ proposal_no: no3, vote_for: 0, vote_against: 4, summary: 'Үндэслэл сул', outcome: 'Татгалзсан' }] });
const r5 = g.as(CH).api_closeMeeting(mt5);
T('татгалзсан шийдвэр хаагдсан', g.sheet('decision').find(x => x.decision_no === r5.decisions[0]).status === 'Хаагдсан');

// 6. change_log, PDF HTML
T('change_log бичигдсэн', g.sheet('change_log').length > 40 && g.sheet('change_log').every(l => l.user));
T('санал түүх', g.as(AUTH).api_proposal(no).history.some(h => h.field === 'status' && h.new_value === 'Буцаасан'));
const mh = g.as(SEC).minutesHtml_(mt, 'mn');
T('тэмдэглэл PDF', !mh.draft && /ХУРЛЫН ТЭМДЭГЛЭЛ/.test(mh.body) && mh.body.indexOf(no) > 0 && /хурал хүчинтэй/.test(mh.body));
const dh = g.as(SEC).decisionHtml_(d.decision_no, 'en');
T('шийдвэр PDF EN', /CURRICULUM COMMITTEE DECISION/.test(dh.body) && dh.body.indexOf(d.decision_no) > 0 && /Responsible/.test(dh.body));
T('төлөвлөсөн хурлын PDF ноорог', g.as(SEC).minutesHtml_(mt4, 'mn').draft);
// Ноорог санал бусдад харагдахгүй
g.as(AUTH).api_saveProposal({ type: 'Бусад', committee_id: 'НАС', title: 'нууц ноорог', proposed_change: 'c', rationale: 'r' });
T('ноорог бусдад харагдахгүй', !g.as(M1).api_proposals().some(x => x.title === 'нууц ноорог') && g.as(AUTH).api_proposals().some(x => x.title === 'нууц ноорог'));
T('bootstrap', g.as(SEC).api_bootstrap().roles['НАС'] === 'нарийн бичиг' && g.as(SEC).api_bootstrap().ref.programs.length === 1);

console.log(`flow: ${ok}/${ok + fail}`);
if (fail) process.exit(1);
