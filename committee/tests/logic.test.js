// Logic.gs-ийн цэвэр функцүүдийн тест
const { load } = require('./mock');
const g = load();
let ok = 0, fail = 0;
const T = (name, cond) => { if (cond) ok++; else { fail++; console.log('FAIL', name); } };
const owner = { email: 'a@ach.edu.mn', sysRole: 'Хэрэглэгч', cRole: '' }, sec = { email: 's@ach.edu.mn', sysRole: 'Хэрэглэгч', cRole: 'нарийн бичиг' };
const P = { proposal_no: 'САН-2026-001', type: 'Хичээл нэмэх', committee_id: 'НАС', title: 'x', proposed_change: 'y', rationale: 'z', submitted_by: 'a@ach.edu.mn', status: 'Ноорог' };
// Дүрэм 1–2: төлөвийн шилжилт
T('submit ok', g.proposalTransition_(P, 'submit', owner).to === 'Ирүүлсэн');
T('submit дутуу', /Дутуу/.test(g.proposalTransition_(Object.assign({}, P, { rationale: '' }), 'submit', owner).error));
T('submit бусад хүн', !!g.proposalTransition_(P, 'submit', sec).error);
T('submit ирүүлсэн дахин', !!g.proposalTransition_(Object.assign({}, P, { status: 'Ирүүлсэн' }), 'submit', owner).error);
T('assign гишүүн биш', !!g.proposalTransition_(Object.assign({}, P, { status: 'Ирүүлсэн' }), 'assign', owner, { reviewer: 'r@ach.edu.mn' }).error);
T('assign ok', g.proposalTransition_(Object.assign({}, P, { status: 'Ирүүлсэн' }), 'assign', sec, { reviewer: 'r@ach.edu.mn' }).to === 'Хянагдаж буй');
const R = Object.assign({}, P, { status: 'Хянагдаж буй', reviewer: 'r@ach.edu.mn' }), rev = { email: 'r@ach.edu.mn', sysRole: 'Хэрэглэгч', cRole: 'гишүүн' };
T('review дүгнэлтгүй', !!g.proposalTransition_(R, 'review', rev, { note: ' ' }).error);
T('review өөр хүн', !!g.proposalTransition_(R, 'review', sec, { note: 'ok' }).error);
T('review ok', g.proposalTransition_(R, 'review', rev, { note: 'ok' }).to === 'Хэлэлцэхэд бэлэн');
T('return шалтгаангүй', !!g.proposalTransition_(R, 'return', sec, {}).error);
T('return ok', g.proposalTransition_(R, 'return', sec, { note: 'засах' }).to === 'Буцаасан');
T('editable', g.proposalEditable_('Буцаасан') && !g.proposalEditable_('Ирүүлсэн'));
// Дүрэм 5: шилжүүлэх
T('esc: энгийн', !g.needsEscalation_(P));
T('esc: кредит', g.needsEscalation_(Object.assign({}, P, { credit_impact: '2' })));
T('esc: олон хөтөлбөр', g.needsEscalation_(Object.assign({}, P, { program_index: '091101, 091201' })));
T('esc: шинэ хөтөлбөр', g.needsEscalation_(Object.assign({}, P, { type: 'Шинэ хөтөлбөр' })));
T('esc: тэмдэглэсэн', g.needsEscalation_(Object.assign({}, P, { escalate: 'тийм' })));
T('esc: үндсэн хороонд өөрөө', !g.needsEscalation_(Object.assign({}, P, { committee_id: 'ҮНД', credit_impact: 3 })));
// Дүрэм 3: ирц
const M = [1, 2, 3].map(i => ({ committee_id: 'НАС', email: i + '@x', start_date: '2026-01-01', end_date: '' })).concat([{ committee_id: 'НАС', email: 'old@x', start_date: '2020-01-01', end_date: '2025-12-31' }]);
const C = { committee_id: 'НАС', quorum_pct: 66.67 };
T('quorum 2/3 ok', g.quorum_(M, [{ email: '1@x', presence: 'Ирсэн' }, { email: '2@x', presence: 'Ирсэн' }], C, '2026-12-18').ok);
T('quorum 1/3 fail', !g.quorum_(M, [{ email: '1@x', presence: 'Ирсэн' }, { email: '2@x', presence: 'Чөлөөтэй' }], C, '2026-12-18').ok);
T('quorum хуучин гишүүн тоологдохгүй', g.quorum_(M, [{ email: 'old@x', presence: 'Ирсэн' }], C, '2026-12-18').present === 0);
T('quorum гишүүнгүй', !g.quorum_([], [], C, '2026-12-18').ok);
// Санал хураалт
T('vote ok', g.checkVote_({ vote_for: 2, vote_against: 0, vote_abstain: 0, outcome: 'Дэмжсэн' }, 3) === '');
T('vote олонх биш', /олонх/.test(g.checkVote_({ vote_for: 1, vote_against: 1, vote_abstain: 0, outcome: 'Дэмжсэн' }, 2)));
T('vote ирцээс их', /их байна/.test(g.checkVote_({ vote_for: 3, vote_against: 1, vote_abstain: 0, outcome: 'Дэмжсэн' }, 3)));
T('vote үр дүнгүй', /Үр дүн/.test(g.checkVote_({ vote_for: 0, outcome: '' }, 3)));
T('vote сөрөг', !!g.checkVote_({ vote_for: -1, outcome: 'Татгалзсан' }, 3));
// Дүрэм 4: үр дүн
const out = g.applyOutcomes_([{ proposal_no: 'A', outcome: 'Дэмжсэн' }, { proposal_no: 'B', outcome: 'Дэмжсэн' }, { proposal_no: 'C', outcome: 'Татгалзсан' }, { proposal_no: 'D', outcome: 'Хойшлуулсан' }, { proposal_no: 'E', outcome: 'Буцаасан' }],
  [{ proposal_no: 'A', committee_id: 'НАС' }, { proposal_no: 'B', committee_id: 'НАС', credit_impact: 2 }, { proposal_no: 'C' }, { proposal_no: 'D' }, { proposal_no: 'E' }]);
T('outcome дэмжсэн → шийдвэр', out[0].status === 'Дэмжсэн' && out[0].decision && out[0].decisionStatus === 'Хэрэгжүүлж буй');
T('outcome шилжсэн', out[1].committee_id === 'ҮНД' && out[1].status === 'Хэлэлцэхэд бэлэн' && !out[1].decision);
T('outcome татгалзсан → хаагдсан шийдвэр', out[2].status === 'Татгалзсан' && out[2].decisionStatus === 'Хаагдсан');
T('outcome хойшлуулсан', out[3].status === 'Хэлэлцэхэд бэлэн' && !out[3].decision);
T('outcome буцаасан', out[4].status === 'Буцаасан');
// Шийдвэр, дүрэм 6
const D = { status: 'Хэрэгжүүлж буй', owner: 'a@ach.edu.mn' };
T('done нотолгоогүй', !!g.decisionTransition_(D, 'done', owner, {}).error);
T('done хариуцагч', g.decisionTransition_(D, 'done', owner, { evidence: 'link' }).to === 'Хэрэгжсэн');
T('done өөр хүн', !!g.decisionTransition_(D, 'done', rev, { evidence: 'link' }).error);
T('close гишүүн биш', !!g.decisionTransition_({ status: 'Хэрэгжсэн' }, 'close', owner).error);
T('close ok', g.decisionTransition_({ status: 'Хэрэгжсэн' }, 'close', sec).to === 'Хаагдсан');
T('overdue', g.overdue_([{ status: 'Хэрэгжүүлж буй', due_date: '2026-12-01' }, { status: 'Хэрэгжсэн', due_date: '2026-12-01' }, { status: 'Хэрэгжүүлж буй', due_date: '2027-01-01' }], '2026-12-18').length === 1);
// Дугаарлалт
T('nextNo эхний', g.nextNo_('САН-2026-', [], 3) === 'САН-2026-001');
T('nextNo дараах', g.nextNo_('ШИЙ-НАС-2026-', ['ШИЙ-НАС-2026-02', 'ШИЙ-АНА-2026-07', 'ШИЙ-НАС-2025-09'], 2) === 'ШИЙ-НАС-2026-03');
T('addDays', g.addDays_('2026-12-18', 30) === '2027-01-17');
console.log(`logic: ${ok}/${ok + fail}`);
if (fail) process.exit(1);
