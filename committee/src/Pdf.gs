/**
 * PDF: хурлын тэмдэглэл (minutes), шийдвэр (decision). lang: mn | en.
 * Baazын Sheet-ийн хавтас доторх "PDF" хавтаст хадгална.
 */
function api_pdf(kind, no, lang) {
  lang = lang === 'en' ? 'en' : 'mn';
  const html = kind === 'minutes' ? minutesHtml_(no, lang) : decisionHtml_(no, lang);
  const name = `${no}_${kind}_${lang.toUpperCase()}${html.draft ? '_DRAFT' : ''}.pdf`;
  const blob = Utilities.newBlob(html.body, 'text/html', name + '.html').getAs('application/pdf').setName(name);
  const file = DriveApp.getFileById(ss_().getId()), parents = file.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName('PDF'), folder = it.hasNext() ? it.next() : parent.createFolder('PDF');
  const f = folder.createFile(blob);
  return withLock_(() => { log_('pdf', no, kind, '', name, ''); return { url: f.getUrl(), name, draft: html.draft }; });
}

function pdfFrame_(lang, title, inner, draft) {
  const T = (mn, en) => lang === 'en' ? en : mn;
  return `<html><head><meta charset="utf-8"><style>@page{size:A4;margin:18mm}
    body{font-family:'Noto Sans',Arial,sans-serif;font-size:10.5pt;color:#111}h1{font-size:14pt;text-align:center;margin:6px 0 12px}
    h2{font-size:11.5pt;margin:14px 0 4px}table{border-collapse:collapse;width:100%;margin:4px 0}th,td{border:1px solid #555;padding:3px 5px;vertical-align:top}
    th{background:#e8eef5;text-align:left}.head td{border:none;padding:0}.sig td{border:none;padding-top:28px}
    .wm{position:fixed;top:40%;left:15%;font-size:64pt;color:rgba(200,0,0,.15);transform:rotate(-25deg)}</style></head><body>
    ${draft ? '<div class="wm">НООРОГ / DRAFT</div>' : ''}
    <table class="head"><tr><td><b>${T('"АЧ" АНАГААХ УХААНЫ ИХ СУРГУУЛЬ', '"ACH" MEDICAL UNIVERSITY')}</b></td></tr></table>
    <h1>${title}</h1>${inner}</body></html>`;
}
function e_(v) { return String(v === null || v === undefined ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/\n/g, '<br>'); }
function comName_(c, lang) { return lang === 'en' ? (c.name_en || c.name_mn) : c.name_mn; }
function memberName_(members, email) { const m = members.find(x => x.email === email); return m && m.name ? m.name : email; }

function minutesHtml_(no, lang) {
  const T = (mn, en) => lang === 'en' ? en : mn;
  const d = api_meeting(no), m = d.m, members = read_('member'), draft = m.status !== M_STATUS.HELD;
  const pres = { 'Ирсэн': 'Present', 'Чөлөөтэй': 'Excused', 'Тасалсан': 'Absent' }, out = { 'Дэмжсэн': 'Supported', 'Татгалзсан': 'Rejected', 'Хойшлуулсан': 'Postponed', 'Буцаасан': 'Returned', 'Үндсэн хороонд шилжсэн': 'Referred to main committee' };
  const decs = read_('decision').filter(x => x.meeting_no === no);
  let h = `<table><tr><th>${T('Хороо', 'Committee')}</th><td>${e_(comName_(d.committee, lang))}</td><th>${T('Дугаар', 'No.')}</th><td>${e_(no)}</td></tr>
    <tr><th>${T('Огноо, цаг', 'Date, time')}</th><td>${e_(m.date)} ${e_(m.time)}</td><th>${T('Байршил', 'Place')}</th><td>${e_(m.place)}</td></tr></table>`;
  h += `<h2>${T('Ирц', 'Attendance')}: ${d.quorum.present}/${d.quorum.total} (${d.quorum.pct}%) — ${d.quorum.ok ? T('хурал хүчинтэй', 'quorum met') : T('ирц хүрэлцээгүй', 'no quorum')}</h2>
    <table><tr><th>№</th><th>${T('Гишүүн', 'Member')}</th><th>${T('Дүр', 'Role')}</th><th>${T('Ирц', 'Attendance')}</th></tr>
    ${d.members.map((x, i) => { const a = d.attendance.find(y => y.email === x.email); const p = a ? a.presence : ''; return `<tr><td>${i + 1}</td><td>${e_(x.name || x.email)}</td><td>${e_(x.role)}</td><td>${e_(lang === 'en' ? (pres[p] || p) : p)}</td></tr>`; }).join('')}</table>`;
  h += `<h2>${T('Хэлэлцсэн асуудал', 'Agenda')}</h2>`;
  d.items.forEach(it => {
    const p = d.proposals.find(x => x.proposal_no === it.proposal_no) || {}, dec = decs.find(x => x.proposal_no === it.proposal_no);
    h += `<table><tr><th style="width:28%">${it.order}. ${e_(p.proposal_no)}</th><td><b>${e_(p.title)}</b><br>${e_(p.type)}</td></tr>
      <tr><th>${T('Санал болгосон өөрчлөлт', 'Proposed change')}</th><td>${e_(p.proposed_change)}</td></tr>
      <tr><th>${T('Хянагчийн дүгнэлт', 'Reviewer opinion')}</th><td>${e_(p.review_note)}</td></tr>
      <tr><th>${T('Хэлэлцүүлэг', 'Discussion')}</th><td>${e_(it.summary)}</td></tr>
      <tr><th>${T('Санал хураалт', 'Vote')}</th><td>${T('Зөвшөөрсөн', 'For')} ${e_(it.vote_for || 0)} · ${T('Татгалзсан', 'Against')} ${e_(it.vote_against || 0)} · ${T('Түдгэлзсэн', 'Abstain')} ${e_(it.vote_abstain || 0)}</td></tr>
      <tr><th>${T('Үр дүн', 'Outcome')}</th><td><b>${e_(lang === 'en' ? (out[it.outcome] || it.outcome) : it.outcome)}</b>${dec ? ' · ' + T('Шийдвэр', 'Decision') + ' ' + e_(dec.decision_no) : ''}</td></tr></table>`;
  });
  if (m.minutes_note) h += `<h2>${T('Бусад', 'Other notes')}</h2><p>${e_(m.minutes_note)}</p>`;
  const chair = d.members.find(x => x.role === C_ROLES.CHAIR), sec = d.members.find(x => x.role === C_ROLES.SECRETARY);
  h += `<table class="sig"><tr><td>${T('Хорооны ахлагч', 'Chair')} ________________ ${e_(chair ? memberName_(members, chair.email) : '')}</td>
    <td>${T('Нарийн бичиг', 'Secretary')} ________________ ${e_(sec ? memberName_(members, sec.email) : '')}</td></tr></table>`;
  return { body: pdfFrame_(lang, T('ХУРЛЫН ТЭМДЭГЛЭЛ', 'MEETING MINUTES'), h, draft), draft };
}

function decisionHtml_(no, lang) {
  const T = (mn, en) => lang === 'en' ? en : mn;
  const d = read_('decision').find(x => x.decision_no === no);
  if (!d) throw new Error('Шийдвэр олдсонгүй.');
  const com = read_('committee').find(c => c.committee_id === d.committee_id) || {}, members = read_('member');
  const chair = activeMembers_(members, d.committee_id, d.date).find(x => x.role === C_ROLES.CHAIR);
  const text = lang === 'en' ? (d.text_en || '[MN] ' + d.text_mn) : d.text_mn;
  const h = `<table><tr><th>${T('Дугаар', 'No.')}</th><td>${e_(d.decision_no)}</td><th>${T('Огноо', 'Date')}</th><td>${e_(d.date)}</td></tr>
    <tr><th>${T('Хороо', 'Committee')}</th><td>${e_(comName_(com, lang))}</td><th>${T('Хурал', 'Meeting')}</th><td>${e_(d.meeting_no)}</td></tr>
    <tr><th>${T('Санал', 'Proposal')}</th><td colspan="3">${e_(d.proposal_no)}</td></tr></table>
    <h2>${T('Шийдвэрлэсэн нь', 'Resolved')}</h2><p>${e_(text)}</p>
    ${d.owner ? `<table><tr><th>${T('Хариуцагч', 'Responsible')}</th><td>${e_(memberName_(members, d.owner))}</td><th>${T('Хугацаа', 'Due')}</th><td>${e_(d.due_date)}</td></tr></table>` : ''}
    <table class="sig"><tr><td>${T('Хорооны ахлагч', 'Chair')} ________________ ${e_(chair ? memberName_(members, chair.email) : '')}</td></tr></table>`;
  return { body: pdfFrame_(lang, T('ХӨТӨЛБӨРИЙН ХОРООНЫ ШИЙДВЭР', 'CURRICULUM COMMITTEE DECISION'), h, false), draft: false };
}
