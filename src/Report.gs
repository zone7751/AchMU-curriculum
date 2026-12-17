/* ---------- Дашбоард, PDF ---------- */
function api_dashboard() {
  const me = currentUser_(), plans = plans_(me), codes = new Set(plans.map(p => p.code)), st = settings_();
  const rows = {};
  read_('curriculum_course').rows.forEach(r => {
    const c = s_(r.curriculum_code); if (!codes.has(c)) return;
    (rows[c] = rows[c] || []).push([s_(r.course_code), s_(r.name_mn), n_(r.semester), s_(r.course_type), s_(r.course_group), s_(r.dept_code),
      n_(r.lecture_h), n_(r.seminar_h), n_(r.practice_h), n_(r.self_study_h), credit_(r, st), s_(r.name_en), s_(r.credit_rule)]);
  });
  const coh = {}; read_('cohort').rows.forEach(r => { const c = s_(r.curriculum_code); coh[c] = (coh[c] || 0) + 1; });
  const chk = {};
  read_('check_result').rows.forEach(r => {
    if (s_(r.accepted_note)) return;
    const c = s_(r.record).split(' / ')[0]; if (!codes.has(c)) return;
    chk[c] = chk[c] || { E: 0, W: 0, I: 0 }; chk[c][{ 'Алдаа': 'E', 'Анхааруулга': 'W', 'Мэдээлэл': 'I' }[s_(r.severity)] || 'I']++;
  });
  return { plans, rows, cohorts: coh, checks: chk, depts: read_('department').rows.map(d => ({ code: s_(d.dept_code), mn: s_(d.name_mn), en: s_(d.name_en) })) };
}

/** PDF гаргах. kind: plan | matrix | dept; lang: mn | en | bi. Drive-ийн "PDF" хавтаст хадгална. */
function api_pdf(code, kind, lang) {
  const me = currentUser_();
  const p = api_plan(code), plan = p.plan, rows = p.rows;
  const errs = planErrors_(code), draft = plan.status !== 'Батлагдсан' || errs.length > 0;
  const prog = read_('program').rows.find(o => s_(o.program_index) === plan.program_index) || {};
  const cur = read_('curriculum').rows.find(o => s_(o.curriculum_code) === code) || {};
  const depts = {}; read_('department').rows.forEach(d => depts[s_(d.dept_code)] = d);
  const i18n = {}; read_('i18n').rows.forEach(o => i18n[s_(o.key)] = { mn: s_(o.mn), en: s_(o.en) });
  const showPre = s_(settings_().show_prerequisites) === 'тийм';
  const pre = {}; if (showPre) read_('course').rows.forEach(o => pre[s_(o.course_code)] = s_(o.prereq_codes));
  const html = pdfHtml_({ kind, lang, plan, rows, prog, cur, depts, i18n, draft, pre, showPre });
  const name = `${code}_${plan.abbr}_v${plan.version || 1}_${kind}_${lang.toUpperCase()}${draft ? '_DRAFT' : ''}.pdf`;
  const blob = Utilities.newBlob(html, 'text/html', name.replace('.pdf', '.html')).getAs('application/pdf').setName(name);
  const file = DriveApp.getFileById(ss_().getId()), parent = file.getParents().hasNext() ? file.getParents().next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName('PDF'), folder = it.hasNext() ? it.next() : parent.createFolder('PDF');
  const f = folder.createFile(blob);
  log_('pdf', code, kind, '', name, me.email); flushLog_();
  return { url: f.getUrl(), name, draft, errors: errs.length };
}

function pdfHtml_(o) {
  const L = o.lang, esc = v => String(v === null || v === undefined ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const T = (mn, en) => L === 'en' ? en : L === 'bi' ? `${mn}<br><span class="en">${en}</span>` : mn;
  const tr = (key, mn) => { const v = o.i18n[key] || { mn, en: mn }; return T(v.mn || mn, v.en || mn); };
  const val = (mn, en) => L === 'en' ? esc(en || ('[MN] ' + mn)) : L === 'bi' ? `${esc(mn)}<br><span class="en">${esc(en || '')}</span>` : esc(mn);
  const typeKey = { 'Заавал': 'type.required', 'Сонгон': 'type.elective' }, grpKey = { 'Ерөнхий суурь': 'group.general', 'Мэргэжлийн суурь': 'group.foundation', 'Мэргэшүүлэх': 'group.specialization' };
  const p = o.plan, r2 = x => Math.round(x * 100) / 100;
  const css = `<style>@page{size:A4 ${o.kind === 'dept' ? 'portrait' : 'landscape'};margin:12mm}
    body{font-family:'Noto Sans',Arial,sans-serif;font-size:9pt;color:#111}
    h1{font-size:13pt;text-align:center;margin:4px 0}h2{font-size:10.5pt;margin:10px 0 4px}
    table{border-collapse:collapse;width:100%;margin-bottom:6px}th,td{border:1px solid #555;padding:2px 4px;vertical-align:top}
    th{background:#e8eef5;font-weight:bold}td.n{text-align:right}.en{color:#666;font-size:8pt}
    .wm{position:fixed;top:40%;left:15%;font-size:72pt;color:rgba(200,0,0,.15);transform:rotate(-25deg)}
    .head td{border:none}.sum td{font-weight:bold;background:#f4f4f4}.foot{font-size:8pt;color:#555;margin-top:8px}</style>`;
  let h = `<html><head><meta charset="utf-8">${css}</head><body>` + (o.draft ? '<div class="wm">НООРОГ / DRAFT</div>' : '');
  h += `<table class="head"><tr><td style="width:60%"><b>${T('"АЧ" АНАГААХ УХААНЫ ИХ СУРГУУЛЬ', '"ACH" MEDICAL UNIVERSITY')}</b></td>
    <td style="text-align:right">${T('БАТЛАВ', 'APPROVED')}<br>${T('Ректор', 'Rector')} ______________<br>
    ${T('Тушаал', 'Order')} № ${esc(o.cur.decision_no || '____')} · ${esc(o.cur.approved_date || '____-__-__')}</td></tr></table>`;
  const title = { plan: ['СУРГАЛТЫН ТӨЛӨВЛӨГӨӨ', 'CURRICULUM'], matrix: ['СУРГАЛТЫН ТӨЛӨВЛӨГӨӨНИЙ ТОЙМ', 'CURRICULUM OVERVIEW'], dept: ['ТЭНХИМИЙН ХИЧЭЭЛИЙН ЖАГСААЛТ', 'COURSES BY DEPARTMENT'] }[o.kind];
  h += `<h1>${T(title[0], title[1])}</h1>`;
  if (o.draft) h += `<p style="text-align:center;color:#c62828;font-weight:bold">НООРОГ / DRAFT</p>`;
  h += `<table><tr><th>${T('Индекс', 'Index')}</th><td>${esc(p.program_index)}</td><th>${T('Мэргэжил', 'Profession')}</th><td>${val(o.prog.profession_mn, o.prog.profession_en)}</td>
    <th>${T('Зэрэг', 'Degree')}</th><td>${val(o.prog.degree_mn, o.prog.degree_en)}</td></tr>
    <tr><th>${T('Суралцах хугацаа', 'Duration')}</th><td>${esc(o.prog.duration_years)} ${T('жил', 'years')}</td><th>${T('Хэлбэр', 'Mode')}</th><td>${val(o.cur.study_form_mn || '', o.cur.study_form_en || '')}</td>
    <th>${T('Мөрдөж эхлэх он, хувилбар', 'Effective year, version')}</th><td>${esc(p.year)} · v${esc(p.version || 1)}</td></tr></table>`;
  const cr = x => o.rows.filter(x).reduce((a, r) => a + r.credit, 0);
  if (o.kind === 'plan') {
    const sems = [...new Set(o.rows.map(r => Number(r.semester)))].sort((a, b) => a - b);
    sems.forEach(s => {
      const list = o.rows.filter(r => Number(r.semester) === s);
      h += `<h2>${s}-${T('р улирал', ' semester')}</h2><table><tr><th>№</th><th>${T('Код', 'Code')}</th><th>${T('Хичээлийн нэр', 'Course title')}</th>
        <th>${tr('hours.lecture', 'Лекц')}</th><th>${tr('hours.seminar', 'Семинар')}</th><th>${tr('hours.practice', 'Практик')}</th><th>${tr('hours.self', 'Бие даалт')}</th>
        <th>${tr('hours.total', 'Нийт цаг')}</th><th>${tr('unit.credit', 'БЦ')}</th><th>${T('Төрөл', 'Type')}</th><th>${T('Тэнхим', 'Dept')}</th>${o.showPre ? `<th>${T('Өмнөх холбоо', 'Prerequisites')}</th>` : ''}</tr>`;
      list.forEach((r, i) => h += `<tr><td class="n">${i + 1}</td><td>${esc(r.course_code)}</td><td>${val(r.name_mn, r.name_en)}</td><td class="n">${r.lecture_h}</td><td class="n">${r.seminar_h}</td>
        <td class="n">${r.practice_h}</td><td class="n">${r.self_study_h}</td><td class="n">${r.total_h}</td><td class="n">${r.credit}</td>
        <td>${tr(typeKey[r.course_type] || '', r.course_type)}</td><td>${esc(r.dept_code)}</td>${o.showPre ? `<td>${esc(o.pre[r.course_code] || '')}</td>` : ''}</tr>`);
      const comp = list.filter(r => r.course_type === 'Заавал');
      h += `<tr class="sum"><td colspan="3">${T('Улирлын дүн (заавал)', 'Semester total (compulsory)')}</td>${['lecture_h', 'seminar_h', 'practice_h', 'self_study_h', 'total_h', 'credit'].map(f => `<td class="n">${r2(comp.reduce((a, r) => a + Number(r[f]), 0))}</td>`).join('')}<td colspan="${o.showPre ? 3 : 2}"></td></tr></table>`;
    });
  }
  if (o.kind === 'plan' || o.kind === 'matrix') {
    if (o.kind === 'matrix') {
      const sems = [...new Set(o.rows.map(r => Number(r.semester)))].sort((a, b) => a - b);
      h += `<table><tr><th>${T('Бүлэг', 'Group')}</th>${sems.map(s => `<th>${s}</th>`).join('')}</tr>`;
      Object.keys(grpKey).forEach(g => {
        h += `<tr><th>${tr(grpKey[g], g)}</th>` + sems.map(s => `<td>${o.rows.filter(r => r.course_group === g && Number(r.semester) === s).map(r => `${esc(r.course_code)} (${r.credit}${r.course_type === 'Сонгон' ? '*' : ''})`).join('<br>')}</td>`).join('') + '</tr>';
      });
      h += `<tr class="sum"><td>${tr('unit.credit', 'БЦ')}</td>${sems.map(s => `<td class="n">${r2(cr(r => Number(r.semester) === s && r.course_type === 'Заавал'))}</td>`).join('')}</tr></table><div class="foot">* ${tr('type.elective', 'Сонгон')}</div>`;
    }
    h += `<h2>${T('Нэгтгэл', 'Summary')}</h2><table><tr><th></th>${Object.keys(grpKey).map(g => `<th>${tr(grpKey[g], g)}</th>`).join('')}<th>${T('Нийт', 'Total')}</th></tr>`;
    ['Заавал', 'Сонгон'].forEach(t => h += `<tr><th>${tr(typeKey[t], t)}</th>${Object.keys(grpKey).map(g => `<td class="n">${r2(cr(r => r.course_type === t && r.course_group === g))}</td>`).join('')}<td class="n">${r2(cr(r => r.course_type === t))}</td></tr>`);
    h += `</table><table><tr><th>${T('Нийт БЦ (заавал + сонгох)', 'Total credits (compulsory + elective)')}</th><td class="n">${p.total}</td>
      <th>${T('Жишиг БЦ', 'Benchmark')}</th><td class="n">${p.bench === null ? '' : p.bench}</td><th>${T('Сонгох шаардлагатай БЦ', 'Required elective credits')}</th><td class="n">${p.reqEl}</td></tr></table>`;
  }
  if (o.kind === 'dept') {
    const by = {}; o.rows.forEach(r => (by[r.dept_code] = by[r.dept_code] || []).push(r));
    Object.keys(by).sort().forEach(d => {
      const dn = o.depts[d] || {};
      h += `<h2>${esc(d)} — ${val(dn.name_mn || '', dn.name_en || '')}</h2><table><tr><th>${T('Код', 'Code')}</th><th>${T('Хичээл', 'Course')}</th><th>${T('Улирал', 'Sem.')}</th><th>${T('Танхимын цаг', 'Contact h')}</th><th>${tr('unit.credit', 'БЦ')}</th></tr>`;
      by[d].forEach(r => h += `<tr><td>${esc(r.course_code)}</td><td>${val(r.name_mn, r.name_en)}</td><td class="n">${r.semester}</td><td class="n">${Number(r.lecture_h) + Number(r.seminar_h) + Number(r.practice_h)}</td><td class="n">${r.credit}</td></tr>`);
      h += `<tr class="sum"><td colspan="4">${T('Нийт', 'Total')}</td><td class="n">${r2(by[d].reduce((a, r) => a + r.credit, 0))}</td></tr></table>`;
    });
  }
  h += `<div class="foot">${T('Хувилбар', 'Version')} ${esc(p.version || 1)} · ${esc(p.status)}${o.cur.approved_date ? ' ' + esc(o.cur.approved_date) : ''} · ${T('Хэвлэсэн', 'Printed')} ${now_()}</div></body></html>`;
  return h;
}
