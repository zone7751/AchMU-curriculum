// Google Apps Script-ийн жижиг санах ойн загвар: Server.gs/Logic.gs/Pdf.gs-ийг Node дээр ажиллуулахад.
const fs = require('fs'), path = require('path'), vm = require('vm');
function makeSheet(name) {
  const sh = { name, data: [] };
  const width = () => Math.max(0, ...sh.data.map(r => r.length));
  sh.getLastRow = () => sh.data.length;
  sh.getLastColumn = () => width();
  sh.getMaxRows = () => Math.max(1000, sh.data.length);
  sh.appendRow = r => { sh.data.push(r.map(x => x === undefined ? '' : x)); };
  sh.setFrozenRows = () => {};
  sh.deleteRow = r => { sh.data.splice(r - 1, 1); };
  sh.getDataRange = () => ({ getValues: () => sh.data.map(r => { const c = r.slice(); while (c.length < width()) c.push(''); return c; }) });
  sh.getRange = (r, c, nr, nc) => ({
    setNumberFormat: () => {},
    getValues: () => { const out = []; for (let i = 0; i < (nr || 1); i++) { const row = sh.data[r - 1 + i] || []; out.push(Array.from({ length: nc || 1 }, (_, j) => row[c - 1 + j] === undefined ? '' : row[c - 1 + j])); } return out; },
    setValues: v => v.forEach((row, i) => { const t = sh.data[r - 1 + i] = sh.data[r - 1 + i] || []; row.forEach((x, j) => t[c - 1 + j] = x); }),
    setValue: x => { const t = sh.data[r - 1] = sh.data[r - 1] || []; t[c - 1] = x; }
  });
  return sh;
}
function makeSS(id) {
  const sheets = [makeSheet('Sheet1')];
  return { sheets, getId: () => id, getUrl: () => 'https://sheet/' + id, getSpreadsheetTimeZone: () => 'Asia/Ulaanbaatar',
    getSheetByName: n => sheets.find(s => s.name === n) || null, getSheets: () => sheets,
    insertSheet: n => { const s = makeSheet(n); sheets.push(s); return s; }, deleteSheet: s => sheets.splice(sheets.indexOf(s), 1) };
}
function load(opts) {
  opts = opts || {};
  const store = {}, props = {}, mails = [], user = { email: opts.owner || 'owner@ach.edu.mn' };
  const curr = makeSS('CURR');
  curr.insertSheet('program').data = [['program_index', 'abbr', 'profession_mn', 'profession_en'], ['091101', 'НАС', 'Нүүр ам', 'Dentistry']];
  curr.insertSheet('course').data = [['course_code', 'name_mn', 'name_en'], ['DNUR201', 'Сувилахуй', 'Nursing']];
  store.CURR = curr; props.CURRICULUM_SPREADSHEET_ID = 'CURR';
  let n = 0, clock = opts.today || '2026-12-18';
  const ctx = {
    console,
    SpreadsheetApp: { openById: id => { if (!store[id]) throw new Error('no ss ' + id); return store[id]; }, create: () => { const id = 'SS' + (++n); store[id] = makeSS(id); return store[id]; }, flush: () => {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) },
    Session: { getActiveUser: () => ({ getEmail: () => user.email }), getEffectiveUser: () => ({ getEmail: () => opts.owner || 'owner@ach.edu.mn' }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    CacheService: { getScriptCache: () => ({ get: () => null, put: () => {} }) },
    Utilities: { formatDate: (d, tz, f) => f === 'yyyy-MM-dd' ? clock : clock + ' 10:00:00' },
    MailApp: { sendEmail: (to, subj, body) => mails.push({ to, subj, body }) },
    ScriptApp: { getService: () => ({ getUrl: () => 'https://app' }) },
    HtmlService: {}, DriveApp: {}
  };
  vm.createContext(ctx);
  const src = path.join(__dirname, '../src');
  ['Logic.gs', 'Server.gs', 'Pdf.gs'].forEach(f => vm.runInContext(fs.readFileSync(path.join(src, f), 'utf8'), ctx, { filename: f }));
  // Хэрэглэгч солих: хүсэлт бүр шинэ ME_ (Apps Script-д дуудлага бүр шинэ орчин)
  ctx.as = email => { user.email = email; vm.runInContext('ME_ = null; SS_ = null;', ctx); return ctx; };
  ctx.setToday = d => { clock = d; };
  ctx.sheet = name => vm.runInContext(`read_('${name}')`, ctx);
  ctx.mails = mails; ctx.props = props;
  return ctx;
}
module.exports = { load };
