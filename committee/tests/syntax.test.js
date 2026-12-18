// committee/src доторх .gs болон Index.html-ийн JS синтакс шалгалт
const fs = require('fs'), path = require('path'), src = path.join(__dirname, '../src');
let bad = 0;
fs.readdirSync(src).forEach(f => {
  let code = null;
  if (f.endsWith('.gs')) code = fs.readFileSync(path.join(src, f), 'utf8');
  if (f.endsWith('.html')) { const s = fs.readFileSync(path.join(src, f), 'utf8'); code = s.slice(s.indexOf('<script>') + 8, s.lastIndexOf('</script>')); }
  if (code === null) return;
  try { new Function(code); console.log('OK  ', f); } catch (e) { bad++; console.log('FAIL', f, e.message); }
});
process.exit(bad ? 1 : 0);
