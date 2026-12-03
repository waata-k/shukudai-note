// Local stand-in for Google: runs apps-script/Code.gs against an in-memory spreadsheet,
// serves the app at http://localhost:8790/ and the "web app" at http://localhost:8790/exec.
//   node tools/mock-server.mjs [port]
// The teacher key is printed on start. Data lives in memory (and tools/.mock-db.json between runs).
import http from 'http'; import fs from 'fs'; import path from 'path'; import vm from 'vm'; import crypto from 'crypto';
import { fileURLToPath } from 'url';
const ROOT = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
const PORT = +(process.argv[2] || 8790);
const DB = path.join(ROOT, 'tools', '.mock-db.json');

const saved = fs.existsSync(DB) ? JSON.parse(fs.readFileSync(DB, 'utf8')) : { sheets: {}, props: {} };
const sheets = new Map(Object.entries(saved.sheets).map(([n, rows]) => [n, makeSheet(n, rows)]));
const props = saved.props;
const persist = () => fs.writeFileSync(DB, JSON.stringify({ sheets: Object.fromEntries([...sheets].map(([n, s]) => [n, s.rows])), props }));

function makeSheet(name, rows = []) {
  const sh = { name, rows, frozen: 0 };
  const width = () => Math.max(0, ...sh.rows.map(r => r.length));
  const trim = () => { while (sh.rows.length && sh.rows[sh.rows.length - 1].every(v => v === '')) sh.rows.pop(); };
  sh.getLastRow = () => { trim(); return sh.rows.length; };
  sh.getLastColumn = () => { let w = 0; for (const r of sh.rows) for (let i = r.length - 1; i >= 0; i--) if (r[i] !== '') { w = Math.max(w, i + 1); break; } return w; };
  sh.getMaxRows = () => Math.max(1000, sh.rows.length);
  sh.setFrozenRows = n => { sh.frozen = n; };
  sh.deleteRow = r => { sh.rows.splice(r - 1, 1); };
  sh.getRange = (r, c, nr = 1, nc = 1) => {
    const range = {
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => ((sh.rows[r - 1 + i] || [])[c - 1 + j] ?? ''))),
      setValues: vals => {
        if (vals.length !== nr || vals.some(v => v.length !== nc)) throw new Error(`setValues size mismatch ${vals.length}x${vals[0] && vals[0].length} vs ${nr}x${nc}`);
        vals.forEach((row, i) => { const R = sh.rows[r - 1 + i] || (sh.rows[r - 1 + i] = []); row.forEach((v, j) => { while (R.length < c - 1 + j) R.push(''); R[c - 1 + j] = v; }); });
        for (let i = 0; i < sh.rows.length; i++) if (!sh.rows[i]) sh.rows[i] = [];
        return range;
      },
      clearContent: () => { for (let i = 0; i < nr; i++) { const R = sh.rows[r - 1 + i]; if (R) for (let j = 0; j < nc; j++) if (c - 1 + j < R.length) R[c - 1 + j] = ''; } trim(); return range; },
      setFontWeight: () => range, setNumberFormat: () => range
    };
    return range;
  };
  return sh;
}
const ss = { getSheetByName: n => sheets.get(n) || null, insertSheet: n => { const s = makeSheet(n); sheets.set(n, s); return s; } };
const ctx = vm.createContext({
  SpreadsheetApp: { getActive: () => ss, getUi: () => { throw new Error('no ui'); } },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => { props[k] = v; } }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Utilities: { getUuid: () => crypto.randomUUID(), formatDate: (d) => d.toISOString().slice(0, 10) },
  Session: { getScriptTimeZone: () => 'Asia/Tokyo' },
  ContentService: { createTextOutput: s => ({ s, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
  Logger: { log: (...a) => console.log('[Logger]', ...a) },
  console
});
vm.runInContext(fs.readFileSync(path.join(ROOT, 'apps-script', 'Code.gs'), 'utf8'), ctx);
if (!props.TEACHER_KEY) { vm.runInContext('setup()', ctx); persist(); }
console.log('teacher key:', props.TEACHER_KEY);

const delay = +(process.env.DELAY || 0);
http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  if (url.pathname === '/exec') {
    if (process.env.DOWN) { res.writeHead(503); res.end(); return; }
    let body = '';
    req.on('data', c => { body += c; });
    req.on('end', () => setTimeout(() => {
      const out = req.method === 'POST' ? ctx.doPost({ postData: { contents: body } }) : ctx.doGet({});
      persist();
      res.writeHead(200, { 'Content-Type': 'application/json', 'Access-Control-Allow-Origin': '*' });
      res.end(out.s);
    }, delay));
    return;
  }
  if (url.pathname === '/__db') { res.writeHead(200, { 'Content-Type': 'application/json' }); res.end(JSON.stringify(Object.fromEntries([...sheets].map(([n, s]) => [n, s.rows])))); return; }
  const file = path.join(ROOT, url.pathname === '/' ? 'index.html' : url.pathname.replace(/^\/+/, ''));
  if (!file.startsWith(ROOT) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); res.end('not found'); return; }
  res.writeHead(200, { 'Content-Type': file.endsWith('.html') ? 'text/html; charset=utf-8' : 'text/plain; charset=utf-8' });
  fs.createReadStream(file).pipe(res);
}).listen(PORT, () => console.log(`app: http://localhost:${PORT}/   web app: http://localhost:${PORT}/exec`));
