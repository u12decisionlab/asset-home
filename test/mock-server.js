// Code.gs を Google のサービスを模したスタブ上で実行し、docs/ を配信するテスト用サーバー
const http = require('http'), fs = require('fs'), path = require('path'), vm = require('vm'), crypto = require('crypto');
const ROOT = process.env.ROOT || path.join(__dirname, '..');
const PORT = Number(process.env.PORT || 8787);
let MODE = 'normal'; // normal | down404 | cors-off

// ---- スプレッドシートのスタブ ----
function makeSheet(name) {
  const data = []; // 2次元配列
  const fmt = {};
  const sh = {
    name, data,
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => data.reduce((m, r) => Math.max(m, r.length), 0),
    setFrozenRows() {},
    getDataRange: () => ({ getValues: () => data.map(r => r.slice()) }),
    appendRow: row => { data.push(row.slice()); },
    deleteRows: (start, n) => { data.splice(start - 1, n); },
    getRange: (r, c, nr = 1, nc = 1) => ({
      setValues(vals) { for (let i = 0; i < nr; i++) { data[r - 1 + i] = data[r - 1 + i] || []; for (let j = 0; j < nc; j++) data[r - 1 + i][c - 1 + j] = coerce(vals[i][j], fmt[c + j]); } return this; },
      clearContent() { for (let i = 0; i < nr; i++) if (data[r - 1 + i]) for (let j = 0; j < nc; j++) data[r - 1 + i][c - 1 + j] = ''; return this; },
      setNumberFormat(f) { for (let j = 0; j < nc; j++) fmt[c + j] = f; return this; },
      setFontWeight() { return this; },
      getValues() { const o = []; for (let i = 0; i < nr; i++){ const row = []; for (let j = 0; j < nc; j++) row.push((data[r-1+i]||[])[c-1+j] ?? ''); o.push(row); } return o; },
    }),
  };
  return sh;
}
// Sheetsの自動変換を簡易再現：テキスト書式でなければ "YYYY-MM" 等は日付に、数値文字列は数値に
function coerce(v, f) {
  if (f === '@') return typeof v === 'number' ? String(v) : v;
  if (typeof v === 'string' && /^\d{4}-\d{2}(-\d{2})?$/.test(v)) return new Date(v.length === 7 ? v + '-01T00:00:00+09:00' : v + 'T00:00:00+09:00');
  if (typeof v === 'string' && v !== '' && !isNaN(Number(v))) return Number(v);
  return v;
}
const sheets = [makeSheet('シート1')];
const ss = {
  setSpreadsheetTimeZone() {},
  getSheetByName: n => sheets.find(s => s.name === n) || null,
  insertSheet: n => { const s = makeSheet(n); sheets.push(s); return s; },
  getSheets: () => sheets,
  deleteSheet: s => sheets.splice(sheets.indexOf(s), 1),
};
const props = {}, cache = {};
const logs = [];
const ctx = {
  SpreadsheetApp: { getActiveSpreadsheet: () => ss, openById: () => ss },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] ?? null, setProperty: (k, v) => { props[k] = String(v); }, deleteProperty: k => { delete props[k]; } }) },
  CacheService: { getScriptCache: () => ({ get: k => cache[k] ?? null, put: (k, v) => { cache[k] = v; } }) },
  LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
  Utilities: {
    getUuid: () => crypto.randomUUID(),
    formatDate: (d, tz, f) => { const j = new Date(d.getTime() + 9 * 3600e3); const y = j.getUTCFullYear(), m = String(j.getUTCMonth() + 1).padStart(2, '0'), dd = String(j.getUTCDate()).padStart(2, '0'); return f.replace('yyyy', y).replace('MM', m).replace('dd', dd); },
  },
  ContentService: { MimeType: { JSON: 'json' }, createTextOutput: t => ({ text: t, setMimeType() { return this; } }) },
  Logger: { log: m => logs.push(m) },
  console,
};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'gas', 'Code.gs'), 'utf8'), ctx);
ctx.setup();
const KEY = props.ACCESS_KEY;
fs.writeFileSync(path.join(__dirname, '.testkey'), KEY);

const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.webmanifest': 'application/manifest+json', '.png': 'image/png' };
http.createServer((req, res) => {
  const u = new URL(req.url, 'http://x');
  if (u.pathname === '/__mode') { MODE = u.searchParams.get('m'); res.end(MODE); return; }
  if (u.pathname === '/__dump') { res.setHeader('content-type', 'application/json'); res.end(JSON.stringify({ sheets: sheets.map(s => ({ name: s.name, data: s.data })), props })); return; }
  if (u.pathname === '/exec') {
    if (MODE === 'down404') { res.writeHead(404, { 'content-type': 'text/html' }); res.end('<h1>リクエストされたファイルは存在しません</h1>'); return; }
    const cors = MODE === 'cors-off' ? {} : { 'access-control-allow-origin': '*' };
    if (req.method === 'GET') { const out = ctx.doGet({ parameter: Object.fromEntries(u.searchParams) }); res.writeHead(200, { ...cors, 'content-type': 'application/json' }); res.end(out.text); return; }
    let body = ''; req.on('data', c => body += c); req.on('end', () => {
      const out = ctx.doPost({ postData: { contents: body } });
      res.writeHead(200, { ...cors, 'content-type': 'application/json' }); res.end(out.text);
    });
    return;
  }
  let p = path.join(ROOT, u.pathname === '/' ? 'index.html' : u.pathname);
  if (u.pathname === '/config.js') { res.setHeader('content-type', 'text/javascript'); res.end(`window.ASSET_CONFIG={api:'http://127.0.0.1:${PORT}/exec'};`); return; }
  if (!p.startsWith(ROOT) || !fs.existsSync(p)) { res.writeHead(404); res.end('nf'); return; }
  res.setHeader('content-type', types[path.extname(p)] || 'application/octet-stream');
  if (p.endsWith('.html')) { res.end(fs.readFileSync(p, 'utf8').replace(/https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec/, `http://127.0.0.1:${PORT}/exec`)); return; }
  fs.createReadStream(p).pipe(res);
}).listen(PORT, () => console.log('mock on', PORT));
