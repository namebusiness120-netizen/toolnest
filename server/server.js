'use strict';
/*
 * ToolNest backend
 *
 * Endpoints
 *   GET  /api/health          which system tools are installed
 *   POST /api/office-to-pdf   file (doc/docx/xls/xlsx/ppt/pptx/...)        -> PDF   (LibreOffice)
 *   POST /api/pdf-lock        file, password                               -> PDF   (qpdf)
 *   POST /api/pdf-unlock      file, password                               -> PDF   (qpdf)
 *   POST /api/compress-pdf    file, level = low|mid|high                   -> PDF   (Ghostscript)
 *   POST /api/pdf-enhance     file, mode = clean|ocr, dpi, color = keep|gray|bw, lang  -> PDF (poppler + ImageMagick + tesseract)
 *   POST /api/video-compress  file, quality = small|balanced|good, height  -> MP4   (ffmpeg)
 *   POST /api/gif             file, start, duration, fps, width            -> GIF   (ffmpeg)
 *   POST /api/shorten         JSON { url }                                 -> JSON  (SQLite)
 *   GET  /s/:code             redirect to the long URL
 *
 * Config (environment variables, all optional)
 *   PORT              default 3000
 *   ALLOWED_ORIGINS   comma separated list, e.g. https://mysite.netlify.app. Empty = allow all
 *   PUBLIC_URL        base URL for short links, e.g. https://api.mysite.com. Empty = taken from the request
 *   DATA_DIR          where the SQLite file lives. default ./data
 *   TRUST_PROXY       number of reverse proxies in front (default 1)
 *   OFFICE_CONCURRENCY / MEDIA_CONCURRENCY   parallel jobs (default 1 / 1)
 */

const express = require('express');
const cors = require('cors');
const multer = require('multer');
const rateLimit = require('express-rate-limit');
const crypto = require('crypto');
const fs = require('fs');
const fsp = fs.promises;
const os = require('os');
const path = require('path');
const { spawn, spawnSync } = require('child_process');

const PORT = parseInt(process.env.PORT, 10) || 3000;
const DATA_DIR = process.env.DATA_DIR || path.join(__dirname, 'data');
const INDEX_HTML = path.join(__dirname, '..', 'index.html');
const MB = 1024 * 1024;
const TMP_PREFIX = 'tn-';

/* ------------------------------------------------------------------ */
/* small helpers                                                       */
/* ------------------------------------------------------------------ */

class HttpError extends Error {
  constructor(status, message) { super(message); this.status = status; }
}

class Semaphore {
  constructor(n) { this.n = Math.max(1, n); this.q = []; }
  async run(fn) {
    if (this.n <= 0) await new Promise(r => this.q.push(r));
    else this.n--;
    try { return await fn(); }
    finally { const next = this.q.shift(); if (next) next(); else this.n++; }
  }
}
const officeQueue = new Semaphore(parseInt(process.env.OFFICE_CONCURRENCY, 10) || 1);
const mediaQueue = new Semaphore(parseInt(process.env.MEDIA_CONCURRENCY, 10) || 1);

/* which command line tools exist on this machine */
const TOOL_CHECKS = {
  soffice: ['soffice', ['--version']],
  qpdf: ['qpdf', ['--version']],
  gs: ['gs', ['--version']],
  ffmpeg: ['ffmpeg', ['-version']],
  pdftoppm: ['pdftoppm', ['-v']],
  convert: ['convert', ['-version']],
  tesseract: ['tesseract', ['--version']],
  pdfconv: [process.env.PYTHON_BIN || 'python3', ['-c', 'import pdfplumber, docx, openpyxl']]
};
function toolStatus() {
  const out = {};
  for (const [name, [cmd, args]] of Object.entries(TOOL_CHECKS)) {
    const r = spawnSync(cmd, args, { stdio: 'ignore', timeout: 15000 });
    out[name] = !r.error && (name !== 'pdfconv' || r.status === 0);
  }
  return out;
}
const toolOk = new Set();   // only successes are cached, so installing a tool later works without a restart
function needTool(name) {
  return (req, res, next) => {
    if (toolOk.has(name)) return next();
    const [cmd, args] = TOOL_CHECKS[name];
    const r = spawnSync(cmd, args, { stdio: 'ignore', timeout: 15000 });
    if (r.error || (name === 'pdfconv' && r.status !== 0)) return next(new HttpError(501, 'Is server par "' + name + '" install nahi hai. README me setup steps dekho.'));
    toolOk.add(name);
    next();
  };
}

/* Run a command (no shell, so file names and passwords can never be treated as commands). */
function run(cmd, args, { timeout = 120000, cwd, env } = {}) {
  return new Promise((resolve, reject) => {
    let stderr = '', timedOut = false;
    const p = spawn(cmd, args, { cwd, env: env || process.env, stdio: ['ignore', 'ignore', 'pipe'], detached: true });
    const killTree = () => { try { process.kill(-p.pid, 'SIGKILL'); } catch (e) { try { p.kill('SIGKILL'); } catch (e2) { /* gone */ } } };
    const timer = setTimeout(() => { timedOut = true; killTree(); }, timeout);
    p.stderr.on('data', d => { if (stderr.length < 20000) stderr += d.toString(); });
    p.on('error', e => {
      clearTimeout(timer);
      reject(e.code === 'ENOENT' ? new HttpError(501, '"' + cmd + '" server par install nahi hai.') : e);
    });
    p.on('close', code => {
      clearTimeout(timer);
      if (timedOut) return reject(new HttpError(504, 'Processing me bahut time lag gaya. Chhoti file try karo.'));
      resolve({ code, stderr });
    });
  });
}
function fail(cmd, r) {
  console.error('[' + cmd + '] exit ' + r.code + '\n' + r.stderr.slice(-1500));
  return new HttpError(422, 'File process nahi ho payi. File kharab ya support ke bahar ho sakti hai.');
}
const exists = p => fsp.access(p).then(() => true, () => false);

/* ------------------------------------------------------------------ */
/* per-request temp folder + upload handling                           */
/* ------------------------------------------------------------------ */

function newJob(req, res, next) {
  fsp.mkdtemp(path.join(os.tmpdir(), TMP_PREFIX)).then(dir => {
    req.jobDir = dir;
    let cleaned = false;
    const clean = () => { if (cleaned) return; cleaned = true; fsp.rm(dir, { recursive: true, force: true }).catch(() => {}); };
    res.on('close', clean);
    next();
  }, next);
}

function uploader(allowedExt, maxMB) {
  const storage = multer.diskStorage({
    destination: (req, file, cb) => cb(null, req.jobDir),
    filename: (req, file, cb) => cb(null, 'input' + path.extname(file.originalname).toLowerCase())
  });
  const m = multer({
    storage,
    limits: { fileSize: maxMB * MB, files: 1, fields: 10, fieldSize: 2048 },
    fileFilter: (req, file, cb) => {
      const ext = path.extname(file.originalname).toLowerCase();
      if (!allowedExt.includes(ext)) return cb(new HttpError(400, 'Ye file type allowed nahi hai (' + (ext || 'no extension') + '). Allowed: ' + allowedExt.join(', ')));
      cb(null, true);
    }
  });
  return (req, res, next) => m.single('file')(req, res, err => {
    if (err) return next(err);
    if (!req.file) return next(new HttpError(400, 'File nahi mili.'));
    next();
  });
}

function sendResult(res, file, type) {
  res.type(type);
  res.sendFile(file, err => {
    if (err && !res.headersSent) res.status(500).json({ error: 'Result bhej nahi paye.' });
  });
}

const wrap = fn => (req, res, next) => Promise.resolve(fn(req, res)).catch(next);
const clamp = (v, lo, hi, dflt) => { v = parseFloat(v); return Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : dflt; };
const hasControlChars = s => /[\u0000-\u001f\u007f]/.test(s);

/* ------------------------------------------------------------------ */
/* app                                                                 */
/* ------------------------------------------------------------------ */

const app = express();
app.disable('x-powered-by');
app.set('trust proxy', process.env.TRUST_PROXY === undefined ? 1 : (Number.isNaN(Number(process.env.TRUST_PROXY)) ? process.env.TRUST_PROXY : Number(process.env.TRUST_PROXY)));

const origins = (process.env.ALLOWED_ORIGINS || '').split(',').map(s => s.trim().replace(/\/$/, '')).filter(Boolean);
app.use(cors({ origin: origins.length ? origins : true, methods: ['GET', 'POST'], maxAge: 86400 }));
app.use((req, res, next) => {
  res.set({ 'X-Content-Type-Options': 'nosniff', 'Referrer-Policy': 'no-referrer', 'Cache-Control': 'no-store' });
  next();
});

const limiter = (windowMin, limit) => rateLimit({
  windowMs: windowMin * 60 * 1000, limit, standardHeaders: true, legacyHeaders: false,
  message: { error: 'Bahut zyada requests. Thodi der baad try karo.' }
});
const heavyLimit = limiter(15, 20);   // conversions: 20 per 15 min per IP
const lightLimit = limiter(15, 60);   // qpdf etc.

/* ---------- frontend (same origin) ---------- */
function serveIndex(req, res) {
  res.set('Cache-Control', 'no-cache');
  res.sendFile(INDEX_HTML, err => { if (err && !res.headersSent) res.status(404).send('index.html nahi mili. Repo ke root me index.html rakho.'); });
}
app.get(['/', '/index.html'], serveIndex);

/* ---------- health ---------- */
app.get('/api/health', (req, res) => res.json({ ok: true, tools: toolStatus() }));

/* ---------- Word / Excel / PowerPoint -> PDF ---------- */
const OFFICE_EXT = ['.doc', '.docx', '.odt', '.rtf', '.txt', '.xls', '.xlsx', '.ods', '.csv', '.ppt', '.pptx', '.odp'];
app.post('/api/office-to-pdf', heavyLimit, needTool('soffice'), newJob, uploader(OFFICE_EXT, 30), wrap(async (req, res) => {
  const dir = req.jobDir, input = req.file.path, profile = path.join(dir, 'lo-profile');
  await officeQueue.run(async () => {
    const r = await run('soffice', [
      '--headless', '--norestore', '--nolockcheck', '--nodefault', '--nofirststartwizard',
      '-env:UserInstallation=file://' + profile,
      '--convert-to', 'pdf', '--outdir', dir, input
    ], { timeout: 120000, cwd: dir, env: { ...process.env, HOME: dir } });
    const out = path.join(dir, 'input.pdf');
    if (r.code !== 0 || !(await exists(out))) throw fail('soffice', r);
  });
  sendResult(res, path.join(dir, 'input.pdf'), 'application/pdf');
}));

/* ---------- PDF -> Word / Excel (server/convert.py) ---------- */
const CONVERT = {
  word: ['docx', 'out.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'],
  excel: ['xlsx', 'out.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet']
};
for (const [kind, [mode, name, type]] of Object.entries(CONVERT)) {
  app.post('/api/pdf-to-' + kind, heavyLimit, needTool('pdfconv'), newJob, uploader(['.pdf'], 30), wrap(async (req, res) => {
    const out = path.join(req.jobDir, name);
    const args = [path.join(__dirname, 'convert.py'), mode, req.file.path, out];
    if (req.body.mode === 'pages') args.push('--per-page');
    await officeQueue.run(async () => {
      const r = await run(process.env.PYTHON_BIN || 'python3', args, { timeout: 180000, cwd: req.jobDir });
      if (r.code === 2) throw new HttpError(422, 'Is PDF me text nahi mila. Ye scanned lagti hai, pehle PDF Enhancer (OCR) use karo.');
      if (r.code === 3) throw new HttpError(413, 'PDF me 100 se zyada pages hain. Pehle split karo.');
      if (r.code !== 0 || !(await exists(out))) throw fail('convert.py', r);
    });
    sendResult(res, out, type);
  }));
}

/* ---------- PDF lock / unlock ---------- */
function readPassword(req, { required }) {
  const pw = typeof req.body.password === 'string' ? req.body.password : '';
  if (required && !pw) throw new HttpError(400, 'Password likho.');
  if (pw.length > 128) throw new HttpError(400, 'Password bahut lamba hai (max 128 characters).');
  if (hasControlChars(pw)) throw new HttpError(400, 'Password me invalid characters hain.');
  return pw;
}
app.post('/api/pdf-lock', lightLimit, needTool('qpdf'), newJob, uploader(['.pdf'], 50), wrap(async (req, res) => {
  const pw = readPassword(req, { required: true });
  const out = path.join(req.jobDir, 'locked.pdf');
  const r = await run('qpdf', ['--encrypt', pw, pw, '256', '--', req.file.path, out], { timeout: 60000, cwd: req.jobDir });
  // qpdf exit code 3 = finished with warnings, output is still written
  if (r.code !== 0 && r.code !== 3) {
    if (/password/i.test(r.stderr)) throw new HttpError(422, 'Ye PDF pehle se password protected hai. Pehle unlock karo.');
    throw fail('qpdf', r);
  }
  sendResult(res, out, 'application/pdf');
}));
app.post('/api/pdf-unlock', lightLimit, needTool('qpdf'), newJob, uploader(['.pdf'], 50), wrap(async (req, res) => {
  const pw = readPassword(req, { required: false });
  const out = path.join(req.jobDir, 'unlocked.pdf');
  const r = await run('qpdf', ['--password=' + pw, '--decrypt', req.file.path, out], { timeout: 60000, cwd: req.jobDir });
  if (r.code !== 0 && r.code !== 3) {
    if (/invalid password/i.test(r.stderr)) throw new HttpError(401, pw ? 'Password galat hai.' : 'Is PDF ko kholne ke liye password chahiye.');
    throw fail('qpdf', r);
  }
  sendResult(res, out, 'application/pdf');
}));

/* ---------- Compress PDF ---------- */
const GS_LEVELS = { low: '/screen', mid: '/ebook', high: '/printer' };
app.post('/api/compress-pdf', heavyLimit, needTool('gs'), newJob, uploader(['.pdf'], 50), wrap(async (req, res) => {
  const preset = GS_LEVELS[req.body.level] || GS_LEVELS.mid;
  const out = path.join(req.jobDir, 'compressed.pdf');
  await mediaQueue.run(async () => {
    const r = await run('gs', [
      '-sDEVICE=pdfwrite', '-dCompatibilityLevel=1.5', '-dPDFSETTINGS=' + preset,
      '-dNOPAUSE', '-dQUIET', '-dBATCH', '-dSAFER', '-dDetectDuplicateImages=true',
      '-sOutputFile=' + out, req.file.path
    ], { timeout: 180000, cwd: req.jobDir });
    if (r.code !== 0 || !(await exists(out))) throw fail('gs', r);
  });
  // if compression made it bigger, give the original back
  const [a, b] = await Promise.all([fsp.stat(req.file.path), fsp.stat(out)]);
  sendResult(res, b.size < a.size ? out : req.file.path, 'application/pdf');
}));

/* ---------- PDF Enhancer (scan cleanup + optional OCR) ---------- */
const { enhancePdf } = require('./enhance');
const needTools = names => (req, res, next) => {
  let i = 0;
  const step = e => { if (e) return next(e); if (i >= names.length) return next(); needTool(names[i++])(req, res, step); };
  step();
};
const needOcr = (req, res, next) => (req.body && req.body.mode === 'ocr' ? needTool('tesseract')(req, res, next) : next());
app.post('/api/pdf-enhance', heavyLimit, needTools(['pdftoppm', 'convert', 'qpdf']), newJob, uploader(['.pdf'], 30), needOcr, wrap(async (req, res) => {
  const b = req.body || {}, ocr = b.mode === 'ocr';
  const r = await mediaQueue.run(() => enhancePdf({
    input: req.file.path, workDir: req.jobDir, mode: ocr ? 'ocr' : 'clean', dpi: b.dpi, color: b.color, lang: b.lang,
    maxPages: Math.round(clamp(b.maxPages, 1, 40, 20)), run
  }).catch(e => { if (e.r) throw fail(e.tool || 'enhance', e.r); throw e; }));
  sendResult(res, r.out, 'application/pdf');
}));

/* ---------- Video compress ---------- */
const VIDEO_EXT = ['.mp4', '.mov', '.mkv', '.webm', '.avi', '.m4v', '.3gp', '.flv', '.wmv', '.mpg', '.mpeg'];
const CRF = { small: 30, balanced: 26, good: 22 };
app.post('/api/video-compress', heavyLimit, needTool('ffmpeg'), newJob, uploader(VIDEO_EXT, 200), wrap(async (req, res) => {
  const crf = CRF[req.body.quality] || CRF.balanced;
  const maxH = Math.round(clamp(req.body.height, 0, 2160, 0));       // 0 = keep original size
  const vf = maxH
    ? 'scale=-2:min(ih\\,' + maxH + '),scale=trunc(iw/2)*2:trunc(ih/2)*2'
    : 'scale=trunc(iw/2)*2:trunc(ih/2)*2';
  const out = path.join(req.jobDir, 'compressed.mp4');
  await mediaQueue.run(async () => {
    const r = await run('ffmpeg', [
      '-nostdin', '-y', '-i', req.file.path,
      '-map', '0:v:0', '-map', '0:a:0?', '-sn', '-dn',
      '-vf', vf, '-c:v', 'libx264', '-preset', 'veryfast', '-crf', String(crf), '-pix_fmt', 'yuv420p',
      '-c:a', 'aac', '-b:a', '128k', '-movflags', '+faststart', '-threads', '2', out
    ], { timeout: 600000, cwd: req.jobDir });
    if (r.code !== 0 || !(await exists(out))) throw fail('ffmpeg', r);
  });
  sendResult(res, out, 'video/mp4');
}));

/* ---------- GIF maker (video -> GIF) ---------- */
app.post('/api/gif', heavyLimit, needTool('ffmpeg'), newJob, uploader(VIDEO_EXT.concat(['.gif']), 100), wrap(async (req, res) => {
  const start = clamp(req.body.start, 0, 36000, 0);
  const dur = clamp(req.body.duration, 0.5, 20, 5);
  const fps = Math.round(clamp(req.body.fps, 4, 20, 10));
  const width = Math.round(clamp(req.body.width, 120, 800, 480));
  const out = path.join(req.jobDir, 'output.gif');
  const vf = 'fps=' + fps + ',scale=min(' + width + '\\,iw):-2:flags=lanczos,split[a][b];[a]palettegen=stats_mode=diff[p];[b][p]paletteuse=dither=bayer:bayer_scale=5';
  await mediaQueue.run(async () => {
    const r = await run('ffmpeg', [
      '-nostdin', '-y', '-ss', String(start), '-t', String(dur), '-i', req.file.path,
      '-vf', vf, '-an', '-loop', '0', out
    ], { timeout: 300000, cwd: req.jobDir });
    if (r.code !== 0 || !(await exists(out))) throw fail('ffmpeg', r);
  });
  sendResult(res, out, 'image/gif');
}));

/* ---------- URL shortener ---------- */
fs.mkdirSync(DATA_DIR, { recursive: true });
const Database = require('better-sqlite3');
const db = new Database(path.join(DATA_DIR, 'toolnest.db'));
db.pragma('journal_mode = WAL');
db.exec(`
  CREATE TABLE IF NOT EXISTS links (
    code    TEXT PRIMARY KEY,
    url     TEXT NOT NULL,
    created INTEGER NOT NULL,
    hits    INTEGER NOT NULL DEFAULT 0
  );
  CREATE INDEX IF NOT EXISTS idx_links_url ON links(url);
`);
const qFindUrl = db.prepare('SELECT code FROM links WHERE url = ?');
const qFindCode = db.prepare('SELECT url FROM links WHERE code = ?');
const qInsert = db.prepare('INSERT INTO links (code, url, created) VALUES (?, ?, ?)');
const qHit = db.prepare('UPDATE links SET hits = hits + 1 WHERE code = ?');
const ALPHABET = '23456789abcdefghijkmnpqrstuvwxyzABCDEFGHJKLMNPQRSTUVWXYZ';
function makeCode(len = 7) {
  let s = '';
  for (const b of crypto.randomBytes(len)) s += ALPHABET[b % ALPHABET.length];
  return s;
}
function baseUrl(req) {
  const fixed = (process.env.PUBLIC_URL || '').replace(/\/+$/, '');
  return fixed || (req.protocol + '://' + req.get('host'));
}

app.post('/api/shorten', limiter(60, 30), express.json({ limit: '10kb' }), wrap(async (req, res) => {
  const raw = req.body && typeof req.body.url === 'string' ? req.body.url.trim() : '';
  if (!raw) throw new HttpError(400, 'URL likho.');
  if (raw.length > 2048) throw new HttpError(400, 'URL bahut lamba hai (max 2048 characters).');
  let u;
  try { u = new URL(/^[a-z][a-z0-9+.-]*:/i.test(raw) ? raw : 'https://' + raw); }
  catch (e) { throw new HttpError(400, 'Ye sahi URL nahi lag raha.'); }
  if (u.protocol !== 'http:' && u.protocol !== 'https:') throw new HttpError(400, 'Sirf http ya https links allowed hain.');
  if (!u.hostname.includes('.') && u.hostname !== 'localhost') throw new HttpError(400, 'Ye sahi URL nahi lag raha.');
  if (u.host === req.get('host')) throw new HttpError(400, 'Is site ke apne link ko short nahi kar sakte.');
  const url = u.href;

  let row = qFindUrl.get(url), code = row && row.code;
  if (!code) {
    for (let i = 0; i < 5 && !code; i++) {
      const c = makeCode();
      try { qInsert.run(c, url, Date.now()); code = c; }
      catch (e) { if (!/UNIQUE|PRIMARY/i.test(String(e.code || e.message))) throw e; }
    }
    if (!code) throw new HttpError(500, 'Short code nahi ban paya, dobara try karo.');
  }
  res.json({ code, url, short: baseUrl(req) + '/s/' + code });
}));

app.get('/s/:code', limiter(1, 120), (req, res) => {
  const code = req.params.code;
  const row = /^[0-9A-Za-z]{4,16}$/.test(code) ? qFindCode.get(code) : null;
  if (!row) {
    return res.status(404).type('html').send('<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Link nahi mila</title><body style="font-family:system-ui;text-align:center;padding:60px 20px"><h2>Ye short link nahi mila</h2><p>Link galat hai ya hata diya gaya hai.</p>');
  }
  qHit.run(code);
  res.set('Cache-Control', 'no-store');
  res.redirect(302, row.url);
});

/* ------------------------------------------------------------------ */
/* errors                                                              */
/* ------------------------------------------------------------------ */

app.use('/api', (req, res) => res.status(404).json({ error: 'Ye endpoint nahi hai.' }));

// eslint-disable-next-line no-unused-vars
app.use((err, req, res, next) => {
  let status = err.status || 500, msg = err.message;
  if (err instanceof multer.MulterError) {
    status = err.code === 'LIMIT_FILE_SIZE' ? 413 : 400;
    msg = err.code === 'LIMIT_FILE_SIZE' ? 'File bahut badi hai. Is tool ki size limit cross ho gayi.' : 'Upload me problem aayi (' + err.code + ').';
  } else if (err.type === 'entity.parse.failed') { status = 400; msg = 'Request sahi format me nahi hai.'; }
  else if (err.type === 'entity.too.large') { status = 413; msg = 'Request bahut badi hai.'; }
  else if (!(err instanceof HttpError)) { console.error(err); status = 500; msg = 'Server me kuch gadbad ho gayi.'; }
  if (res.headersSent) return res.destroy();
  res.status(status).json({ error: msg });
});

/* ------------------------------------------------------------------ */
/* housekeeping + start                                                */
/* ------------------------------------------------------------------ */

async function sweepTmp() {
  try {
    const now = Date.now();
    for (const name of await fsp.readdir(os.tmpdir())) {
      if (!name.startsWith(TMP_PREFIX)) continue;
      const p = path.join(os.tmpdir(), name);
      const st = await fsp.stat(p).catch(() => null);
      if (st && now - st.mtimeMs > 30 * 60 * 1000) await fsp.rm(p, { recursive: true, force: true }).catch(() => {});
    }
  } catch (e) { /* ignore */ }
}
sweepTmp();
setInterval(sweepTmp, 15 * 60 * 1000).unref();

const server = app.listen(PORT, () => {
  const t = toolStatus();
  console.log('ToolNest server: http://localhost:' + PORT);
  console.log('Tools installed:', Object.entries(t).map(([k, v]) => k + (v ? ' yes' : ' MISSING')).join(', '));
});
server.requestTimeout = 15 * 60 * 1000;
server.headersTimeout = 60 * 1000;
for (const sig of ['SIGINT', 'SIGTERM']) process.on(sig, () => { server.close(() => process.exit(0)); setTimeout(() => process.exit(0), 5000).unref(); });
