'use strict';

/**
 * VTU Result Automation — Web Server
 * Serves the UI and provides a REST API for:
 *  - Config management
 *  - Session/captcha flow
 *  - Result caching (configurable TTL)
 *  - Excel generation + download
 *  - Cache management
 *  - Log access
 */

const express   = require('express');
const multer    = require('multer');
const axios     = require('axios');
const https     = require('https');
const cheerio   = require('cheerio');
const ExcelJS   = require('exceljs');
const fs        = require('fs');
const path      = require('path');

// ── Runtime environment ────────────────────────────────────────────────────────
// When packaged with pkg, process.pkg is defined. Use the exe's directory for
// all user-editable files (configs, cache, logs, output) so they live next to
// the executable rather than inside the read-only snapshot.
const isPkg   = typeof process.pkg !== 'undefined';
const baseDir = isPkg ? path.dirname(process.execPath) : __dirname;

// ── CLI dispatch ──────────────────────────────────────────────────────────────
(function () {
  const cmd = (process.argv[2] || 'start').toLowerCase();
  if (cmd === 'config') {
    console.log("Please edit/view: ",path.join(baseDir, 'system.config.json'));
    process.exit(0);
  }
  if (cmd !== 'start') {
    console.error(`Unknown command: "${process.argv[2]}"`);
    console.error('Usage: vtu-result [start|config]');
    process.exit(1);
  }
})();

const app    = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 5 * 1024 * 1024 } });

// ── Config paths ──────────────────────────────────────────────────────────────
const CONFIG_PATH        = path.join(baseDir, 'config.json');
const SYSTEM_CONFIG_PATH = path.join(baseDir, 'system.config.json');

// On first run (especially as a packaged exe), create default config files
// next to the executable so the user can edit them.
if (!fs.existsSync(SYSTEM_CONFIG_PATH)) {
  fs.writeFileSync(SYSTEM_CONFIG_PATH, JSON.stringify({
    port: 4000,
    dirs: { output: 'output', logs: 'logs', cache: 'cache' },
    cache: { ttlHours: 22 },
    cleanup: { outputMaxAgeDays: 2, logsMaxAgeDays: 3 }
  }, null, 2), 'utf8');
}
if (!fs.existsSync(CONFIG_PATH)) {
  fs.writeFileSync(CONFIG_PATH, JSON.stringify({
    examPath: '', collegeName: '', batchName: '', examName: '', semLabel: ''
  }, null, 2), 'utf8');
}

function readSystemConfig() {
  try { return JSON.parse(fs.readFileSync(SYSTEM_CONFIG_PATH, 'utf8')); } catch { return {}; }
}

// ── Directories (from system config, with defaults) ────────────────────────
const _sysDirs   = (readSystemConfig().dirs || {});
const CACHE_DIR  = path.resolve(baseDir, _sysDirs.cache  || 'cache');
const LOG_DIR    = path.resolve(baseDir, _sysDirs.logs   || 'logs');
const OUT_DIR    = path.resolve(baseDir, _sysDirs.output || 'output');
const PUBLIC_DIR = path.join(__dirname, 'public'); // bundled inside the exe snapshot — do NOT mkdir

[CACHE_DIR, LOG_DIR, OUT_DIR].forEach(d => {
  if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true });
});

// ── Middleware ─────────────────────────────────────────────────────────────────
app.use(express.json({ limit: '2mb' }));
// express.static doesn't traverse pkg's snapshot filesystem, so serve
// index.html directly via fs.readFileSync which pkg does patch correctly.
app.get('/', (_req, res) => {
  try {
    const html = fs.readFileSync(path.join(PUBLIC_DIR, 'index.html'), 'utf8');
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    res.send(html);
  } catch (err) {
    res.status(500).send('Could not load UI: ' + err.message);
  }
});

// ── Logger ─────────────────────────────────────────────────────────────────────
function log(level, msg, data) {
  const now     = new Date();
  const dateStr = now.toISOString().slice(0, 10);
  const entry   = { t: now.toISOString(), level, msg, ...(data != null ? { data } : {}) };
  try {
    fs.appendFileSync(path.join(LOG_DIR, `${dateStr}.log`), JSON.stringify(entry) + '\n');
  } catch { /* non-fatal */ }
  const colors = { info: '\x1b[36m', warn: '\x1b[33m', error: '\x1b[31m', debug: '\x1b[90m' };
  const c = colors[level] || '';
  console.log(`${c}[${level.toUpperCase().padEnd(5)}]\x1b[0m ${msg}`, data != null ? data : '');
}

// ── Config ─────────────────────────────────────────────────────────────────────
function readConfig() {
  try { return JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8')); } catch { return {}; }
}
function writeConfig(cfg) {
  fs.writeFileSync(CONFIG_PATH, JSON.stringify(cfg, null, 2), 'utf8');
}

// ── Cache ──────────────────────────────────────────────────────────────────────
function getCacheTtlMs() {
  return (readSystemConfig().cache?.ttlHours || 24) * 60 * 60 * 1000;
}

// Cache filename: USN_EXAMCODE.json so results from different exams don't collide
function cacheKey(usn, examPath) {
  const safeExam = (examPath || 'default').replace(/[^a-zA-Z0-9]/g, '');
  return `${usn.toUpperCase()}_${safeExam}`;
}

function cacheGet(usn, examPath) {
  const fp = path.join(CACHE_DIR, `${cacheKey(usn, examPath)}.json`);
  if (!fs.existsSync(fp)) return null;
  try {
    const cached = JSON.parse(fs.readFileSync(fp, 'utf8'));
    if (Date.now() - new Date(cached.fetchedAt).getTime() < getCacheTtlMs()) {
      return cached.data;
    }
    fs.unlinkSync(fp); // expired
  } catch { /* corrupt */ }
  return null;
}

function cacheSet(usn, examPath, data) {
  const fp = path.join(CACHE_DIR, `${cacheKey(usn, examPath)}.json`);
  fs.writeFileSync(fp, JSON.stringify({ fetchedAt: new Date().toISOString(), data }, null, 2), 'utf8');
  log('debug', `Cached: ${usn} [${examPath}]`);
}

function cacheClearOne(usn) {
  // clear any exam variant for this USN
  const prefix = `${usn.toUpperCase()}_`;
  fs.readdirSync(CACHE_DIR)
    .filter(f => f.endsWith('.json') && f.toUpperCase().startsWith(prefix))
    .forEach(f => fs.unlinkSync(path.join(CACHE_DIR, f)));
}

function cacheClearAll() {
  fs.readdirSync(CACHE_DIR)
    .filter(f => f.endsWith('.json'))
    .forEach(f => fs.unlinkSync(path.join(CACHE_DIR, f)));
}

function cacheStatus() {
  const ttl = getCacheTtlMs();
  return fs.readdirSync(CACHE_DIR)
    .filter(f => f.endsWith('.json'))
    .map(f => {
      const basename = f.replace('.json', '');
      const idx      = basename.indexOf('_');
      const usn      = idx > 0 ? basename.slice(0, idx) : basename;
      const examCode = idx > 0 ? basename.slice(idx + 1) : '';
      const fp  = path.join(CACHE_DIR, f);
      try {
        const c       = JSON.parse(fs.readFileSync(fp, 'utf8'));
        const age     = Date.now() - new Date(c.fetchedAt).getTime();
        const expired = age >= ttl;
        const expiresInMin = expired ? 0 : Math.round((ttl - age) / 60000);
        return { usn, examCode, fetchedAt: c.fetchedAt, expired, expiresInMin };
      } catch {
        return { usn, examCode, corrupt: true };
      }
    })
    .sort((a, b) => a.usn.localeCompare(b.usn));
}

// ── VTU Scraper ────────────────────────────────────────────────────────────────
const BASE_URL = 'https://results.vtu.ac.in';

function createVtuClient(examPath) {
  const cookieJar = {};

  const client = axios.create({
    baseURL   : BASE_URL,
    httpsAgent: new https.Agent({ rejectUnauthorized: false }),
    headers   : {
      'User-Agent'        : 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36',
      'Accept-Language'   : 'en-US,en;q=0.9',
      'Referer'           : `${BASE_URL}/${examPath}/index.php`,
      'sec-ch-ua'         : '"Chromium";v="148", "Brave";v="148", "Not/A)Brand";v="99"',
      'sec-ch-ua-mobile'  : '?0',
      'sec-ch-ua-platform': '"Windows"'
    },
    withCredentials: true,
    maxRedirects   : 5,
    timeout        : 15000,
    ...(process.env.VTU_ALLOW_INSECURE_TLS === 'true'
      ? { httpsAgent: new https.Agent({ rejectUnauthorized: false }) }
      : {})
  });

  client.interceptors.response.use(res => {
    const raw = res.headers['set-cookie'];
    if (raw) {
      (Array.isArray(raw) ? raw : [raw]).forEach(entry => {
        const [kv] = entry.split(';');
        const idx  = kv.indexOf('=');
        if (idx > 0) cookieJar[kv.slice(0, idx).trim()] = kv.slice(idx + 1).trim();
      });
    }
    return res;
  });

  client.interceptors.request.use(cfg => {
    const cookie = Object.entries(cookieJar).map(([k, v]) => `${k}=${v}`).join('; ');
    if (cookie) cfg.headers['Cookie'] = cookie;
    return cfg;
  });

  return client;
}

async function fetchToken(client, examPath) {
  const { data: html } = await client.get(`/${examPath}/index.php`);
  const patterns = [
    /name=["']Token["'][^>]*value=["']([a-f0-9]{20,})["']/i,
    /value=["']([a-f0-9]{20,})["'][^>]*name=["']Token["']/i,
    /["']Token["']\s*[=:]\s*["']([a-f0-9]{20,})["']/i,
    /var\s+[Tt]oken\s*=\s*["']([a-f0-9]{20,})["']/,
    /[Tt]oken[=\s:]+([a-f0-9]{20,})/
  ];
  for (const p of patterns) {
    const m = html.match(p);
    if (m) return m[1];
  }
  throw new Error('Token not found. VTU portal may be down or the exam path is incorrect.');
}

async function fetchCaptchaBase64(client) {
  const t = `${Math.random().toFixed(8)} ${Math.floor(Date.now() / 1000)}`;
  const { data: imgBuf } = await client.get(
    `/captcha/vtu_captcha.php?_CAPTCHA&t=${encodeURIComponent(t)}`,
    {
      responseType: 'arraybuffer',
      headers: {
        'Accept'        : 'image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8',
        'Sec-Fetch-Dest': 'image',
        'Sec-Fetch-Mode': 'no-cors',
        'Sec-Fetch-Site': 'same-origin'
      }
    }
  );
  return `data:image/png;base64,${Buffer.from(imgBuf).toString('base64')}`;
}

async function submitCaptcha(client, examPath, usn, token, captchaCode) {
  const { data: html } = await client.post(
    `/${examPath}/resultpage.php`,
    

    new URLSearchParams({ Token: token, lns: usn, captchacode: captchaCode }).toString(),
    {
      headers: {
        'Content-Type'  : 'application/x-www-form-urlencoded',
        'Origin'        : BASE_URL,
        'Sec-Fetch-Dest': 'document',
        'Sec-Fetch-Mode': 'navigate',
        'Sec-Fetch-Site': 'same-origin'
      }
    }
  );
  return html;
}

function parseResult(html) {
  const $ = cheerio.load(html);

  let usn = '', name = '';

  // Older VTU pages used real <table> elements
  $('table tr').each((_, tr) => {
    const tds = $(tr).find('td');
    if (tds.length >= 2) {
      const label = $(tds[0]).text().trim();
      const value = $(tds[1]).text().replace(/^[\s:]+/, '').trim();
      if (/university\s*seat\s*number/i.test(label)) usn  = value;
      if (/student\s*name/i.test(label))              name = value;
    }
  });

  // Newer VTU pages use div-based tables for USN/Name too
  if (!usn || !name) {
    $('.divTableBody .divTableRow').each((_, row) => {
      const cells = $(row).find('.divTableCell');
      if (cells.length >= 2) {
        const label = $(cells.eq(0)).text().trim();
        const value = $(cells.eq(1)).text().replace(/^[\s:]+/, '').trim();
        if (/university\s*seat\s*number/i.test(label)) usn  = value.trim();
        if (/student\s*name/i.test(label))              name = value.trim();
      }
    });
  }

  const semText  = $('div b').filter((_, el) => /Semester\s*:/i.test($(el).text())).first().text();
  const semester = parseInt((semText.match(/\d+/) || [])[0]) || null;

  const subjects = [];
  $('.divTableBody .divTableRow').each((_, row) => {
    const cells = $(row).find('.divTableCell').map((_, td) => $(td).text().trim()).get();
    // Skip header rows, nav rows, and USN/Name rows (those only have 2 cells)
    if (cells.length < 5 || !cells[0] || /subject\s*code/i.test(cells[0]) || /->/.test(cells[0])) return;
    subjects.push({
      code    : cells[0],
      name    : cells[1],
      internal: isNaN(+cells[2]) ? cells[2] : +cells[2],
      external: isNaN(+cells[3]) ? cells[3] : +cells[3],
      total   : isNaN(+cells[4]) ? cells[4] : +cells[4],
      result  : cells[5],
      date    : cells[6]
    });
  });

  return { usn, name, semester, subjects };
}

// ── In-memory session ──────────────────────────────────────────────────────────
let session = {
  status    : 'idle',     // idle | running | captcha-wait | done | error
  usns      : [],
  examPath  : '',
  currentIdx: 0,
  results   : {},         // USN → parsed result
  skipped   : [],         // USNs with no result
  errors    : [],         // { usn, reason }
  pending   : null        // { usn, token, captchaImg, client } — awaiting captcha input
};

function sessionProgress() {
  const total   = session.usns.length;
  const done    = Object.keys(session.results).length + session.skipped.length + session.errors.length;
  return {
    total,
    done,
    remaining : total - done,
    currentIdx: session.currentIdx,
    usns      : session.usns,
    results   : Object.fromEntries(
      Object.entries(session.results).map(([u, r]) => [u, { name: r.name, subjects: r.subjects.length }])
    ),
    skipped   : session.skipped,
    errors    : session.errors
  };
}

// Retry wrapper — retries on network errors and HTTP 5xx, not on logical errors
async function withRetry(fn, maxAttempts = 3, baseDelay = 1500) {
  let lastErr;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      return await fn();
    } catch (err) {
      lastErr = err;
      const status = err.response?.status;
      const retryable = !status || status >= 500;
      if (!retryable || attempt === maxAttempts) throw err;
      const delay = baseDelay * attempt;
      log('warn', `VTU request failed (attempt ${attempt}/${maxAttempts}), retrying in ${delay}ms — ${err.message}`);
      await new Promise(resolve => setTimeout(resolve, delay));
    }
  }
  throw lastErr;
}

async function prepareCaptcha(usn) {
  log('info', `Preparing captcha for ${usn}`);
  const cfg      = readConfig();
  const examPath = session.examPath || cfg.examPath;
  if (!examPath) throw new Error('examPath not set. Configure it in Setup.');

  const client     = createVtuClient(examPath);
  const token      = await withRetry(() => fetchToken(client, examPath));
  const captchaImg = await withRetry(() => fetchCaptchaBase64(client));

  session.pending = { usn, token, captchaImg, client };
  session.status  = 'captcha-wait';
  log('debug', `Captcha ready for ${usn}`);
}

async function advanceSession() {
  while (session.currentIdx < session.usns.length) {
    const usn    = session.usns[session.currentIdx];
    const cached = cacheGet(usn, session.examPath);
    if (cached) {
      log('info', `Cache hit: ${usn} — ${cached.name}`);
      session.results[usn.toUpperCase()] = cached;
      session.currentIdx++;
      continue;
    }
    // Needs captcha
    await prepareCaptcha(usn);
    return;
  }
  // All done
  session.status  = 'done';
  session.pending = null;
  log('info', 'Session complete', {
    results: Object.keys(session.results).length,
    skipped: session.skipped.length,
    errors : session.errors.length
  });
}

// ── Startup Cleanup ──────────────────────────────────────────────────────────
function runCleanup() {
  const sys     = readSystemConfig();
  const cleanup = sys.cleanup || {};
  const now     = Date.now();

  // Delete output files older than outputMaxAgeDays (default 2)
  const outputMaxAgeMs = (cleanup.outputMaxAgeDays ?? 2) * 24 * 60 * 60 * 1000;
  try {
    fs.readdirSync(OUT_DIR).forEach(f => {
      const fp = path.join(OUT_DIR, f);
      try {
        if (fs.statSync(fp).isFile() && (now - fs.statSync(fp).mtimeMs) > outputMaxAgeMs) {
          fs.unlinkSync(fp);
          log('info', `Cleanup: removed old output file: ${f}`);
        }
      } catch { /* skip */ }
    });
  } catch { /* dir may not exist yet */ }

  // Delete log files older than logsMaxAgeDays (default 3)
  const logsMaxAgeMs = (cleanup.logsMaxAgeDays ?? 3) * 24 * 60 * 60 * 1000;
  try {
    fs.readdirSync(LOG_DIR).forEach(f => {
      const fp = path.join(LOG_DIR, f);
      try {
        if (fs.statSync(fp).isFile() && (now - fs.statSync(fp).mtimeMs) > logsMaxAgeMs) {
          fs.unlinkSync(fp);
          log('info', `Cleanup: removed old log file: ${f}`);
        }
      } catch { /* skip */ }
    });
  } catch { /* dir may not exist yet */ }

  // Delete expired cache entries
  const ttlMs = getCacheTtlMs();
  try {
    fs.readdirSync(CACHE_DIR).filter(f => f.endsWith('.json')).forEach(f => {
      const fp = path.join(CACHE_DIR, f);
      try {
        const cached = JSON.parse(fs.readFileSync(fp, 'utf8'));
        if (Date.now() - new Date(cached.fetchedAt).getTime() >= ttlMs) {
          fs.unlinkSync(fp);
          log('info', `Cleanup: removed expired cache: ${f}`);
        }
      } catch {
        fs.unlinkSync(fp);
        log('warn', `Cleanup: removed corrupt cache: ${f}`);
      }
    });
  } catch { /* dir may not exist yet */ }
}

// ── API Routes ─────────────────────────────────────────────────────────────────

// Config
app.get('/api/config', (_req, res) => res.json(readConfig()));

app.post('/api/config', (req, res) => {
  try {
    const current = readConfig();
    const updated = { ...current, ...req.body };
    delete updated.subjects;
    writeConfig(updated);
    log('info', 'Config saved');
    res.json({ ok: true, config: updated });
  } catch (err) {
    log('error', 'Config save failed', err.message);
    res.status(500).json({ error: err.message });
  }
});

// Upload CSV → USN list
app.post('/api/upload/csv', upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ error: 'No file uploaded' });
  const text = req.file.buffer.toString('utf8').replace(/^\uFEFF/, '');
  // Accept comma, newline, semicolon delimiters; each token must look like a USN
  const usns = [...new Set(text.split(/[\r\n,;]+/).map(s => s.trim().toUpperCase()).filter(s => /^[A-Z0-9]{7,15}$/.test(s)))];
  if (!usns.length) return res.status(400).json({ error: 'No valid USNs found in CSV' });
  log('info', `CSV parsed: ${usns.length} USNs`);
  res.json({ usns });
});

// Session start
app.post('/api/session/start', async (req, res) => {
  const { usns, examPath } = req.body;
  if (!Array.isArray(usns) || !usns.length) return res.status(400).json({ error: 'No USNs provided' });
  if (!examPath) return res.status(400).json({ error: 'examPath is required' });

  const deduped = [...new Set(usns.map(u => String(u).trim().toUpperCase()).filter(u => /^[A-Z0-9]{7,15}$/.test(u)))];
  if (!deduped.length) return res.status(400).json({ error: 'No valid USNs found (expected 7–15 letters or digits).' });

  session = {
    status    : 'running',
    usns      : deduped,
    examPath  : examPath.trim(),
    currentIdx: 0,
    results   : {},
    skipped   : [],
    errors    : [],
    pending   : null
  };

  log('info', `Session started: ${deduped.length} USNs`, { examPath });

  try {
    await advanceSession();
    res.json({
      status    : session.status,
      progress  : sessionProgress(),
      captchaImg: session.pending?.captchaImg || null,
      currentUSN: session.pending?.usn || null
    });
  } catch (err) {
    session.status = 'error';
    log('error', 'Session start failed', err.message);
    res.status(500).json({ error: err.message });
  }
});

// Session status
app.get('/api/session/status', (_req, res) => {
  res.json({
    status    : session.status,
    progress  : sessionProgress(),
    captchaImg: session.pending?.captchaImg || null,
    currentUSN: session.pending?.usn || null
  });
});

// Get new captcha image for current USN (retry)
app.post('/api/captcha/retry', async (req, res) => {
  if (session.status !== 'captcha-wait' || !session.pending) {
    return res.status(400).json({ error: 'No captcha pending' });
  }
  const usn = session.pending.usn;
  try {
    log('info', `Captcha retry: ${usn}`);
    await prepareCaptcha(usn);
    res.json({ captchaImg: session.pending.captchaImg, currentUSN: usn });
  } catch (err) {
    log('error', `Captcha retry failed for ${usn}`, err.message);
    res.status(500).json({ error: err.message });
  }
});

// Skip current USN
app.post('/api/captcha/skip', async (req, res) => {
  if (session.status !== 'captcha-wait' || !session.pending) {
    return res.status(400).json({ error: 'No captcha pending' });
  }
  const usn = session.pending.usn;
  log('warn', `Skipped: ${usn}`);
  session.skipped.push(usn);
  session.currentIdx++;
  session.pending = null;
  session.status  = 'running';

  try {
    await advanceSession();
    res.json({
      status    : session.status,
      progress  : sessionProgress(),
      captchaImg: session.pending?.captchaImg || null,
      currentUSN: session.pending?.usn || null,
      skipped   : usn
    });
  } catch (err) {
    session.status = 'error';
    log('error', 'Advance failed after skip', err.message);
    res.status(500).json({ error: err.message });
  }
});

// Submit captcha code
app.post('/api/captcha/submit', async (req, res) => {
  const { captchaCode } = req.body;
  if (!captchaCode || !captchaCode.trim()) {
    return res.status(400).json({ error: 'captchaCode is required' });
  }
  if (session.status !== 'captcha-wait' || !session.pending) {
    return res.status(400).json({ error: 'No captcha pending' });
  }

  const { usn, token, client } = session.pending;
  const examPath = session.examPath;
  log('info', `Submitting captcha for ${usn}`);

  try {
    const html = await withRetry(() => submitCaptcha(client, examPath, usn, token, captchaCode.trim()));

    // Always save raw HTML for debugging
    const ts      = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
    const rawPath = path.join(OUT_DIR, `${usn}_${ts}_raw.html`);
    fs.writeFileSync(rawPath, html, 'utf8');
    // Save raw JSON after successful parse (written later, path captured now)
    const rawJsonPath = path.join(OUT_DIR, `${usn}_${ts}_raw.json`);

    // Wrong captcha
    if (/invalid\s*captcha|wrong\s*captcha/i.test(html)) {
      log('warn', `Wrong captcha for ${usn} — retrying`);
      await prepareCaptcha(usn); // fetches fresh token + captcha
      return res.json({
        status    : 'wrong-captcha',
        captchaImg: session.pending.captchaImg,
        currentUSN: usn
      });
    }

    // USN not found
    if (/invalid\s*usn|no\s*result\s*found/i.test(html)) {
      log('warn', `No result for ${usn}`);
      session.skipped.push(usn);
      session.currentIdx++;
      session.pending = null;
      session.status  = 'running';
      await advanceSession();
      return res.json({
        status    : session.status,
        progress  : sessionProgress(),
        captchaImg: session.pending?.captchaImg || null,
        currentUSN: session.pending?.usn || null,
        event     : { type: 'no-result', usn }
      });
    }

    // Parse and cache
    const parsed = parseResult(html);
    if (!parsed.usn && !parsed.name) {
      // Unexpected response — treat as error but keep going
      log('warn', `Unexpected response for ${usn} — could not parse result`);
      session.errors.push({ usn, reason: 'Could not parse result page' });
      session.currentIdx++;
      session.pending = null;
      session.status  = 'running';
      await advanceSession();
      return res.json({
        status    : session.status,
        progress  : sessionProgress(),
        captchaImg: session.pending?.captchaImg || null,
        currentUSN: session.pending?.usn || null,
        event     : { type: 'parse-error', usn }
      });
    }

    cacheSet(usn, session.examPath, parsed);
    session.results[usn.toUpperCase()] = parsed;
    fs.writeFileSync(rawJsonPath, JSON.stringify(parsed, null, 2), 'utf8');

    log('info', `Result: ${usn} → ${parsed.name} (${parsed.subjects.length} subjects)`);

    session.currentIdx++;
    session.pending = null;
    session.status  = 'running';
    await advanceSession();

    res.json({
      status    : session.status,
      progress  : sessionProgress(),
      captchaImg: session.pending?.captchaImg || null,
      currentUSN: session.pending?.usn || null,
      event     : { type: 'result', usn, name: parsed.name, subjects: parsed.subjects.length }
    });

  } catch (err) {
    log('error', `Submit error for ${usn}`, err.message);
    // Mark as error, try to move on
    session.errors.push({ usn, reason: err.message });
    session.currentIdx++;
    session.pending = null;
    session.status  = 'running';
    try { await advanceSession(); } catch { session.status = 'error'; }
    res.status(500).json({ error: err.message });
  }
});

// ── Excel column letter helper (1-based) ──────────────────────────────────────
function colL(n) {
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

// ── Grade helpers (used when VTU result overrides formula) ───────────────────
function gradePointFromTotal(total, isProject) {
  if (typeof total !== 'number' || isNaN(total)) return 0;
  if (isProject) {
    if (total >= 180) return 10;
    if (total >= 160) return 9;
    if (total >= 140) return 8;
    if (total >= 120) return 7;
    if (total >= 110) return 6;
    if (total >= 100) return 5;
    if (total >= 80)  return 4;
    return 0;
  }
  if (total >= 90) return 10;
  if (total >= 80) return 9;
  if (total >= 70) return 8;
  if (total >= 60) return 7;
  if (total >= 55) return 6;
  if (total >= 50) return 5;
  if (total >= 40) return 4;
  return 0;
}
function gradeFromPoint(gp) {
  return ({10:'O',9:'A+',8:'A',7:'B+',6:'B',5:'C',4:'P',0:'F'})[gp] ?? 'F';
}

// ── Generate Excel from scratch ────────────────────────────────────────────────
async function generateExcel(resultsMap, collegeName, batchName, examName, semLabel, examPath) {
 const sm=new Map();
 Object.values(resultsMap).forEach(st=>(st.subjects||[]).forEach(s=>{const c=String(s.code||'').trim().toUpperCase();if(c&&!sm.has(c))sm.set(c,{code:c,name:s.name||''});else if(c&&!sm.get(c).name&&s.name)sm.get(c).name=s.name;}));
 const subs=[...sm.values()].sort((x,y)=>x.code.localeCompare(y.code)),wb=new ExcelJS.Workbook();wb.creator='VTU Result Automation';
 const ws=wb.addWorksheet('Consolidated Results',{views:[{state:'frozen',ySplit:8,xSplit:3}]});
 ws.columns=[{header:'Sl. No.',key:'sl',width:9},{header:'USN',key:'usn',width:17},{header:'Student Name',key:'name',width:30},
 ...subs.flatMap(s=>[{header:s.code+' CIE',key:s.code+'_cie',width:11},{header:s.code+' SEE',key:s.code+'_see',width:11},{header:s.code+' Total',key:s.code+'_total',width:12},{header:s.code+' Result',key:s.code+'_result',width:12}]),
 {header:'Subjects Found',key:'count',width:15},{header:'SGPA',key:'sgpa',width:15}];
 const meta=['College: '+(collegeName||'—'),'Batch: '+(batchName||'—'),'Examination: '+(examName||'—'),'Semester: '+(semLabel||'—'),'Exam path: '+(examPath||'—'),'Generated: '+new Date().toLocaleString('en-IN'),'SGPA unavailable: verified subject credits are not supplied by result pages; no credits are guessed.'];
 meta.forEach((v,i)=>{ws.mergeCells(i+1,1,i+1,ws.columnCount);ws.getCell(i+1,1).value=v;ws.getCell(i+1,1).font={bold:i<6,size:i===6?9:11};});
 ws.getRow(8).values=ws.columns.map(c=>c.header);ws.getRow(8).height=34;
 ws.getRow(8).eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF263B63'}};c.alignment={vertical:'middle',horizontal:'center',wrapText:true};});
 const usns=Object.keys(resultsMap).sort();
 usns.forEach((u,i)=>{const st=resultsMap[u]||{},by=new Map((st.subjects||[]).map(s=>[String(s.code||'').trim().toUpperCase(),s])),row={sl:i+1,usn:st.usn||u,name:st.name||'',count:by.size,sgpa:'Not available'};
 subs.forEach(s=>{const m=by.get(s.code);row[s.code+'_cie']=m?.internal??'';row[s.code+'_see']=m?.external??'';row[s.code+'_total']=m?.total??'';row[s.code+'_result']=m?.result??'';});ws.addRow(row);});
 ws.autoFilter={from:{row:8,column:1},to:{row:8+usns.length,column:ws.columnCount}};
 ws.eachRow((r,n)=>{if(n>8){r.alignment={vertical:'middle',horizontal:'center'};if(n%2===0)r.eachCell(c=>c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFF2F6FC'}});}});
 const dt=wb.addWorksheet('Subject Details',{views:[{state:'frozen',ySplit:1}]});
 dt.columns=[{header:'USN',key:'usn',width:17},{header:'Student Name',key:'name',width:30},{header:'Semester',key:'semester',width:12},{header:'Subject Code',key:'code',width:16},{header:'Subject Name',key:'subject',width:38},{header:'CIE / Internal',key:'internal',width:16},{header:'SEE / External',key:'external',width:16},{header:'Total',key:'total',width:12},{header:'Result',key:'result',width:14},{header:'Result Date',key:'date',width:16}];
 usns.forEach(u=>{const st=resultsMap[u];(st.subjects||[]).forEach(s=>dt.addRow({usn:st.usn||u,name:st.name||'',semester:st.semester||'',code:s.code||'',subject:s.name||'',internal:s.internal??'',external:s.external??'',total:s.total??'',result:s.result||'',date:s.date||''}));});
 dt.getRow(1).height=28;dt.getRow(1).eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF263B63'}};c.alignment={vertical:'middle',horizontal:'center',wrapText:true};});
 if(dt.rowCount>1)dt.autoFilter={from:{row:1,column:1},to:{row:dt.rowCount,column:dt.columnCount}};
 const safe=(v,d)=>String(v||d).replace(/[^a-zA-Z0-9]+/g,'_').replace(/^_|_$/g,''),ts=new Date().toISOString().replace(/[:.]/g,'-').slice(0,19);
 const out=path.join(OUT_DIR,safe(semLabel,'SEM')+'_'+safe(examPath,'exam')+'_results_'+ts+'.xlsx');
 await wb.xlsx.writeFile(out);log('info','Consolidated Excel saved',{out,students:usns.length,subjects:subs.length});return out;
}
app.post('/api/excel/generate',async(_req,res)=>{
 const count=Object.keys(session.results).length;if(!count)return res.status(400).json({error:'No results to export. Process some USNs first.'});
 const cfg=readConfig();try{const out=await generateExcel(session.results,cfg.collegeName||'',cfg.batchName||'',cfg.examName||'',cfg.semLabel||'Semester',session.examPath||cfg.examPath||'');res.json({ok:true,filename:path.basename(out),students:count});}
 catch(err){log('error','Excel generation failed',err.message);res.status(500).json({error:err.message});}
});

// Download latest Excel
app.get('/api/excel/download', (_req, res) => {
  const files = fs.readdirSync(OUT_DIR)
    .filter(f => f.endsWith('.xlsx') && !f.startsWith('~$'))
    .map(f => ({ name: f, mtime: fs.statSync(path.join(OUT_DIR, f)).mtime }))
    .sort((a, b) => b.mtime - a.mtime);

  if (!files.length) return res.status(404).json({ error: 'No Excel file found. Generate one first.' });

  const latest = path.join(OUT_DIR, files[0].name);
  res.download(latest, files[0].name);
});

// Cache
app.get('/api/cache', (_req, res) => {
  res.json({ ttlHours: readSystemConfig().cache?.ttlHours || 24, entries: cacheStatus() });
});

app.delete('/api/cache/all', (_req, res) => {
  cacheClearAll();
  log('info', 'Cache cleared (all)');
  res.json({ ok: true });
});

app.delete('/api/cache/:usn', (req, res) => {
  const usn = req.params.usn.toUpperCase();
  cacheClearOne(usn);
  log('info', `Cache cleared: ${usn}`);
  res.json({ ok: true });
});

// Logs
app.get('/api/logs', (req, res) => {
  const limit  = Math.min(parseInt(req.query.limit) || 150, 500);
  const date   = req.query.date || new Date().toISOString().slice(0, 10);
  const fp     = path.join(LOG_DIR, `${date}.log`);
  if (!fs.existsSync(fp)) return res.json({ entries: [], date });

  const lines   = fs.readFileSync(fp, 'utf8').trim().split('\n').filter(Boolean);
  const entries = lines.slice(-limit).map(l => {
    try { return JSON.parse(l); } catch { return { t: null, level: 'raw', msg: l }; }
  });
  res.json({ entries, date });
});

// Log file listing
app.get('/api/logs/dates', (_req, res) => {
  const dates = fs.readdirSync(LOG_DIR)
    .filter(f => f.endsWith('.log'))
    .map(f => f.replace('.log', ''))
    .sort()
    .reverse();
  res.json({ dates });
});

// ── Start ──────────────────────────────────────────────────────────────────────
const PORT = process.env.PORT || readSystemConfig().port || 4000;
app.listen(PORT, () => {
  log('info', `Server running → http://localhost:${PORT}`);
  console.log(`\n  Open  http://localhost:${PORT}  in your browser\n`);
  runCleanup();
});
