'use strict';
/**
 * DaSilva129-Calame : éditeur léger de documents et tableurs.
 * Le serveur convertit les fichiers à la volée et ne conserve rien.
 */
const path = require('node:path');
const os = require('node:os');
const fs = require('node:fs/promises');
const { execFile } = require('node:child_process');
const { promisify } = require('node:util');
const express = require('express');
const mammoth = require('mammoth');
const XLSX = require('xlsx');

const run = promisify(execFile);
const PORT = Number(process.env.PORT) || 3000;
const HOST = process.env.HOST || '127.0.0.1';
const PANDOC = process.env.PANDOC_BIN || 'pandoc';
const MAX_MB = Number(process.env.MAX_FILE_MB) || 25;
const RATE = Number(process.env.RATE_PER_MIN) || 60;
const MAX_ROWS = 5000; // garde-fous contre les feuilles démesurées
const MAX_COLS = 200;

// Lecture via pandoc (vers HTML) ; écriture depuis HTML. Le .docx est lu avec mammoth.
const DOC_READ = { odt: 'odt', md: 'markdown', html: 'html', txt: 'markdown+hard_line_breaks' };
const DOC_WRITE = { docx: 'docx', odt: 'odt', md: 'markdown', html: 'html', txt: 'plain' };
const SHEET_READ = new Set(['xlsx', 'xls', 'ods', 'csv']);
const SHEET_WRITE = new Set(['xlsx', 'ods', 'csv']);
const MIME = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  odt: 'application/vnd.oasis.opendocument.text',
  md: 'text/markdown; charset=utf-8',
  html: 'text/html; charset=utf-8',
  txt: 'text/plain; charset=utf-8',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  csv: 'text/csv; charset=utf-8',
};

const app = express();
app.disable('x-powered-by');
app.set('trust proxy', 1); // derrière nginx : IP réelle pour le limiteur

// En-têtes de sécurité
app.use((req, res, next) => {
  res.set({
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'DENY',
    'Referrer-Policy': 'no-referrer',
    'Content-Security-Policy':
      "default-src 'self'; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'",
  });
  next();
});

// Limiteur de débit en mémoire, par IP
const hits = new Map();
setInterval(() => {
  const now = Date.now();
  for (const [ip, h] of hits) if (h.reset < now) hits.delete(ip);
}, 60_000).unref();

app.use('/api', (req, res, next) => {
  const now = Date.now();
  let h = hits.get(req.ip);
  if (!h || h.reset < now) {
    h = { n: 0, reset: now + 60_000 };
    hits.set(req.ip, h);
  }
  if (++h.n > RATE) return res.status(429).json({ error: 'Trop de requêtes, réessayez dans une minute.' });
  next();
});

const fail = (res, code, error) => res.status(code).json({ error });

// "rapport.final.docx" -> { base: "rapport.final", ext: "docx" }
function splitName(raw) {
  const clean = String(raw || '').replace(/[\\/:*?"<>|\x00-\x1f]/g, '').trim().slice(0, 150);
  const m = clean.match(/^(.+)\.([a-z0-9]{1,5})$/i);
  return m ? { base: m[1], ext: m[2].toLowerCase() } : { base: clean || 'document', ext: '' };
}

// Dossier temporaire supprimé après usage, même en cas d'erreur
async function inTmp(fn) {
  const dir = await fs.mkdtemp(path.join(os.tmpdir(), 'dasilva129-calame-'));
  try {
    return await fn(dir);
  } finally {
    await fs.rm(dir, { recursive: true, force: true });
  }
}

// execFile (sans shell) : pas d'injection de commande
const pandoc = (args) =>
  run(PANDOC, ['--wrap=none', ...args], { timeout: 60_000, maxBuffer: 8 * 1024 * 1024 });

function sendFile(res, buf, base, format) {
  res.set({
    'Content-Type': MIME[format],
    'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(`${base}.${format}`)}`,
  });
  res.send(buf);
}

// Valeurs d'une feuille, positions conservées (data[0][0] = A1)
function sheetToData(ws) {
  if (!ws || !ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const endR = Math.min(range.e.r, MAX_ROWS - 1);
  const endC = Math.min(range.e.c, MAX_COLS - 1);
  const rows = [];
  for (let r = 0; r <= endR; r++) {
    const row = [];
    for (let c = 0; c <= endC; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (!cell) row.push(null);
      else if (cell.f) row.push({ f: cell.f, v: cell.v ?? null });
      else row.push(cell.v ?? null);
    }
    rows.push(row);
  }
  return rows;
}

function toCell(v) {
  if (v && typeof v === 'object' && typeof v.f === 'string') {
    const cached = v.v ?? 0;
    const t = typeof cached === 'number' ? 'n' : typeof cached === 'boolean' ? 'b' : 's';
    return { t, f: v.f, v: cached };
  }
  if (typeof v === 'number' && Number.isFinite(v)) return { t: 'n', v };
  if (typeof v === 'boolean') return { t: 'b', v };
  return { t: 's', v: String(v) };
}

function dataToSheet(data) {
  const ws = {};
  let maxR = 0;
  let maxC = 0;
  (Array.isArray(data) ? data : []).forEach((row, r) => {
    (Array.isArray(row) ? row : []).forEach((v, c) => {
      if (v === null || v === undefined || v === '') return;
      ws[XLSX.utils.encode_cell({ r, c })] = toCell(v);
      maxR = Math.max(maxR, r);
      maxC = Math.max(maxC, c);
    });
  });
  ws['!ref'] = `A1:${XLSX.utils.encode_cell({ r: maxR, c: maxC })}`;
  return ws;
}

const sheetName = (n, i) =>
  String(n || '').replace(/[[\]:*?\/\\]/g, '').trim().slice(0, 31) || `Feuille ${i + 1}`;

// ---- Ouverture ----
app.post('/api/open', express.raw({ type: () => true, limit: `${MAX_MB}mb` }), async (req, res) => {
  const buf = req.body;
  if (!Buffer.isBuffer(buf) || !buf.length) return fail(res, 400, 'Fichier vide.');
  let raw = '';
  try {
    raw = decodeURIComponent(req.get('x-filename') || '');
  } catch (_) {
    raw = '';
  }
  const { base, ext } = splitName(raw);
  try {
    if (ext === 'docx') {
      const { value } = await mammoth.convertToHtml({ buffer: buf });
      return res.json({ kind: 'doc', name: base, ext, html: value });
    }
    if (Object.hasOwn(DOC_READ, ext)) {
      const html = await inTmp(async (dir) => {
        const inp = path.join(dir, 'input');
        const out = path.join(dir, 'output.html');
        await fs.writeFile(inp, buf);
        await pandoc(['-f', DOC_READ[ext], '-t', 'html', '-o', out, inp]);
        return fs.readFile(out, 'utf8');
      });
      return res.json({ kind: 'doc', name: base, ext, html });
    }
    if (SHEET_READ.has(ext)) {
      const wb =
        ext === 'csv'
          ? XLSX.read(buf.toString('utf8'), { type: 'string', cellFormula: true })
          : XLSX.read(buf, { type: 'buffer', cellFormula: true });
      const sheets = wb.SheetNames.map((name) => ({ name, data: sheetToData(wb.Sheets[name]) }));
      if (!sheets.length) sheets.push({ name: 'Feuille 1', data: [] });
      return res.json({ kind: 'sheet', name: base, ext, sheets });
    }
    return fail(res, 415, 'Format non pris en charge.');
  } catch (err) {
    console.error('open:', err.message);
    return fail(res, 422, 'Impossible de lire ce fichier.');
  }
});

// ---- Enregistrement document ----
app.post('/api/save/doc', express.json({ limit: '30mb' }), async (req, res) => {
  const { html = '', format = 'docx', name = 'document' } = req.body || {};
  if (!Object.hasOwn(DOC_WRITE, format)) return fail(res, 400, 'Format inconnu.');
  try {
    const out = await inTmp(async (dir) => {
      const inp = path.join(dir, 'input.html');
      const outp = path.join(dir, `output.${format}`);
      await fs.writeFile(inp, `<!doctype html><meta charset="utf-8">${String(html)}`);
      await pandoc(['-f', 'html', '-t', DOC_WRITE[format], '-s', '-o', outp, inp]);
      return fs.readFile(outp);
    });
    return sendFile(res, out, splitName(String(name)).base, format);
  } catch (err) {
    console.error('save doc:', err.message);
    return fail(res, 500, 'Conversion impossible (pandoc est-il installé ?).');
  }
});

// ---- Enregistrement tableur ----
app.post('/api/save/sheet', express.json({ limit: '25mb' }), (req, res) => {
  const { sheets, format = 'xlsx', name = 'classeur' } = req.body || {};
  if (!SHEET_WRITE.has(format) || !Array.isArray(sheets) || !sheets.length) {
    return fail(res, 400, 'Requête invalide.');
  }
  try {
    const wb = XLSX.utils.book_new();
    sheets.forEach((s, i) => XLSX.utils.book_append_sheet(wb, dataToSheet(s.data), sheetName(s.name, i)));
    const out = XLSX.write(wb, { bookType: format, type: format === 'csv' ? 'string' : 'buffer' });
    const body = format === 'csv' ? Buffer.from(out, 'utf8') : out;
    return sendFile(res, body, splitName(String(name)).base, format);
  } catch (err) {
    console.error('save sheet:', err.message);
    return fail(res, 500, 'Échec de l’enregistrement.');
  }
});

require('./lib/tools')(app, { pandoc, inTmp, splitName, DOC_READ, DOC_WRITE, MIME, MAX_MB });

app.get('/healthz', (req, res) => res.json({ ok: true }));
app.use(express.static(path.join(__dirname, 'public'), { maxAge: '1h' }));

// Gestionnaire d'erreurs (taille dépassée, JSON invalide, ...)
app.use((err, req, res, _next) => {
  const code = err.status || err.statusCode || 500;
  const msg = code === 413 ? 'Fichier trop volumineux.' : code < 500 ? 'Requête invalide.' : 'Erreur serveur.';
  fail(res, code, msg);
});

app.listen(PORT, HOST, () => console.log(`DaSilva129-Calame écoute sur http://${HOST}:${PORT}`));
