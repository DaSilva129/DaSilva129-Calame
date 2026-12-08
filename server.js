'use strict';
/**
 * DaSilva129-Calame : éditeur de documents, tableurs, lecteur PDF et convertisseur.
 * Le serveur convertit les fichiers à la volée et ne conserve rien.
 */
const path = require('node:path');
const os = require('node:os');
const fs = require('node:fs/promises');
const { execFile } = require('node:child_process');
const { promisify } = require('node:util');
const express = require('express');
const mammoth = require('mammoth');
const sheets = require('./lib/sheets');

const run = promisify(execFile);
const PORT = Number(process.env.PORT) || 3000;
const HOST = process.env.HOST || '127.0.0.1';
const PANDOC = process.env.PANDOC_BIN || 'pandoc';
const MAX_MB = Number(process.env.MAX_FILE_MB) || 25;
const RATE = Number(process.env.RATE_PER_MIN) || 60;

// Lecture via pandoc (vers HTML) ; écriture depuis HTML. Le .docx est lu avec mammoth.
const DOC_READ = { odt: 'odt', md: 'markdown', html: 'html', txt: 'markdown+hard_line_breaks' };
const DOC_WRITE = { docx: 'docx', odt: 'odt', md: 'markdown', html: 'html', txt: 'plain' };
const MIME = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  odt: 'application/vnd.oasis.opendocument.text',
  md: 'text/markdown; charset=utf-8',
  html: 'text/html; charset=utf-8',
  txt: 'text/plain; charset=utf-8',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  csv: 'text/csv; charset=utf-8',
  tsv: 'text/tab-separated-values; charset=utf-8',
  json: 'application/json; charset=utf-8',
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
      "default-src 'self'; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; script-src 'self'; worker-src 'self' blob:; object-src 'none'; base-uri 'none'; frame-ancestors 'none'",
  });
  next();
});

// Fichiers de bibliothèques servis depuis node_modules (aucun CDN externe : la CSP reste stricte)
const vendor = (rel) => path.join(__dirname, 'node_modules', rel);
const cache = { maxAge: '7d' };
app.use('/vendor/pdfjs/cmaps', express.static(vendor('pdfjs-dist/cmaps'), cache));
app.use('/vendor/pdfjs/standard_fonts', express.static(vendor('pdfjs-dist/standard_fonts'), cache));
app.use('/vendor/pdfjs', express.static(vendor('pdfjs-dist/build'), cache));
app.get('/vendor/pdf-lib.min.js', (req, res) => res.sendFile(vendor('pdf-lib/dist/pdf-lib.min.js'), cache));
app.get('/vendor/jszip.min.js', (req, res) => res.sendFile(vendor('jszip/dist/jszip.min.js'), cache));
app.get('/vendor/pdf_viewer.css', (req, res) => res.sendFile(vendor('pdfjs-dist/web/pdf_viewer.css'), cache));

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
    if (sheets.SHEET_READ.has(ext)) {
      const list = await sheets.readWorkbook(buf, ext);
      return res.json({ kind: 'sheet', name: base, ext, sheets: list });
    }
    return fail(res, 415, 'Format non pris en charge.');
  } catch (err) {
    console.error('open:', err.message);
    return fail(res, 422, 'Impossible de lire ce fichier.');
  }
});

// ---- Enregistrement document (le .docx est généré dans le navigateur ; ce chemin sert aux autres formats) ----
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
app.post('/api/save/sheet', express.json({ limit: '25mb' }), async (req, res) => {
  const { sheets: list, format = 'xlsx', name = 'classeur' } = req.body || {};
  const fmt = ['xlsx', 'ods', 'csv', 'tsv', 'json'].includes(format) ? format : null;
  if (!fmt || !Array.isArray(list) || !list.length) return fail(res, 400, 'Requête invalide.');
  try {
    const body = await sheets.writeSheets(list, fmt);
    return sendFile(res, body, splitName(String(name)).base, fmt);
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

if (require.main === module) {
  app.listen(PORT, HOST, () => console.log(`DaSilva129-Calame écoute sur http://${HOST}:${PORT}`));
}
module.exports = app;
