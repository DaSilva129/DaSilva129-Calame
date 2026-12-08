'use strict';
/**
 * Calame · convertisseur et outils PDF côté serveur.
 * Tout est traité en mémoire ou dans un dossier temporaire, puis renvoyé : rien n'est conservé.
 * (Les images et le rendu des pages PDF se font dans le navigateur.)
 */
const path = require('node:path');
const fs = require('node:fs/promises');
const express = require('express');
const mammoth = require('mammoth');
const JSZip = require('jszip');
const { PDFDocument, StandardFonts, rgb, degrees } = require('pdf-lib');
const sheets = require('./sheets');
const FORMULA = require('../public/formula.js');

const A4 = [595.28, 841.89];
const MARGIN = 56;
let pdfjsLib = null;

const httpError = (status, message) => Object.assign(new Error(message), { status });
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const xmlDecode = (s) =>
  s
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');

// Les polices PDF standard n'acceptent que le jeu WinAnsi : le reste devient « ? »
const winAnsi = (s) =>
  String(s)
    .replace(/\t/g, '    ')
    .replace(/[^\x20-\x7E\xA0-\xFF\u20AC\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u017D\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u017E\u0178]/g, '?');

// « 1-3, 5, 8- » -> index de pages (0 = première page), triés et sans doublon
function parseRanges(spec, max) {
  const idx = new Set();
  for (const part of String(spec).split(',')) {
    const m = part.trim().match(/^(\d+)(?:\s*-\s*(\d*))?$/);
    if (!m) continue;
    const a = Number(m[1]);
    const b = m[2] === undefined ? a : m[2] === '' ? max : Number(m[2]);
    for (let p = Math.max(1, a); p <= Math.min(max, b); p++) idx.add(p - 1);
  }
  return [...idx].sort((x, y) => x - y);
}

// Texte par page, une entrée par ligne visuelle (pdf.js, sans rendu graphique)
async function pdfPages(buf) {
  pdfjsLib ||= await import('pdfjs-dist/legacy/build/pdf.mjs');
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buf), isEvalSupported: false, verbosity: 0 }).promise;
  const pages = [];
  try {
    for (let i = 1; i <= doc.numPages; i++) {
      const { items } = await (await doc.getPage(i)).getTextContent();
      const lines = [];
      let cur = '';
      for (const it of items) {
        if (it.str) cur += it.str;
        if (it.hasEOL) {
          lines.push(cur);
          cur = '';
        }
      }
      if (cur) lines.push(cur);
      pages.push(lines);
    }
  } finally {
    await doc.destroy();
  }
  return pages;
}

// Texte de chaque diapositive d'un .pptx (archive ZIP contenant du XML)
async function pptxSlides(buf) {
  const zip = await JSZip.loadAsync(buf);
  const num = (n) => Number(n.match(/(\d+)\.xml$/)[1]);
  const names = Object.keys(zip.files)
    .filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
    .sort((a, b) => num(a) - num(b));
  if (!names.length) throw httpError(422, 'Aucune diapositive trouvée dans ce fichier.');
  const slides = [];
  for (const n of names) {
    const xml = await zip.file(n).async('string');
    const paras = [...xml.matchAll(/<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>/g)]
      .map((p) => [...p[0].matchAll(/<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g)].map((t) => xmlDecode(t[1])).join(''))
      .filter((t) => t.trim());
    slides.push(paras);
  }
  return slides;
}

// Recolle les retours à la ligne au milieu d'une phrase (fréquents dans les PDF)
function paragraphs(lines) {
  const out = [];
  for (const raw of lines) {
    const t = raw.trim();
    if (!t) continue;
    const last = out[out.length - 1];
    if (last !== undefined && /[\p{Ll},]$/u.test(last) && /^[\p{Ll}(]/u.test(t)) {
      out[out.length - 1] = last.endsWith('-') ? last.slice(0, -1) + t : `${last} ${t}`;
    } else {
      out.push(t);
    }
  }
  return out;
}

const htmlLines = (html) =>
  xmlDecode(html.replace(/<br\s*\/?>|<\/(?:p|h[1-6]|li|tr|div)>/gi, '\n').replace(/<[^>]+>/g, '')).split('\n');

const slidesHtml = (slides) =>
  slides.map((paras, i) => `<h2>Diapositive ${i + 1}</h2>${paras.map((p) => `<p>${esc(p)}</p>`).join('')}`).join('\n');

// Mise en page simple : texte Helvetica, retour à la ligne automatique, format A4
async function textPdf(lines) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const [W, H] = A4;
  const SIZE = 11;
  const LEAD = 15;
  const width = W - 2 * MARGIN;
  const rows = [];
  for (const raw of lines) {
    if (!raw.trim()) {
      rows.push('');
      continue;
    }
    let cur = '';
    for (const word of winAnsi(raw).trim().split(/\s+/)) {
      const next = cur ? `${cur} ${word}` : word;
      if (cur && font.widthOfTextAtSize(next, SIZE) > width) {
        rows.push(cur);
        cur = word;
      } else {
        cur = next;
      }
    }
    rows.push(cur);
  }
  const perPage = Math.floor((H - 2 * MARGIN) / LEAD);
  for (let i = 0; i < Math.max(rows.length, 1); i += perPage) {
    const page = doc.addPage(A4);
    rows.slice(i, i + perPage).forEach((t, k) =>
      page.drawText(t, { x: MARGIN, y: H - MARGIN - SIZE - k * LEAD, size: SIZE, font }));
  }
  return doc.save();
}

async function mergePdfs(files) {
  const out = await PDFDocument.create();
  for (const f of files) {
    const src = await PDFDocument.load(f.buf);
    (await out.copyPages(src, src.getPageIndices())).forEach((p) => out.addPage(p));
  }
  return out.save();
}

// Opérations sur les pages d'un PDF
async function editPdf(op, buf, o) {
  const doc = await PDFDocument.load(buf);
  const pages = doc.getPages();
  const targets = o.pages ? parseRanges(o.pages, pages.length) : doc.getPageIndices();
  if (!targets.length) throw httpError(400, 'Aucune page valide dans la plage demandée.');

  if (op === 'extract') {
    const out = await PDFDocument.create();
    (await out.copyPages(doc, targets)).forEach((p) => out.addPage(p));
    return out.save();
  }
  if (op === 'delete') {
    const keep = doc.getPageIndices().filter((i) => !targets.includes(i));
    if (!keep.length) throw httpError(400, 'Impossible de supprimer toutes les pages.');
    const out = await PDFDocument.create();
    (await out.copyPages(doc, keep)).forEach((p) => out.addPage(p));
    return out.save();
  }
  if (op === 'rotate') {
    const a = [90, 180, 270].includes(Number(o.angle)) ? Number(o.angle) : 90;
    targets.forEach((i) => pages[i].setRotation(degrees((pages[i].getRotation().angle + a) % 360)));
  }
  if (op === 'watermark') {
    const text = winAnsi(o.text).trim().slice(0, 60);
    if (!text) throw httpError(400, 'Texte du filigrane manquant.');
    const font = await doc.embedFont(StandardFonts.HelveticaBold);
    targets.forEach((i) => {
      const { width: w, height: h } = pages[i].getSize();
      const size = Math.min(w, h) / 10;
      const c = (Math.SQRT1_2 * font.widthOfTextAtSize(text, size)) / 2;
      pages[i].drawText(text, {
        x: w / 2 - c, y: h / 2 - c, size, font, rotate: degrees(45), opacity: 0.3, color: rgb(0.55, 0.55, 0.6),
      });
    });
  }
  if (op === 'numbers') {
    const font = await doc.embedFont(StandardFonts.Helvetica);
    targets.forEach((i) => {
      const s = String(i + 1);
      const { width: w } = pages[i].getSize();
      pages[i].drawText(s, { x: w / 2 - font.widthOfTextAtSize(s, 9) / 2, y: 28, size: 9, font, color: rgb(0.4, 0.4, 0.4) });
    });
  }
  return doc.save({ useObjectStreams: true });
}

async function pdfOp(op, files, o) {
  if (op === 'merge') {
    if (files.length < 2) throw httpError(400, 'Il faut au moins deux PDF à fusionner.');
    return mergePdfs(files);
  }
  if (['extract', 'delete', 'rotate', 'watermark', 'numbers'].includes(op)) return editPdf(op, files[0].buf, o);
  if (op === 'optimize') {
    const doc = await PDFDocument.load(files[0].buf);
    return doc.save({ useObjectStreams: true });
  }
  if (op === 'meta') {
    const doc = await PDFDocument.load(files[0].buf);
    const m = o.meta || {};
    if (m.title !== undefined) doc.setTitle(winAnsi(m.title).slice(0, 200));
    if (m.author !== undefined) doc.setAuthor(winAnsi(m.author).slice(0, 200));
    if (m.subject !== undefined) doc.setSubject(winAnsi(m.subject).slice(0, 200));
    if (m.keywords !== undefined) doc.setKeywords([winAnsi(m.keywords).slice(0, 300)]);
    return doc.save({ useObjectStreams: true });
  }
  throw httpError(400, 'Opération inconnue.');
}

/** Routes : conversion de fichiers (/api/tools/convert) et outils PDF (/api/tools/pdf). */
module.exports = function mountTools(app, { pandoc, inTmp, splitName, DOC_READ, DOC_WRITE, MIME, MAX_MB }) {
  const LIMIT = `${Math.ceil(MAX_MB * 2)}mb`;
  const TYPES = { ...MIME, pdf: 'application/pdf' };
  const bytes = (b64) => {
    if (typeof b64 !== 'string' || !b64) throw httpError(400, 'Fichier vide.');
    return Buffer.from(b64, 'base64');
  };

  // Lecture du contenu d'un fichier source : { html, lines } ou { sheets } pour les tableurs
  async function readSource(ext, buf) {
    if (sheets.SHEET_READ.has(ext)) {
      const list = await sheets.readWorkbook(buf, ext);
      // Les formules sans résultat mis en cache (fichiers écrits par un autre outil) sont calculées
      const engine = FORMULA.createEngine(list);
      list.forEach((s, si) => (s.data || []).forEach((row, r) => (row || []).forEach((v, c) => {
        if (v && typeof v === 'object' && typeof v.f === 'string' && (v.v === null || v.v === undefined)) {
          const val = engine.getCell(si, r, c);
          v.v = FORMULA.isErr(val) ? val.e : val;
        }
      })));
      const lines = list.flatMap((s) => [s.name, ...(s.data || []).map((row) => (row || []).map((v) => (v && typeof v === 'object' ? v.v ?? '' : v ?? '')).join('\t'))]);
      return { sheets: list, html: sheets.sheetsToHtml(list), lines };
    }
    if (ext === 'pdf') {
      const lines = (await pdfPages(buf)).flat();
      return { lines, html: paragraphs(lines).map((p) => `<p>${esc(p)}</p>`).join('\n') };
    }
    if (ext === 'pptx') {
      const slides = await pptxSlides(buf);
      return { lines: slides.flat(), html: slidesHtml(slides) };
    }
    if (ext === 'docx') {
      const { value } = await mammoth.convertToHtml({ buffer: buf });
      return { html: value, lines: htmlLines(value) };
    }
    if (Object.hasOwn(DOC_READ, ext)) {
      const html = await inTmp(async (dir) => {
        const inp = path.join(dir, 'input');
        const outp = path.join(dir, 'output.html');
        await fs.writeFile(inp, buf);
        await pandoc(['-f', DOC_READ[ext], '-t', 'html', '-o', outp, inp]);
        return fs.readFile(outp, 'utf8');
      });
      return { html, lines: htmlLines(html) };
    }
    throw httpError(415, 'Format non pris en charge.');
  }

  const toFormat = (html, to) =>
    inTmp(async (dir) => {
      const inp = path.join(dir, 'input.html');
      const outp = path.join(dir, `output.${to}`);
      await fs.writeFile(inp, `<!doctype html><meta charset="utf-8">${html}`);
      await pandoc(['-f', 'html', '-t', DOC_WRITE[to], '-s', '-o', outp, inp]);
      return fs.readFile(outp);
    });

  const send = (res, data, base, ext) => {
    res.set({
      'Content-Type': TYPES[ext],
      'Content-Disposition': `attachment; filename*=UTF-8''${encodeURIComponent(`${base}.${ext}`)}`,
    });
    res.send(Buffer.from(data));
  };

  // Les erreurs connues sont expliquées ; le reste reste générique (pas de détail interne envoyé au navigateur)
  const handle = (fn) => async (req, res) => {
    try {
      await fn(req, res);
    } catch (err) {
      console.error('outils:', err.message);
      const msg = err.status
        ? err.message
        : err.name === 'EncryptedPDFError'
          ? 'Ce PDF est protégé par un mot de passe.'
          : 'Fichier illisible ou format non pris en charge.';
      res.status(err.status || 422).json({ error: msg });
    }
  };

  app.post('/api/tools/convert', express.json({ limit: LIMIT }), handle(async (req, res) => {
    const { name, data, to } = req.body || {};
    const { base, ext } = splitName(name);
    const isSheetOut = sheets.SHEET_OUT.has(to);
    if (!isSheetOut && to !== 'pdf' && !Object.hasOwn(DOC_WRITE, to)) throw httpError(400, 'Format de sortie inconnu.');
    const src = await readSource(ext, bytes(data));
    if (isSheetOut) {
      if (!src.sheets) throw httpError(422, 'Ce fichier ne contient pas de tableau : conversion vers un tableur impossible.');
      return send(res, await sheets.writeSheets(src.sheets, to), base, to);
    }
    if (to === 'pdf') return send(res, await textPdf(src.lines), base, to);
    if (to === 'md' && src.sheets) return send(res, Buffer.from(sheets.sheetsToMarkdown(src.sheets), 'utf8'), base, 'md');
    send(res, await toFormat(src.html, to), base, to);
  }));

  app.post('/api/tools/pdf', express.json({ limit: LIMIT }), handle(async (req, res) => {
    const { op, files, pages, angle, name, meta } = req.body || {};
    if (!Array.isArray(files) || !files.length) throw httpError(400, 'Aucun fichier.');
    const list = files.slice(0, 50).map((f) => ({ name: String(f?.name || ''), buf: bytes(f?.data) }));
    const out = await pdfOp(String(op), list, {
      pages: String(pages || ''),
      angle,
      text: String(req.body.text || ''),
      meta: meta && typeof meta === 'object' ? {
        title: meta.title, author: meta.author, subject: meta.subject, keywords: meta.keywords,
      } : {},
    });
    send(res, out, splitName(name).base, 'pdf');
  }));
};
