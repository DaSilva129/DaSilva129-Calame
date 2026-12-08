'use strict';
/**
 * Calame · tableurs côté serveur.
 * - xlsx : lecture et écriture via ExcelJS (formules, styles, largeurs de colonnes, volets figés).
 * - xls, ods, csv, tsv : lecture via SheetJS ; écriture csv / tsv / ods / json.
 * Modèle commun : { name, data: [[valeur|{f,v}]], styles: {'r,c': {...}}, widths: {c: px}, freeze: {r, c} }
 */
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');

const MAX_ROWS = 5000;
const MAX_COLS = 200;
const PX_PER_CHAR = 7.2; // conversion largeur Excel (caractères) <-> pixels

// Formats de nombre de l'éditeur -> codes Excel
const NF = { std: 'General', int: '#,##0', num2: '#,##0.00', pct: '0.00%', eur: '#,##0.00 "€"', date: 'dd/mm/yyyy', text: '@' };
const NF_BACK = Object.fromEntries(Object.entries(NF).map(([k, v]) => [v, k]));
const SHEET_READ = new Set(['xlsx', 'xls', 'ods', 'csv', 'tsv']);
const SHEET_OUT = new Set(['xlsx', 'ods', 'csv', 'tsv', 'json']);

const argb = (hex) => `FF${String(hex).replace('#', '').toUpperCase().slice(-6).padStart(6, '0')}`;
const hexOf = (a) => (typeof a === 'string' && a.length === 8 ? `#${a.slice(2)}` : undefined);
const serial = (d) => d.getTime() / 864e5 + 25569; // date JS -> numéro de série Excel
const plain = (x) => {
  if (x === undefined || x === null) return null;
  if (x instanceof Date) return serial(x);
  if (typeof x === 'object') return x.error ? String(x.error) : x.text !== undefined ? String(x.text) : null;
  return x;
};

function cellValue(cell) {
  const v = cell.value;
  if (v === null || v === undefined) return null;
  if (v instanceof Date) return serial(v);
  if (typeof v !== 'object') return v;
  const formula = v.formula || v.sharedFormula;
  if (typeof formula === 'string') return { f: formula.replace(/^=/, ''), v: plain(v.result) };
  if (Array.isArray(v.richText)) return v.richText.map((t) => t.text).join('');
  if ('text' in v) return String(v.text);
  if ('error' in v) return String(v.error);
  return plain(v);
}

function cellStyle(cell) {
  const st = {};
  const f = cell.font || {};
  if (f.bold) st.b = 1;
  if (f.italic) st.i = 1;
  if (f.underline) st.u = 1;
  const color = hexOf(f.color && f.color.argb);
  if (color && color !== '#000000') st.c = color;
  if (cell.fill && cell.fill.type === 'pattern' && cell.fill.pattern === 'solid') {
    const bg = hexOf(cell.fill.fgColor && cell.fill.fgColor.argb);
    if (bg) st.bg = bg;
  }
  const h = cell.alignment && cell.alignment.horizontal;
  if (h === 'left' || h === 'center' || h === 'right') st.al = h[0];
  if (cell.numFmt && cell.numFmt !== 'General') {
    if (NF_BACK[cell.numFmt]) st.nf = NF_BACK[cell.numFmt];
    else st.nfx = String(cell.numFmt);
  }
  return Object.keys(st).length ? st : null;
}

async function readXlsx(buf) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  return wb.worksheets.slice(0, 30).map((ws) => {
    const sheet = { name: ws.name, data: [], styles: {}, widths: {}, freeze: { r: 0, c: 0 } };
    ws.eachRow({ includeEmpty: false }, (row, rn) => {
      if (rn > MAX_ROWS) return;
      const r = rn - 1;
      row.eachCell({ includeEmpty: false }, (cell, cn) => {
        if (cn > MAX_COLS) return;
        const c = cn - 1;
        (sheet.data[r] ||= [])[c] = cellValue(cell);
        const st = cellStyle(cell);
        if (st) sheet.styles[`${r},${c}`] = st;
      });
    });
    for (let i = 1; i <= Math.min(ws.columnCount, MAX_COLS); i++) {
      const w = ws.getColumn(i).width;
      if (w) sheet.widths[i - 1] = Math.round(w * PX_PER_CHAR);
    }
    const view = ws.views && ws.views[0];
    if (view && view.state === 'frozen') {
      sheet.freeze = { r: Math.min(view.ySplit || 0, 1), c: Math.min(view.xSplit || 0, 1) };
    }
    return sheet;
  });
}

// Valeurs d'une feuille SheetJS, positions conservées (data[0][0] = A1)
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

const emptySheet = (name) => ({ name, data: [], styles: {}, widths: {}, freeze: { r: 0, c: 0 } });

async function readWorkbook(buf, ext) {
  let sheets;
  if (ext === 'xlsx') sheets = await readXlsx(buf);
  else {
    const wb = ext === 'csv' || ext === 'tsv'
      ? XLSX.read(buf.toString('utf8'), { type: 'string', FS: ext === 'tsv' ? '\t' : ',' })
      : XLSX.read(buf, { type: 'buffer', cellFormula: true });
    sheets = wb.SheetNames.slice(0, 30).map((name) => ({ ...emptySheet(name), data: sheetToData(wb.Sheets[name]) }));
  }
  return sheets.length ? sheets : [emptySheet('Feuille 1')];
}

const sheetName = (n, i) =>
  String(n || '').replace(/[[\]:*?/\\]/g, '').trim().slice(0, 31) || `Feuille ${i + 1}`;

function setValue(cell, v) {
  if (v && typeof v === 'object' && typeof v.f === 'string') {
    const res = v.v;
    cell.value = { formula: v.f.replace(/^=/, ''), ...(res !== null && res !== undefined && typeof res !== 'object' ? { result: res } : {}) };
  } else if (typeof v === 'number' && Number.isFinite(v)) cell.value = v;
  else if (typeof v === 'boolean') cell.value = v;
  else cell.value = String(v);
}

function applyStyle(cell, st) {
  const font = {};
  if (st.b) font.bold = true;
  if (st.i) font.italic = true;
  if (st.u) font.underline = true;
  if (st.c) font.color = { argb: argb(st.c) };
  if (Object.keys(font).length) cell.font = font;
  if (st.bg) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(st.bg) } };
  if (st.al) cell.alignment = { horizontal: { l: 'left', c: 'center', r: 'right' }[st.al] };
  const code = st.nfx || NF[st.nf];
  if (code) cell.numFmt = code;
}

async function writeXlsx(sheets) {
  const wb = new ExcelJS.Workbook();
  wb.calcProperties = { fullCalcOnLoad: true }; // Excel recalcule les formules à l'ouverture
  sheets.forEach((s, i) => {
    const ws = wb.addWorksheet(sheetName(s.name, i));
    const keys = new Set();
    (s.data || []).forEach((row, r) => (row || []).forEach((v, c) => {
      if (v !== null && v !== undefined && v !== '' && r < MAX_ROWS && c < MAX_COLS) keys.add(`${r},${c}`);
    }));
    Object.keys(s.styles || {}).forEach((k) => keys.add(k));
    for (const k of keys) {
      const [r, c] = k.split(',').map(Number);
      const cell = ws.getCell(r + 1, c + 1);
      const v = s.data?.[r]?.[c];
      if (v !== null && v !== undefined && v !== '') setValue(cell, v);
      if (s.styles?.[k]) applyStyle(cell, s.styles[k]);
    }
    for (const [c, px] of Object.entries(s.widths || {})) {
      if (+c < MAX_COLS && px > 0) ws.getColumn(+c + 1).width = Math.max(2, +px / PX_PER_CHAR);
    }
    const fr = Math.min(+s.freeze?.r || 0, 1);
    const fc = Math.min(+s.freeze?.c || 0, 1);
    if (fr || fc) ws.views = [{ state: 'frozen', xSplit: fc, ySplit: fr }];
  });
  return wb.xlsx.writeBuffer();
}

function dataToSheet(data) {
  const ws = {};
  let maxR = 0;
  let maxC = 0;
  (Array.isArray(data) ? data : []).forEach((row, r) => {
    (Array.isArray(row) ? row : []).forEach((v, c) => {
      if (v === null || v === undefined || v === '') return;
      const addr = XLSX.utils.encode_cell({ r, c });
      if (v && typeof v === 'object' && typeof v.f === 'string') {
        const cached = v.v ?? '';
        ws[addr] = { t: typeof cached === 'number' ? 'n' : typeof cached === 'boolean' ? 'b' : 's', f: v.f, v: cached };
      } else if (typeof v === 'number' && Number.isFinite(v)) ws[addr] = { t: 'n', v };
      else if (typeof v === 'boolean') ws[addr] = { t: 'b', v };
      else ws[addr] = { t: 's', v: String(v) };
      maxR = Math.max(maxR, r);
      maxC = Math.max(maxC, c);
    });
  });
  ws['!ref'] = `A1:${XLSX.utils.encode_cell({ r: maxR, c: maxC })}`;
  return ws;
}

// Valeur affichée d'une cellule (formule -> résultat mis en cache)
const shown = (v) => (v && typeof v === 'object' && 'f' in v ? (v.v ?? '') : (v ?? ''));
const escHtml = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function sheetsToHtml(sheets) {
  return sheets.map((s) => {
    const rows = (s.data || []).map((row) => (row || []).map(shown)).filter((row) => row.some((x) => x !== ''));
    const width = Math.max(1, ...rows.map((r) => r.length));
    const body = rows.map((row, i) => {
      const cells = Array.from({ length: width }, (_, c) => row[c] ?? '');
      const tag = i === 0 ? 'th' : 'td';
      return `<tr>${cells.map((x) => `<${tag}>${escHtml(x)}</${tag}>`).join('')}</tr>`;
    }).join('');
    return `<h2>${escHtml(s.name)}</h2><table>${body}</table>`;
  }).join('\n');
}

function sheetsToMarkdown(sheets) {
  const cell = (x) => String(x).replace(/\|/g, '\\|').replace(/\r?\n/g, ' ');
  return sheets.map((s) => {
    const rows = (s.data || []).map((row) => (row || []).map(shown)).filter((row) => row.some((x) => x !== ''));
    if (!rows.length) return `## ${s.name}\n`;
    const width = Math.max(...rows.map((r) => r.length));
    const line = (row) => `| ${Array.from({ length: width }, (_, c) => cell(row[c] ?? '')).join(' | ')} |`;
    return `## ${s.name}\n\n${line(rows[0])}\n|${' --- |'.repeat(width)}\n${rows.slice(1).map(line).join('\n')}\n`;
  }).join('\n');
}

// Écriture des formats « simples » (csv, tsv, ods, json) ; xlsx passe par writeXlsx
async function writeSheets(sheets, fmt) {
  if (fmt === 'xlsx') return writeXlsx(sheets);
  if (fmt === 'json') {
    const out = {};
    sheets.forEach((s, i) => {
      const [head = [], ...rest] = (s.data || []).map((row) => (row || []).map(shown));
      const keys = head.map((h, c) => String(h || `Colonne ${c + 1}`));
      out[sheetName(s.name, i)] = rest.map((row) => Object.fromEntries(keys.map((k, c) => [k, row[c] ?? null])));
    });
    return Buffer.from(JSON.stringify(out, null, 2), 'utf8');
  }
  const wb = XLSX.utils.book_new();
  sheets.forEach((s, i) => XLSX.utils.book_append_sheet(wb, dataToSheet(s.data), sheetName(s.name, i)));
  if (fmt === 'csv') return Buffer.from(XLSX.write(wb, { bookType: 'csv', type: 'string' }), 'utf8');
  if (fmt === 'tsv') return Buffer.from(XLSX.write(wb, { bookType: 'txt', type: 'string', FS: '\t' }), 'utf8');
  return Buffer.from(XLSX.write(wb, { bookType: 'ods', type: 'buffer' }));
}

module.exports = { readWorkbook, writeSheets, sheetsToHtml, sheetsToMarkdown, SHEET_READ, SHEET_OUT, MAX_ROWS, MAX_COLS };
