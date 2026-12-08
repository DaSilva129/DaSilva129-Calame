/* Calame · export natif en .docx (dans le navigateur, sans pandoc).
 * Traduit le DOM de l'éditeur en WordprocessingML : styles, couleurs, tailles, polices,
 * surlignage, titres, listes, tableaux, images, liens, table des matières (champ Word), mise en page. */
(() => {
  'use strict';

  const TW = 15;   // 1 px = 15 twips (96 dpi)
  const EMU = 9525; // 1 px = 9525 EMU
  const PAGE = { A4: [11906, 16838], Letter: [12240, 15840] };
  const MARGINS = { normal: [1440, 1440, 1440, 1440], narrow: [720, 720, 720, 720], wide: [1440, 1440, 2880, 2880] }; // t, r, b, l
  const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'UL', 'OL', 'TABLE', 'HR', 'SECTION', 'ARTICLE', 'NAV', 'FIGURE', 'LI']);
  const HEAD = { H1: 'Heading1', H2: 'Heading2', H3: 'Heading3', H4: 'Heading4', H5: 'Heading5', H6: 'Heading6' };
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  // "rgb(12, 34, 56)" ou "#abc" -> "0C2238" ; transparent -> null
  function colorOf(css) {
    if (!css) return null;
    const c = String(css).trim();
    let m = /rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?/.exec(c);
    if (m) {
      if (m[4] !== undefined && Number(m[4]) === 0) return null;
      return [m[1], m[2], m[3]].map((x) => Number(x).toString(16).padStart(2, '0')).join('').toUpperCase();
    }
    m = /^#([0-9a-f]{6})$/i.exec(c);
    if (m) return m[1].toUpperCase();
    m = /^#([0-9a-f]{3})$/i.exec(c);
    if (m) return m[1].split('').map((x) => x + x).join('').toUpperCase();
    return null;
  }

  // Longueur CSS -> twips
  function lenTw(v) {
    const m = /^(-?[\d.]+)(px|pt|em|cm|mm|in)?$/.exec(String(v || '').trim());
    if (!m) return null;
    const n = Number(m[1]);
    const k = { px: TW, pt: 20, em: 11 * 20, cm: 567, mm: 56.7, in: 1440 }[m[2] || 'px'];
    return Math.round(n * k);
  }

  // Taille CSS -> demi-points (w:sz)
  function halfPts(v) {
    const m = /^([\d.]+)(px|pt)$/.exec(String(v || '').trim());
    if (!m) return null;
    const pt = m[2] === 'px' ? Number(m[1]) * 0.75 : Number(m[1]);
    return Math.max(2, Math.min(400, Math.round(pt * 2)));
  }

  const firstFamily = (f) => String(f).split(',')[0].trim().replace(/^["']|["']$/g, '');

  // Données des images : décodage, conversion en PNG si le format n'est pas accepté par Word
  async function prepareImages(root) {
    const map = new Map();
    for (const img of root.querySelectorAll('img')) {
      const src = img.getAttribute('src') || '';
      const m = /^data:(image\/[\w.+-]+);base64,(.+)$/i.exec(src);
      if (!m) continue;
      const mime = m[1].toLowerCase();
      let ext = mime === 'image/png' ? 'png' : (mime === 'image/jpeg' || mime === 'image/jpg') ? 'jpeg' : null;
      let dataUrl = src;
      let w = img.naturalWidth;
      let h = img.naturalHeight;
      if (!ext || !w) {
        const el = new Image();
        el.src = src;
        await el.decode();
        w = el.naturalWidth;
        h = el.naturalHeight;
        if (!ext) {
          const canvas = Object.assign(document.createElement('canvas'), { width: w, height: h });
          canvas.getContext('2d').drawImage(el, 0, 0);
          dataUrl = canvas.toDataURL('image/png');
          ext = 'png';
        }
      }
      const b64 = dataUrl.split(',')[1];
      const bin = atob(b64);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      map.set(img, { ext, bytes, w: w || 300, h: h || 200 });
    }
    return map;
  }

  /* ---------- Propriétés de texte (héritées) ---------- */
  function propsOf(el, p) {
    const q = { ...p };
    const t = el.tagName;
    const st = el.style;
    if (t === 'B' || t === 'STRONG') q.b = true;
    if (t === 'I' || t === 'EM') q.i = true;
    if (t === 'U') q.u = true;
    if (t === 'S' || t === 'STRIKE' || t === 'DEL') q.s = true;
    if (t === 'SUP') q.sup = true;
    if (t === 'SUB') q.sub = true;
    if (t === 'CODE') q.font = 'Consolas';
    if (t === 'MARK') q.shd = 'FFF176';
    if (t === 'A' && el.getAttribute('href')) q.href = el.getAttribute('href');
    if (st.color) q.color = colorOf(st.color) || q.color;
    if (st.backgroundColor) { const c = colorOf(st.backgroundColor); if (c) q.shd = c; }
    if (st.fontFamily) q.font = firstFamily(st.fontFamily);
    if (st.fontSize) { const hp = halfPts(st.fontSize); if (hp) q.size = hp; }
    if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) q.b = true;
    if (st.fontStyle === 'italic') q.i = true;
    return q;
  }

  function rprXml(p) {
    const x = [];
    if (p.href) x.push('<w:rStyle w:val="Hyperlink"/>');
    if (p.font) x.push(`<w:rFonts w:ascii="${esc(p.font)}" w:hAnsi="${esc(p.font)}" w:cs="${esc(p.font)}"/>`);
    if (p.b) x.push('<w:b/>');
    if (p.i) x.push('<w:i/>');
    if (p.s) x.push('<w:strike/>');
    if (p.color) x.push(`<w:color w:val="${p.color}"/>`);
    if (p.size) x.push(`<w:sz w:val="${p.size}"/><w:szCs w:val="${p.size}"/>`);
    if (p.shd) x.push(`<w:shd w:val="clear" w:color="auto" w:fill="${p.shd}"/>`);
    if (p.u) x.push('<w:u w:val="single"/>');
    if (p.sup) x.push('<w:vertAlign w:val="superscript"/>');
    if (p.sub) x.push('<w:vertAlign w:val="subscript"/>');
    return x.length ? `<w:rPr>${x.join('')}</w:rPr>` : '';
  }

  function textRun(text, p, ctx) {
    let t = String(text).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
    if (!p.pre) t = t.replace(/\s*\n\s*/g, ' ');
    let body = '';
    t.split('\n').forEach((line, i) => {
      if (i) body += '<w:br/>';
      line.split('\t').forEach((s, j) => {
        if (j) body += '<w:tab/>';
        if (s) body += `<w:t xml:space="preserve">${esc(s)}</w:t>`;
      });
    });
    if (!body) return '';
    const run = `<w:r>${rprXml(p)}${body}</w:r>`;
    if (!p.href) return run;
    let rid = ctx.links.get(p.href);
    if (!rid) {
      rid = `rIdLink${ctx.links.size + 1}`;
      ctx.links.set(p.href, rid);
    }
    return `<w:hyperlink r:id="${rid}" w:history="1">${run}</w:hyperlink>`;
  }

  function imageXml(img, ctx) {
    const meta = ctx.imgs.get(img);
    if (!meta) return '';
    const shown = parseFloat(img.style.width) || Number(img.getAttribute('width')) || meta.w;
    const maxPx = ctx.page.textPx;
    const wPx = Math.min(shown, maxPx);
    const hPx = (meta.h / meta.w) * wPx;
    const cx = Math.round(wPx * EMU);
    const cy = Math.round(hPx * EMU);
    const n = ctx.media.length + 1;
    const rid = `rIdImg${n}`;
    const name = `image${n}.${meta.ext}`;
    ctx.media.push({ name, data: meta.bytes, rid, ext: meta.ext });
    const id = n;
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Image ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }

  // Contenu inline d'un bloc : texte, mise en forme, liens, images, sauts de ligne
  function inlineXml(nodes, p, ctx) {
    let out = '';
    for (const n of nodes) {
      if (n.nodeType === 3) { out += textRun(n.nodeValue, p, ctx); continue; }
      if (n.nodeType !== 1) continue;
      const t = n.tagName;
      if (t === 'BR') { out += '<w:r><w:br/></w:r>'; continue; }
      if (t === 'IMG') { out += imageXml(n, ctx); continue; }
      if (t === 'SCRIPT' || t === 'STYLE' || t === 'BUTTON' || t === 'INPUT') continue;
      out += inlineXml([...n.childNodes], propsOf(n, p), ctx);
    }
    return out;
  }

  const styleOf = (el) => {
    if (HEAD[el.tagName]) return HEAD[el.tagName];
    if (el.tagName === 'BLOCKQUOTE') return 'Quote';
    if (el.tagName === 'PRE') return 'Code';
    if (el.classList && el.classList.contains('caption')) return 'Caption';
    return null;
  };

  const ALIGN = { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', justify: 'both' };

  // Un paragraphe : propriétés du bloc (style, alignement, espacements, retrait) + contenu inline
  function paraXml(el, nodes, ctx, o = {}) {
    const pPr = [];
    const style = o.style !== undefined ? o.style : (el ? styleOf(el) : null);
    if (style) pPr.push(`<w:pStyle w:val="${style}"/>`);
    if (o.num) pPr.push(`<w:numPr><w:ilvl w:val="${o.num.ilvl}"/><w:numId w:val="${o.num.numId}"/></w:numPr>`);
    if (o.border) pPr.push('<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="A6A6A6"/></w:pBdr>');
    if (el && el.style) {
      const st = el.style;
      let sp = '';
      if (st.marginTop && lenTw(st.marginTop) !== null) sp += ` w:before="${lenTw(st.marginTop)}"`;
      if (st.marginBottom && lenTw(st.marginBottom) !== null) sp += ` w:after="${lenTw(st.marginBottom)}"`;
      if (st.lineHeight && /^\d+(\.\d+)?$/.test(st.lineHeight)) sp += ` w:line="${Math.round(parseFloat(st.lineHeight) * 240)}" w:lineRule="auto"`;
      if (sp) pPr.push(`<w:spacing${sp}/>`);
      const left = lenTw(st.marginLeft) || lenTw(st.paddingLeft);
      if (left && !o.num) pPr.push(`<w:ind w:left="${left}"/>`);
    }
    if (o.ind) pPr.push(`<w:ind w:left="${o.ind}"/>`);
    const al = el && ((el.style && ALIGN[el.style.textAlign]) || ALIGN[el.getAttribute && el.getAttribute('align')]);
    if (al) pPr.push(`<w:jc w:val="${al}"/>`);
    const base = { ...(o.props || {}) };
    if (el && el.tagName === 'PRE') base.pre = true;
    const onlyBreaks = nodes.every((n) => (n.nodeType === 3 ? n.nodeValue.trim() === '' : n.nodeType === 1 && n.tagName === 'BR'));
    const inner = onlyBreaks ? '' : inlineXml(nodes, base, ctx);
    const ppr = pPr.length ? `<w:pPr>${pPr.join('')}</w:pPr>` : '';
    return inner ? `<w:p>${ppr}${inner}</w:p>` : `<w:p>${ppr}</w:p>`;
  }

  const hasBlockChild = (el) =>
    [...el.children].some((c) => BLOCK.has(c.tagName) || c.classList.contains('page-break') || c.classList.contains('toc'));

  // Suite de blocs d'un conteneur ; les nœuds inline consécutifs deviennent un paragraphe
  function blocksXml(el, ctx, base = {}) {
    let out = '';
    let buf = [];
    const flush = () => {
      if (buf.length) out += paraXml(null, buf, ctx, { props: base });
      buf = [];
    };
    for (const node of el.childNodes) {
      if (node.nodeType === 3) {
        if (!buf.length && node.nodeValue.trim() === '') continue;
        buf.push(node);
        continue;
      }
      if (node.nodeType !== 1) continue;
      const t = node.tagName;
      if (node.classList.contains('page-break')) { flush(); out += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'; continue; }
      if (node.classList.contains('toc')) { flush(); out += tocXml(node, ctx); continue; }
      if (t === 'UL' || t === 'OL') { flush(); out += listXml(node, 0, null, ctx, base); continue; }
      if (t === 'TABLE') { flush(); out += tableXml(node, ctx, base); continue; }
      if (t === 'HR') { flush(); out += paraXml(null, [], ctx, { border: true }); continue; }
      if (BLOCK.has(t) && !['LI'].includes(t)) {
        flush();
        if (hasBlockChild(node) && t !== 'PRE') out += blocksXml(node, ctx, { ...base, ...propsOf(node, {}) });
        else out += paraXml(node, [...node.childNodes], ctx, { props: { ...base } });
        continue;
      }
      buf.push(node);
    }
    flush();
    return out;
  }

  // Liste : les éléments <li> deviennent des paragraphes numérotés. Un enfant qui n'est pas un <li>
  // (texte, titre, paragraphe créés par l'éditeur dans une liste) est exporté comme un bloc ordinaire.
  function listXml(el, depth, parent, ctx, base = {}) {
    const type = el.tagName === 'OL' ? 'ol' : 'ul';
    let numId;
    if (parent && parent.type === type) numId = parent.numId;
    else if (type === 'ul') numId = 1;
    else {
      numId = ctx.nextNum++;
      ctx.nums.push({ numId, start: Math.max(1, Number(el.getAttribute('start')) || 1) });
    }
    const cur = { type, numId };
    const checkList = el.classList.contains('check');
    let out = '';
    for (const child of [...el.childNodes]) {
      if (child.nodeType === 1 && (child.tagName === 'UL' || child.tagName === 'OL')) {
        out += listXml(child, depth + 1, cur, ctx, base);
        continue;
      }
      if (child.nodeType !== 1 || child.tagName !== 'LI') {
        if (child.nodeType === 3 && !child.nodeValue.trim()) continue;
        out += blocksXml({ childNodes: [child] }, ctx, base);
        continue;
      }
      const li = child;
      const inline = [];
      const subs = [];
      for (const n of li.childNodes) {
        if (n.nodeType === 1 && (n.tagName === 'UL' || n.tagName === 'OL')) subs.push(n);
        else inline.push(n);
      }
      if (checkList || li.classList.contains('check')) {
        const done = li.classList.contains('done');
        const mark = { nodeType: 3, nodeValue: `${done ? '☑' : '☐'} ` };
        out += paraXml(li, [mark, ...inline], ctx, { style: 'ListParagraph', ind: 360 * (depth + 1), props: { ...base } });
      } else {
        out += paraXml(li, inline, ctx, { style: 'ListParagraph', num: { ilvl: Math.min(depth, 8), numId }, props: { ...base } });
      }
      for (const s2 of subs) out += listXml(s2, depth + 1, cur, ctx, base);
    }
    return out;
  }

  function tocXml(el, ctx) {
    ctx.hasToc = true;
    const title = (el.querySelector('.toc-title') || {}).textContent || 'Table des matières';
    const items = [...el.querySelectorAll('li')].map((li) => ({
      text: li.textContent.trim(),
      level: Math.min(3, Math.max(1, Number(li.dataset.level) || 1)),
    }));
    if (!items.length) items.push({ text: 'Aucun titre pour le moment', level: 1 });
    let xml = `<w:p><w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>${textRun(title, {}, ctx)}</w:p>`;
    items.forEach((it, i) => {
      let runs = '';
      if (i === 0) {
        runs += '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>';
      }
      runs += textRun(it.text, {}, ctx);
      if (i === items.length - 1) runs += '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
      xml += `<w:p><w:pPr><w:pStyle w:val="TOC${it.level}"/></w:pPr>${runs}</w:p>`;
    });
    return xml;
  }

  function tableXml(el, ctx, base = {}) {
    const rows = [...el.querySelectorAll('tr')].filter((tr) => tr.closest('table') === el);
    if (!rows.length) return '';
    const cols = Math.max(1, ...rows.map((tr) => [...tr.children].reduce((s, c) => s + (Number(c.colSpan) || 1), 0)));
    const cw = Math.max(400, Math.floor(ctx.page.textW / cols));
    const bv = el.classList.contains('nob') ? 'none' : 'single';
    const bd = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
      .map((s) => `<w:${s} w:val="${bv}" w:sz="4" w:space="0" w:color="A6A6A6"/>`).join('');
    let xml = `<w:tbl><w:tblPr><w:tblW w:w="${cw * cols}" w:type="dxa"/><w:tblBorders>${bd}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${Array.from({ length: cols }, () => `<w:gridCol w:w="${cw}"/>`).join('')}</w:tblGrid>`;
    for (const tr of rows) {
      const header = !!tr.closest('thead');
      let cells = '';
      for (const td of tr.children) {
        if (td.tagName !== 'TD' && td.tagName !== 'TH') continue;
        const span = Math.max(1, Number(td.colSpan) || 1);
        const bg = colorOf(td.style.backgroundColor) || (td.tagName === 'TH' || header ? 'DCE6FF' : null);
        const tcPr = `<w:tcW w:w="${cw * span}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${bg ? `<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>` : ''}`;
        const inner = blocksXml(td, ctx, { ...base, ...(td.tagName === 'TH' || header ? { b: true } : {}) });
        cells += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner || '<w:p/>'}</w:tc>`;
      }
      xml += `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cells}</w:tr>`;
    }
    return `${xml}</w:tbl><w:p/>`;
  }

  /* ---------- Parties du package ---------- */
  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${NS}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="fr-FR" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3A93"/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="280" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3A93"/><w:sz w:val="30"/><w:szCs w:val="30"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="220" w:after="80"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3A93"/><w:sz w:val="25"/><w:szCs w:val="25"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading4"><w:name w:val="heading 4"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="3"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="heading 5"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="180" w:after="60"/><w:outlineLvl w:val="4"/></w:pPr><w:rPr><w:i/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading6"><w:name w:val="heading 6"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="5"/></w:pPr><w:rPr><w:i/><w:color w:val="4A4F6B"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:spacing w:before="160" w:after="160"/><w:ind w:left="720" w:right="720"/></w:pPr><w:rPr><w:i/><w:color w:val="4A4F6B"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/><w:spacing w:after="120" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="35"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:spacing w:after="200"/></w:pPr><w:rPr><w:i/><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="60"/><w:ind w:left="720"/></w:pPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3A93"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="TOC2"><w:name w:val="toc 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/><w:ind w:left="220"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="TOC3"><w:name w:val="toc 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/><w:ind w:left="440"/></w:pPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
</w:styles>`;

  function numberingXml(nums) {
    const bulletText = ['•', '◦', '▪'];
    const fmts = ['decimal', 'lowerLetter', 'lowerRoman'];
    let abs0 = '';
    let abs1 = '';
    for (let l = 0; l < 9; l++) {
      abs0 += `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${bulletText[l % 3]}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr></w:lvl>`;
      abs1 += `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${fmts[l % 3]}"/><w:lvlText w:val="%${l + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr></w:lvl>`;
    }
    const overrides = nums.map((n) => `<w:num w:numId="${n.numId}"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="${n.start}"/></w:lvlOverride></w:num>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${abs0}</w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${abs1}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>${overrides}</w:numbering>`;
  }

  /**
   * Construit le .docx à partir de l'élément racine du document.
   * opts : { title, size: 'A4'|'Letter', orient: 'portrait'|'landscape', margin: 'normal'|'narrow'|'wide' }
   */
  async function build(root, opts = {}) {
    if (!window.JSZip) throw new Error('bibliothèque ZIP manquante');
    const [pw0, ph0] = PAGE[opts.size] || PAGE.A4;
    const landscape = opts.orient === 'landscape';
    const pw = landscape ? ph0 : pw0;
    const ph = landscape ? pw0 : ph0;
    const [t, r, b, l] = MARGINS[opts.margin] || MARGINS.normal;
    const page = { w: pw, h: ph, t, r, b, l, textW: pw - l - r, textPx: Math.floor((pw - l - r) / TW) };
    const ctx = {
      imgs: await prepareImages(root), media: [], links: new Map(), nums: [], nextNum: 2, page, hasToc: false,
    };
    const body = blocksXml(root, ctx) || '<w:p/>';
    const sect = `<w:sectPr><w:pgSz w:w="${pw}" w:h="${ph}"${landscape ? ' w:orient="landscape"' : ''}/><w:pgMar w:top="${t}" w:right="${r}" w:bottom="${b}" w:left="${l}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
    const doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`;

    const rels = [
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
      ...ctx.media.map((m) => `<Relationship Id="${m.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.name}"/>`),
      ...[...ctx.links].map(([href, rid]) => `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${esc(href)}" TargetMode="External"/>`),
    ];
    const settings = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings ${NS}><w:defaultTabStop w:val="708"/><w:characterSpacingControl w:val="doNotCompress"/>${ctx.hasToc ? '<w:updateFields w:val="true"/>' : ''}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;
    const now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
    const core = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${esc(opts.title || 'Document')}</dc:title><dc:creator>Calame</dc:creator><cp:lastModifiedBy>Calame</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`;
    const app = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Calame (DaSilva129)</Application></Properties>';
    const types = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`;
    const pkgRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`;

    const zip = new window.JSZip();
    zip.file('[Content_Types].xml', types, { createFolders: false });
    zip.file('_rels/.rels', pkgRels, { createFolders: false });
    zip.file('word/document.xml', doc, { createFolders: false });
    zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`, { createFolders: false });
    zip.file('word/styles.xml', STYLES, { createFolders: false });
    zip.file('word/numbering.xml', numberingXml(ctx.nums), { createFolders: false });
    zip.file('word/settings.xml', settings, { createFolders: false });
    zip.file('docProps/core.xml', core, { createFolders: false });
    zip.file('docProps/app.xml', app, { createFolders: false });
    for (const m of ctx.media) zip.file(`word/media/${m.name}`, m.data, { createFolders: false });
    return zip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
    });
  }

  window.CalameDocx = { build, colorOf, lenTw };
})();
