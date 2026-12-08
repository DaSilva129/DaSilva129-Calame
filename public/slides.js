/* Calame · lecteur PowerPoint (.pptx) : lecture fidèle des diapositives (textes, puces, formes, images,
 * tableaux, fonds, thèmes et modèles), miniatures, plan, recherche, notes du présentateur, diaporama
 * plein écran et impression. Tout se passe dans le navigateur : le fichier n'est jamais envoyé au serveur.
 *
 * Principe : une diapositive est reconstruite en HTML à sa taille native (1 px = 9 525 EMU, soit 96 dpi),
 * puis agrandie ou réduite avec la propriété CSS zoom. Les formes sont positionnées en absolu. */
Calame.use((api) => {
  'use strict';
  const { $, ico, S, status, toast } = api;
  const host = $('#slides');
  const EMU = 9525;          // EMU par pixel (96 dpi)
  const PT = 4 / 3;          // pixels par point
  const DEF_SZ = 1800;       // taille par défaut : 18 pt (en centièmes de point)
  const ZOOMS = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3];
  const ALGN = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify', justLow: 'justify' };
  const PRST_COLOR = { black: '#000000', white: '#ffffff' };
  const CLR_DEFAULT_MAP = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };

  const R = {
    deck: null, name: '', urls: [], zoomMode: 'w', zoom: 1, cur: 0,
    present: false, pIdx: 0, hits: [], hitI: -1, hitQ: '', thIO: null, side: null, notesOn: false,
  };

  /* ---------- Outils XML ---------- */
  const el = (tag, cls) => { const e = document.createElement(tag); if (cls) e.className = cls; return e; };
  const svgEl = (tag, attrs = {}) => {
    const e = document.createElementNS('http://www.w3.org/2000/svg', tag);
    for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
    return e;
  };
  const parseXml = (s) => {
    const doc = new DOMParser().parseFromString(s, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('XML illisible');
    return doc.documentElement;
  };
  const kids = (node, name) => (node ? Array.from(node.children).filter((c) => c.localName === name) : []);
  const kid = (node, name) => { if (!node) return null; for (const c of node.children) if (c.localName === name) return c; return null; };
  const at = (node, name, def = null) => { const v = node ? node.getAttribute(name) : null; return v === null ? def : v; };
  const nat = (node, name) => { if (!node) return null; const v = parseFloat(node.getAttribute(name)); return Number.isFinite(v) ? v : null; };
  const byName = (root, name) => (root ? root.getElementsByTagNameNS('*', name)[0] || null : null);
  const dirOf = (p) => p.slice(0, p.lastIndexOf('/') + 1);
  function join(base, rel) {
    if (rel.startsWith('/')) return rel.slice(1);
    const out = [];
    for (const seg of (base + rel).split('/')) {
      if (seg === '..') out.pop();
      else if (seg && seg !== '.') out.push(seg);
    }
    return out.join('/');
  }
  // Première valeur définie dans une liste de sources, par ordre de priorité
  function pickFirst(list, fn) {
    for (const e of list) {
      if (!e) continue;
      const v = fn(e);
      if (v !== undefined && v !== null) return v;
    }
    return undefined;
  }

  /* ---------- Couleurs ---------- */
  const hexRgb = (h) => {
    const n = parseInt(String(h).replace('#', ''), 16);
    return Number.isFinite(n) ? [(n >> 16) & 255, (n >> 8) & 255, n & 255] : [0, 0, 0];
  };
  function rgbToHsl([r, g, b]) {
    r /= 255; g /= 255; b /= 255;
    const max = Math.max(r, g, b);
    const min = Math.min(r, g, b);
    let h = 0;
    let s = 0;
    const l = (max + min) / 2;
    if (max !== min) {
      const d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (max === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    return [h, s, l];
  }
  function hslToRgb([h, s, l]) {
    if (s === 0) { const v = Math.round(l * 255); return [v, v, v]; }
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    const f = (t) => {
      let x = t;
      if (x < 0) x += 1;
      if (x > 1) x -= 1;
      if (x < 1 / 6) return p + (q - p) * 6 * x;
      if (x < 1 / 2) return q;
      if (x < 2 / 3) return p + (q - p) * (2 / 3 - x) * 6;
      return p;
    };
    return [f(h + 1 / 3), f(h), f(h - 1 / 3)].map((v) => Math.round(v * 255));
  }

  // Couleur d'un élément (srgbClr, schemeClr, sysClr…) avec ses modifications (luminosité, teinte, transparence)
  const toLin = (c) => Math.pow(c / 255, 2.2);
  const toSrgb = (l) => 255 * Math.pow(Math.max(0, Math.min(1, l)), 1 / 2.2);
  function colorFrom(holder, env) {
    if (!holder) return undefined;
    const e = Array.from(holder.children).find((c) => ['srgbClr', 'schemeClr', 'sysClr', 'prstClr'].includes(c.localName));
    if (!e) return undefined;
    let base;
    if (e.localName === 'srgbClr') base = `#${e.getAttribute('val')}`;
    else if (e.localName === 'sysClr') base = `#${e.getAttribute('lastClr') || '000000'}`;
    else if (e.localName === 'prstClr') base = PRST_COLOR[e.getAttribute('val')] || '#000000';
    else {
      const name = e.getAttribute('val');
      const key = (env.clrMap && env.clrMap[name]) || CLR_DEFAULT_MAP[name] || name;
      base = env.theme.colors[key];
      if (!base) return undefined;
    }
    let rgb = hexRgb(base);
    let alpha = 1;
    let lumMod = null;
    let lumOff = null;
    let shade = null;
    let tint = null;
    for (const m of e.children) {
      const v = nat(m, 'val');
      if (v === null) continue;
      if (m.localName === 'lumMod') lumMod = v / 100000;
      else if (m.localName === 'lumOff') lumOff = v / 100000;
      else if (m.localName === 'alpha') alpha = v / 100000;
      else if (m.localName === 'shade') shade = v / 100000;
      else if (m.localName === 'tint') tint = v / 100000;
    }
    if (shade !== null) rgb = rgb.map((x) => toSrgb(toLin(x) * shade));
    if (tint !== null) rgb = rgb.map((x) => toSrgb(toLin(x) * tint + (1 - tint)));
    if (lumMod !== null || lumOff !== null) {
      const [h, s, l] = rgbToHsl(rgb.map((x) => Math.round(x)));
      rgb = hslToRgb([h, s, Math.min(1, Math.max(0, l * (lumMod ?? 1) + (lumOff ?? 0)))]);
    }
    return `rgba(${Math.round(rgb[0])}, ${Math.round(rgb[1])}, ${Math.round(rgb[2])}, ${alpha})`;
  }

  /* ---------- Thème, modèle, mise en page : lecture des fichiers ---------- */
  function readTheme(root) {
    const colors = {};
    const fonts = { major: '', minor: '' };
    const scheme = byName(root, 'clrScheme');
    if (scheme) {
      for (const c of scheme.children) {
        const s = byName(c, 'srgbClr');
        const sys = byName(c, 'sysClr');
        if (s) colors[c.localName] = `#${s.getAttribute('val')}`;
        else if (sys) colors[c.localName] = `#${sys.getAttribute('lastClr') || '000000'}`;
      }
    }
    const fs = byName(root, 'fontScheme');
    if (fs) {
      fonts.major = at(byName(byName(fs, 'majorFont'), 'latin'), 'typeface', '');
      fonts.minor = at(byName(byName(fs, 'minorFont'), 'latin'), 'typeface', '');
    }
    return { colors, fonts };
  }

  const phOf = (sp) => { const nv = kid(sp, 'nvSpPr'); return kid(kid(nv, 'nvPr'), 'ph'); };
  const treeOf = (part) => (part ? kid(kid(part.root, 'cSld'), 'spTree') : null);
  // Formes d'un modèle ou d'une mise en page dont un placeholder hérite (le premier trouvé l'emporte pour la position)
  function findInherit(trees, ph) {
    const t = at(ph, 'type', 'obj');
    const idx = at(ph, 'idx');
    const found = [];
    for (const tree of trees) {
      if (!tree) continue;
      for (const sp of kids(tree, 'sp')) {
        const p = phOf(sp);
        if (!p) continue;
        const pi = at(p, 'idx');
        const same = idx !== null && pi !== null ? idx === pi : at(p, 'type', 'obj') === t;
        if (same) { found.push(sp); break; }
      }
    }
    return found;
  }

  /* ---------- Chargement du fichier ---------- */
  async function loadDeck(file) {
    await api.loadScript('/vendor/jszip.min.js');
    const zip = await window.JSZip.loadAsync(await file.arrayBuffer());
    const read = (p) => (zip.file(p) ? zip.file(p).async('string') : Promise.resolve(null));
    const relsOf = async (p) => {
      const rp = `${dirOf(p)}_rels/${p.slice(dirOf(p).length)}.rels`;
      const s = await read(rp);
      const map = {};
      if (!s) return map;
      for (const r of parseXml(s).children) {
        const target = r.getAttribute('TargetMode') === 'External' ? null : join(dirOf(p), r.getAttribute('Target') || '');
        map[r.getAttribute('Id')] = { type: r.getAttribute('Type') || '', target };
      }
      return map;
    };
    const cache = new Map();
    async function part(p) {
      if (!p) return null;
      if (!cache.has(p)) {
        const s = await read(p);
        cache.set(p, s ? { path: p, root: parseXml(s), rels: await relsOf(p) } : null);
      }
      return cache.get(p);
    }
    const relOf = (pt, suffix) => {
      if (!pt) return null;
      const r = Object.values(pt.rels).find((x) => x.type.endsWith(suffix));
      return r ? r.target : null;
    };

    const pres = await part('ppt/presentation.xml');
    if (!pres) throw new Error('fichier PowerPoint incomplet');
    const sz = kid(pres.root, 'sldSz');
    const W = nat(sz, 'cx') || 9144000;
    const H = nat(sz, 'cy') || 6858000;
    const dflt = kid(pres.root, 'defaultTextStyle');
    const slidePaths = kids(kid(pres.root, 'sldIdLst'), 'sldId')
      .map((s) => pres.rels[at(s, 'r:id')] && pres.rels[at(s, 'r:id')].target)
      .filter(Boolean);
    if (!slidePaths.length) throw new Error('aucune diapositive trouvée');

    const themes = new Map();
    async function themeOf(mas) {
      const tp = relOf(mas, '/theme');
      if (!tp) return { colors: {}, fonts: { major: '', minor: '' } };
      if (!themes.has(tp)) {
        const t = await part(tp);
        themes.set(tp, t ? readTheme(t.root) : { colors: {}, fonts: { major: '', minor: '' } });
      }
      return themes.get(tp);
    }
    async function notesText(p) {
      const n = await part(p);
      if (!n) return '';
      const lines = [];
      for (const sp of kids(treeOf(n), 'sp')) {
        const ph = phOf(sp);
        if (!ph || !['body', 'obj'].includes(at(ph, 'type', 'obj'))) continue;
        for (const para of kids(kid(sp, 'txBody'), 'p')) lines.push(textOf(para));
      }
      return lines.join('\n').trim();
    }

    const slides = [];
    for (const sp of slidePaths) {
      const sl = await part(sp);
      if (!sl) continue;
      const lay = await part(relOf(sl, '/slideLayout'));
      const mas = await part(relOf(lay, '/slideMaster'));
      slides.push({
        sl, lay, mas, theme: await themeOf(mas),
        notes: await notesText(relOf(sl, '/notesSlide')),
      });
    }
    if (!slides.length) throw new Error('aucune diapositive lisible');

    // Images : une URL de blob par fichier image référencé (libérées à la fermeture)
    const mediaUrls = new Map();
    const mimeOf = (t) => {
      const ext = t.split('.').pop().toLowerCase();
      return { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' }[ext] || 'application/octet-stream';
    };
    for (const p of cache.values()) {
      if (!p) continue;
      for (const r of Object.values(p.rels)) {
        if (!r.type.endsWith('/image') || !r.target || mediaUrls.has(r.target) || !zip.file(r.target)) continue;
        const bytes = await zip.file(r.target).async('uint8array');
        const url = URL.createObjectURL(new Blob([bytes], { type: mimeOf(r.target) }));
        mediaUrls.set(r.target, url);
      }
    }
    const media = (t) => mediaUrls.get(t) || null;

    return { W, H, dflt, slides, media, urls: [...mediaUrls.values()] };
  }

  /* ---------- Propriétés de texte (héritage : direct → placeholder → modèle → défaut) ---------- */
  function textOf(p) {
    return Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('');
  }
  const resolveFace = (face, env) => (face === '+mn-lt' ? env.theme.fonts.minor : face === '+mj-lt' ? env.theme.fonts.major : face);
  const familyCss = (name) => {
    const n = String(name || '').replace(/["\\]/g, '').trim();
    const base = 'Calibri, Carlito, "Segoe UI", Arial, sans-serif';
    return n ? `"${n}", ${base}` : base;
  };
  function styleFor(ph, styles) {
    if (!ph) return styles.other;
    const t = at(ph, 'type', 'obj');
    if (t === 'title' || t === 'ctrTitle') return styles.title;
    if (['body', 'subTitle', 'obj'].includes(t)) return styles.body;
    return styles.other;
  }
  // Niveaux de paragraphe, du plus prioritaire au moins prioritaire
  function lvlChain(c, lvl) {
    const tag = `lvl${lvl + 1}pPr`;
    const explicit = c.inh.map((sp) => kid(kid(kid(sp, 'txBody'), 'lstStyle'), tag)).filter(Boolean);
    const out = [...explicit, kid(c.styleEl, tag), kid(c.env.dflt, tag)].filter(Boolean);
    out.explicitN = explicit.length;
    return out;
  }
  function runProps(rPr, chain, c) {
    const n = chain.explicitN ?? chain.length;
    const explicitList = [rPr, ...chain.slice(0, n).map((e) => kid(e, 'defRPr'))].filter(Boolean);
    const styleList = chain.slice(n).map((e) => kid(e, 'defRPr')).filter(Boolean);
    const list = [...explicitList, ...styleList];
    const pick = (fn) => pickFirst(list, fn);
    const size = (pick((e) => nat(e, 'sz')) ?? DEF_SZ) * c.fontScale;
    const b = pick((e) => at(e, 'b'));
    const it = pick((e) => at(e, 'i'));
    const u = pick((e) => at(e, 'u'));
    const st = pick((e) => at(e, 'strike'));
    const cap = pick((e) => at(e, 'cap'));
    const face = pick((e) => { const lt = kid(e, 'latin'); return lt ? at(lt, 'typeface') : undefined; });
    const colorFn = (e) => colorFrom(kid(e, 'solidFill'), c.env);
    const color = pickFirst(explicitList, colorFn) ?? c.styleColor ?? pickFirst(styleList, colorFn) ?? c.defColor;
    const baseline = pick((e) => nat(e, 'baseline')) || 0;
    return {
      size,
      bold: b === '1' || b === 'true',
      italic: it === '1' || it === 'true',
      underline: !!u && u !== 'none',
      strike: !!st && st !== 'noStrike',
      cap: cap === 'all',
      color,
      font: familyCss(resolveFace(face, c.env) || c.defFont),
      baseline,
    };
  }
  function applyRun(s, rp) {
    s.style.fontSize = `${(rp.size / 100) * PT}px`;
    if (rp.bold) s.style.fontWeight = '700';
    if (rp.italic) s.style.fontStyle = 'italic';
    const deco = [];
    if (rp.underline) deco.push('underline');
    if (rp.strike) deco.push('line-through');
    if (deco.length) s.style.textDecoration = deco.join(' ');
    s.style.color = rp.color;
    s.style.fontFamily = rp.font;
    if (rp.baseline) {
      s.style.verticalAlign = rp.baseline > 0 ? 'super' : 'sub';
      s.style.fontSize = `${(rp.size / 100) * PT * 0.66}px`;
    }
  }

  // Puces : { ch } pour un caractère, { num: true } pour une numérotation, null sinon
  function bulletOf(pPr, chain) {
    const v = pickFirst([pPr, ...chain], (e) => {
      if (kid(e, 'buNone')) return 'none';
      const ch = kid(e, 'buChar');
      if (ch) return { ch: ch.getAttribute('char') || '•' };
      if (kid(e, 'buAutoNum')) return { num: true };
      return undefined;
    });
    return v && v !== 'none' ? v : null;
  }

  // Un paragraphe : alignement, retraits, interligne, puces, puis les morceaux de texte
  function paraEl(p, chain, c, bu, n) {
    const pPr = kid(p, 'pPr');
    const pick = (fn) => pickFirst([pPr, ...chain], fn);
    const e = el('div', 'p');
    const algn = pick((x) => at(x, 'algn'));
    if (algn) e.style.textAlign = ALGN[algn] || 'left';
    const marL = pick((x) => nat(x, 'marL'));
    if (marL !== undefined) e.style.marginLeft = `${marL / EMU}px`;
    const indent = pick((x) => nat(x, 'indent'));
    const ls = pick((x) => {
      const w = kid(x, 'lnSpc');
      if (!w) return undefined;
      const pc = kid(w, 'spcPct');
      if (pc) return { pct: (nat(pc, 'val') ?? 100000) / 100000 };
      const pt = kid(w, 'spcPts');
      if (pt) return { pts: (nat(pt, 'val') ?? 0) / 100 };
      return undefined;
    });
    if (ls) e.style.lineHeight = ls.pct !== undefined ? String(Math.max(0.6, ls.pct * 1.2 * c.lnKeep)) : `${ls.pts * PT}px`;
    const spc = (tag) => pick((x) => {
      const w = kid(x, tag);
      const pt = w && kid(w, 'spcPts');
      return pt ? (nat(pt, 'val') ?? 0) / 100 : undefined;
    });
    const sb = spc('spcBef');
    if (sb) e.style.marginTop = `${sb * PT}px`;
    const sa = spc('spcAft');
    if (sa) e.style.marginBottom = `${sa * PT}px`;

    let bullet = null;
    if (bu) {
      e.style.position = 'relative';
      bullet = el('span', 'bu');
      bullet.textContent = bu.num ? `${n}.` : bu.ch;
      bullet.style.left = `${(indent ?? -228600) / EMU}px`;
      e.append(bullet);
    } else if (indent) {
      e.style.textIndent = `${indent / EMU}px`;
    }

    let firstSize = null;
    let firstColor = null;
    for (const node of Array.from(p.children)) {
      if (node.localName === 'r' || node.localName === 'fld') {
        const t = kid(node, 't');
        const text = t ? t.textContent : '';
        if (!text) continue;
        const rp = runProps(kid(node, 'rPr'), chain, c);
        if (firstSize === null) { firstSize = rp.size; firstColor = rp.color; }
        const s = el('span');
        s.textContent = rp.cap ? text.toUpperCase() : text;
        applyRun(s, rp);
        e.append(s);
      } else if (node.localName === 'br') {
        e.append(document.createElement('br'));
      }
    }
    if (!e.childNodes.length) {
      // Paragraphe vide : on garde la hauteur de ligne
      const rp = runProps(kid(p, 'endParaRPr'), chain, c);
      firstSize = rp.size;
      e.style.fontSize = `${(rp.size / 100) * PT}px`;
      e.append(document.createElement('br'));
    }
    if (bullet) {
      if (firstSize !== null) bullet.style.fontSize = `${(firstSize / 100) * PT}px`;
      if (firstColor) bullet.style.color = firstColor;
    }
    return e;
  }

  // Tous les paragraphes d'un corps de texte, avec la numérotation automatique
  function paragraphs(txBody, c) {
    const out = [];
    let num = 0;
    let lastLvl = -1;
    let lastNum = false;
    for (const p of kids(txBody, 'p')) {
      const lvl = Math.max(0, Math.min(8, Math.round(nat(kid(p, 'pPr'), 'lvl') ?? 0)));
      const chain = lvlChain(c, lvl);
      const bu = bulletOf(kid(p, 'pPr'), chain);
      const isNum = !!(bu && bu.num);
      num = isNum && lastNum && lastLvl === lvl ? num + 1 : isNum ? 1 : 0;
      lastNum = isNum;
      lastLvl = lvl;
      out.push(paraEl(p, chain, c, bu, num));
    }
    return out;
  }

  /* ---------- Géométrie et environnement d'une partie du fichier ---------- */
  function parseXfrm(xf) {
    if (!xf) return null;
    const off = kid(xf, 'off');
    const ext = kid(xf, 'ext');
    return {
      x: nat(off, 'x') ?? 0, y: nat(off, 'y') ?? 0,
      w: nat(ext, 'cx') ?? 0, h: nat(ext, 'cy') ?? 0,
      rot: (nat(xf, 'rot') ?? 0) / 60000,
      fh: at(xf, 'flipH') === '1', fv: at(xf, 'flipV') === '1',
    };
  }
  // Transformation : coordonnées de la diapositive = dx + sx × coordonnées de la forme (en EMU)
  function boxOf(xf, T) {
    return {
      l: (T.dx + T.sx * xf.x) / EMU,
      t: (T.dy + T.sy * xf.y) / EMU,
      w: (T.sx * xf.w) / EMU,
      h: (T.sy * xf.h) / EMU,
    };
  }
  function groupT(g, T) {
    const xf = kid(kid(g, 'grpSpPr'), 'xfrm');
    if (!xf) return T;
    const off = kid(xf, 'off');
    const ext = kid(xf, 'ext');
    const chOff = kid(xf, 'chOff');
    const chExt = kid(xf, 'chExt');
    const ox = nat(off, 'x') ?? 0;
    const oy = nat(off, 'y') ?? 0;
    const ew = nat(ext, 'cx') || 0;
    const eh = nat(ext, 'cy') || 0;
    const cx = nat(chOff, 'x') ?? 0;
    const cy = nat(chOff, 'y') ?? 0;
    const cw = nat(chExt, 'cx') || ew || 1;
    const ch = nat(chExt, 'cy') || eh || 1;
    const kx = ew ? ew / cw : 1;
    const ky = eh ? eh / ch : 1;
    return { sx: T.sx * kx, sy: T.sy * ky, dx: T.dx + T.sx * (ox - cx * kx), dy: T.dy + T.sy * (oy - cy * ky) };
  }
  function place(e, r, xf) {
    e.style.left = `${r.l}px`;
    e.style.top = `${r.t}px`;
    e.style.width = `${Math.max(0, r.w)}px`;
    e.style.height = `${Math.max(0, r.h)}px`;
    const tf = [];
    if (xf.rot) tf.push(`rotate(${xf.rot}deg)`);
    if (xf.fh) tf.push('scaleX(-1)');
    if (xf.fv) tf.push('scaleY(-1)');
    if (tf.length) e.style.transform = tf.join(' ');
  }
  function makeEnv(part, deck, theme, map, styles, inherit) {
    return {
      rels: part ? part.rels : {}, theme, clrMap: map, styles, inherit, dflt: deck.dflt, media: deck.media,
    };
  }
  function clrMapOf(mas, sl) {
    const m = {};
    const ovr = sl && kid(sl.root, 'clrMapOvr');
    const cm = (ovr && kid(ovr, 'overrideClrMapping')) || (mas && kid(mas.root, 'clrMap'));
    if (cm) for (const a of cm.attributes) m[a.name] = a.value;
    return m;
  }
  function stylesOf(mas) {
    const tx = mas ? kid(mas.root, 'txStyles') : null;
    return { title: kid(tx, 'titleStyle'), body: kid(tx, 'bodyStyle'), other: kid(tx, 'otherStyle') };
  }
  // Contexte d'un corps de texte : permet de convertir couleurs, polices et paragraphes
  function mkC(env, sp, inh, styleEl, defColor, defFont) {
    return { env, sp, inh, styleEl, defColor, defFont, styleColor: undefined, fontScale: 1, lnKeep: 1 };
  }
  const txtColor = (env) => env.theme.colors[env.clrMap.tx1 || 'dk1'] || '#000000';

  // Remplissage : { css, solid } (solid = couleur unie, réutilisable en SVG)
  function fillSpec(spPr, style, env) {
    if (!spPr || kid(spPr, 'noFill')) return { css: null, solid: null };
    const sf = kid(spPr, 'solidFill');
    if (sf) { const c = colorFrom(sf, env); return { css: c || null, solid: c || null }; }
    const gf = kid(spPr, 'gradFill');
    if (gf) return { css: gradCss(gf, env), solid: null };
    const bf = kid(spPr, 'blipFill');
    if (bf) { const u = imgUrl(bf, env); return { css: u ? `url("${u}") center / cover no-repeat` : null, solid: null }; }
    const fr = kid(style, 'fillRef');
    if (fr && (nat(fr, 'idx') ?? 0) > 0) { const c = colorFrom(fr, env); return { css: c || null, solid: c || null }; }
    return { css: null, solid: null };
  }
  function gradCss(gf, env) {
    const stops = kids(kid(gf, 'gsLst'), 'gs')
      .map((g) => ({ p: (nat(g, 'pos') ?? 0) / 1000, c: colorFrom(g, env) }))
      .filter((s) => s.c);
    if (!stops.length) return null;
    const lin = kid(gf, 'lin');
    const ang = lin ? (nat(lin, 'ang') ?? 0) / 60000 + 90 : 90;
    return `linear-gradient(${ang}deg, ${stops.map((s) => `${s.c} ${s.p}%`).join(', ')})`;
  }
  function imgUrl(holder, env) {
    const blip = kid(holder, 'blip');
    const rel = blip ? env.rels[blip.getAttribute('r:embed')] : null;
    return rel && rel.target ? env.media(rel.target) : null;
  }
  // Bordure : { w (EMU), c, dash } ou null
  function lineSpec(spPr, style, env) {
    const ln = kid(spPr, 'ln');
    if (ln) {
      if (kid(ln, 'noFill')) return null;
      const c = colorFrom(kid(ln, 'solidFill'), env);
      if (!c) return null;
      const pd = kid(ln, 'prstDash');
      const v = pd ? pd.getAttribute('val') : '';
      const dash = /dash/i.test(v) ? 'dashed' : /dot/i.test(v) ? 'dotted' : 'solid';
      return { w: nat(ln, 'w') ?? 12700, c, dash };
    }
    const lr = kid(style, 'lnRef');
    if (lr && (nat(lr, 'idx') ?? 0) > 0) {
      const c = colorFrom(lr, env);
      if (c) return { w: 12700, c, dash: 'solid' };
    }
    return null;
  }
  function applyLine(e, ln) {
    e.style.border = `${Math.max(1, ln.w / EMU)}px ${ln.dash} ${ln.c}`;
  }

  /* ---------- Formes ---------- */
  function pathD(p) {
    const out = [];
    for (const c of p.children) {
      const pts = kids(c, 'pt').map((q) => [nat(q, 'x') ?? 0, nat(q, 'y') ?? 0]);
      switch (c.localName) {
        case 'moveTo': if (pts[0]) out.push(`M${pts[0][0]} ${pts[0][1]}`); break;
        case 'lnTo': if (pts[0]) out.push(`L${pts[0][0]} ${pts[0][1]}`); break;
        case 'cubicBezTo': if (pts.length === 3) out.push(`C${pts.map((q) => q.join(' ')).join(' ')}`); break;
        case 'quadBezTo': if (pts.length === 2) out.push(`Q${pts.map((q) => q.join(' ')).join(' ')}`); break;
        case 'close': out.push('Z'); break;
        default: break; // arcTo : non pris en charge
      }
    }
    return out.join(' ');
  }
  // Réglages d'une forme prédéfinie (guides « adj », « adj1 », « adj2 ») : valeurs entre 0 et 1
  function avValues(geom) {
    const get = {};
    for (const gd of kids(kid(geom, 'avLst'), 'gd')) {
      const v = parseFloat(String(gd.getAttribute('fmla')).split(' ').pop());
      if (Number.isFinite(v)) get[gd.getAttribute('name')] = v / 100000;
    }
    return [get.adj1 ?? get.adj, get.adj2];
  }
  // Tracé d'une forme prédéfinie, en pixels (largeur w, hauteur h)
  function presetPath(prst, w, h, adj) {
    const a = (i, def) => (adj[i] ?? def);
    const sm = Math.min(w, h);
    switch (prst) {
      case 'triangle': return `M${a(0, 0.5) * w} 0 L${w} ${h} L0 ${h} Z`;
      case 'rtTriangle': return `M0 0 L${w} ${h} L0 ${h} Z`;
      case 'diamond': return `M${w / 2} 0 L${w} ${h / 2} L${w / 2} ${h} L0 ${h / 2} Z`;
      case 'rightArrow': case 'leftArrow': {
        const shaft = a(0, 0.5) * h;
        const top = (h - shaft) / 2;
        const hl = a(1, 0.5) * sm;
        if (prst === 'rightArrow') return `M0 ${top} H${w - hl} V0 L${w} ${h / 2} L${w - hl} ${h} V${top + shaft} H0 Z`;
        return `M${w} ${top} H${hl} V0 L0 ${h / 2} L${hl} ${h} V${top + shaft} H${w} Z`;
      }
      case 'chevron': { const d = a(0, 0.5) * sm; return `M0 0 H${w - d} L${w} ${h / 2} L${w - d} ${h} H0 L${d} ${h / 2} Z`; }
      case 'homePlate': { const d = a(0, 0.5) * sm; return `M0 0 H${w - d} L${w} ${h / 2} L${w - d} ${h} H0 Z`; }
      default: return null;
    }
  }
  // Forme dessinée en SVG : remplissage et bordure sur le tracé
  function presetSvg(d, w, h, fill, ln) {
    const svg = svgEl('svg', { class: 'sh-svg', viewBox: `0 0 ${w} ${h}`, preserveAspectRatio: 'none' });
    svg.append(svgEl('path', {
      d,
      fill: fill.solid || 'none',
      stroke: ln ? ln.c : 'none',
      'stroke-width': ln ? Math.max(1, ln.w / EMU) : 0,
      'vector-effect': 'non-scaling-stroke',
    }));
    return svg;
  }
  function customSvg(cust, fill, ln) {
    const svg = svgEl('svg', { class: 'sh-svg', preserveAspectRatio: 'none' });
    const paths = kids(kid(cust, 'pathLst'), 'path');
    const w = nat(paths[0], 'w') || 100;
    const h = nat(paths[0], 'h') || 100;
    svg.setAttribute('viewBox', `0 0 ${w} ${h}`);
    for (const p of paths) {
      const d = pathD(p);
      if (!d) continue;
      svg.append(svgEl('path', {
        d,
        fill: at(p, 'fill') === 'none' ? 'none' : (fill.solid || 'none'),
        stroke: at(p, 'stroke') === '0' || !ln ? 'none' : ln.c,
        'stroke-width': ln ? Math.max(1, ln.w / EMU) : 0,
        'vector-effect': 'non-scaling-stroke',
      }));
    }
    return svg;
  }

  function shapeEl(sp, env, T) {
    const ph = phOf(sp);
    const spPr = kid(sp, 'spPr');
    const inhAll = ph ? findInherit(env.inherit, ph) : [];
    const inh = inhAll[0] || null;
    let xf = parseXfrm(kid(spPr, 'xfrm'));
    if (!xf) for (const s0 of inhAll) { xf = parseXfrm(kid(kid(s0, 'spPr'), 'xfrm')); if (xf) break; }
    if (!xf) return null;
    const txBody = kid(sp, 'txBody');
    const hasText = !!txBody && kids(txBody, 'p').some((p) => textOf(p).trim());
    const style = kid(sp, 'style');
    const fill = fillSpec(spPr, style, env);
    // Un placeholder vide n'apparaît qu'en mode édition : on ne le dessine pas
    if (ph && !hasText && !fill.css) return null;
    const r = boxOf(xf, T);
    const e = el('div', 'sh');
    place(e, r, xf);
    const geom = kid(spPr, 'prstGeom');
    const cust = kid(spPr, 'custGeom');
    const prst = geom ? geom.getAttribute('prst') : null;
    const ln = lineSpec(spPr, style, env);
    const vals = geom ? avValues(geom) : [];
    const trace = prst && !cust ? presetPath(prst, r.w, r.h, vals) : null;
    if (cust) {
      e.append(customSvg(cust, fill, ln));
    } else if (trace) {
      e.append(presetSvg(trace, r.w, r.h, fill, ln));
    } else {
      if (fill.css) e.style.background = fill.css;
      if (prst === 'ellipse') e.style.borderRadius = '50%';
      else if (prst === 'roundRect') {
        // Rayon : guide « adj » (fmla="val 16667" = 16,667 % du petit côté)
        const guide = kids(kid(geom, 'avLst'), 'gd').find((x) => x.getAttribute('name') === 'adj');
        const adj = guide ? parseFloat(String(guide.getAttribute('fmla')).split(' ').pop()) : 16667;
        e.style.borderRadius = `${(adj / 100000) * Math.min(r.w, r.h)}px`;
      }
      if (ln) applyLine(e, ln);
    }
    if (txBody) e.append(textBox(txBody, sp, ph, inhAll, env, style));
    return e;
  }

  // Zone de texte d'une forme : marges internes, ancrage vertical, ajustement automatique
  function textBox(txBody, sp, ph, inhAll, env, style) {
    const bodyPrs = [kid(txBody, 'bodyPr'), ...inhAll.map((s) => kid(kid(s, 'txBody'), 'bodyPr'))].filter(Boolean);
    const bp = (name) => pickFirst(bodyPrs, (x) => (x.hasAttribute(name) ? x.getAttribute(name) : undefined));
    const ins = (name, def) => (pickFirst(bodyPrs, (x) => nat(x, name)) ?? def) / EMU;
    const anchor = bp('anchor') || 't';
    const auto = kid(kid(txBody, 'bodyPr'), 'normAutofit');
    const fontScale = auto ? (nat(auto, 'fontScale') ?? 100000) / 100000 : 1;
    const lnKeep = auto ? 1 - (nat(auto, 'lnSpcReduction') ?? 0) / 100000 : 1;
    const titleLike = ph && ['title', 'ctrTitle'].includes(at(ph, 'type', ''));
    const defFont = titleLike ? env.theme.fonts.major : env.theme.fonts.minor;
    const defColor = colorFrom(kid(style, 'fontRef'), env) || txtColor(env);
    const c = mkC(env, sp, inhAll, styleFor(ph, env.styles), defColor, defFont);
    c.styleColor = colorFrom(kid(style, 'fontRef'), env);
    c.fontScale = fontScale;
    c.lnKeep = lnKeep;
    const tx = el('div', `tx${bp('wrap') === 'none' ? ' nowrap' : ''}`);
    tx.style.left = `${ins('lIns', 91440)}px`;
    tx.style.top = `${ins('tIns', 45720)}px`;
    tx.style.right = `${ins('rIns', 91440)}px`;
    tx.style.bottom = `${ins('bIns', 45720)}px`;
    tx.style.justifyContent = anchor === 'ctr' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start';
    for (const p of paragraphs(txBody, c)) tx.append(p);
    return tx;
  }

  function picEl(pic, env, T) {
    const spPr = kid(pic, 'spPr');
    const xf = parseXfrm(kid(spPr, 'xfrm'));
    if (!xf) return null;
    const r = boxOf(xf, T);
    const bf = kid(pic, 'blipFill');
    const url = bf ? imgUrl(bf, env) : null;
    const e = el('div', 'pic');
    place(e, r, xf);
    const ln = lineSpec(spPr, null, env);
    if (ln) applyLine(e, ln);
    if (!url) { e.textContent = 'Image indisponible'; e.style.color = '#888'; return e; }
    const sr = kid(bf, 'srcRect');
    const l = (nat(sr, 'l') ?? 0) / 100000;
    const t = (nat(sr, 't') ?? 0) / 100000;
    const rr = (nat(sr, 'r') ?? 0) / 100000;
    const b = (nat(sr, 'b') ?? 0) / 100000;
    const fw = r.w / Math.max(0.01, 1 - l - rr);
    const fh = r.h / Math.max(0.01, 1 - t - b);
    const img = el('img');
    img.src = url;
    img.alt = '';
    img.style.left = `${-l * fw}px`;
    img.style.top = `${-t * fh}px`;
    img.style.width = `${fw}px`;
    img.style.height = `${fh}px`;
    e.append(img);
    return e;
  }

  function tableEl(tbl, env, r, xf) {
    const wrap = el('div', 'tbl-wrap');
    place(wrap, r, xf);
    const table = document.createElement('table');
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => nat(g, 'w') ?? 0);
    const total = cols.reduce((a, b) => a + b, 0) || 1;
    const colg = document.createElement('colgroup');
    for (const w of cols) {
      const col = document.createElement('col');
      col.style.width = `${(w / total) * 100}%`;
      colg.append(col);
    }
    table.append(colg);
    const pr = kid(tbl, 'tblPr');
    const firstRow = at(pr, 'firstRow') === '1';
    const band = at(pr, 'bandRow') === '1';
    const accent = env.theme.colors.accent1 || '#4472c4';
    const [ar, ag, ab] = hexRgb(accent);
    const lt1 = env.theme.colors.lt1 || '#ffffff';
    const tbody = document.createElement('tbody');
    kids(tbl, 'tr').forEach((tr, ri) => {
      const row = document.createElement('tr');
      const h = nat(tr, 'h');
      if (h) row.style.height = `${h / EMU}px`;
      for (const tc of kids(tr, 'tc')) {
        if (at(tc, 'hMerge') === '1' || at(tc, 'vMerge') === '1') continue;
        const td = document.createElement('td');
        const gs = nat(tc, 'gridSpan');
        if (gs > 1) td.colSpan = gs;
        const rs = nat(tc, 'rowSpan');
        if (rs > 1) td.rowSpan = rs;
        const tcPr = kid(tc, 'tcPr');
        const head = firstRow && ri === 0;
        const isBand = band && (firstRow ? ri % 2 === 1 : ri % 2 === 0);
        const fillC = colorFrom(kid(tcPr, 'solidFill'), env);
        if (fillC) td.style.background = fillC;
        else if (head) td.style.background = accent;
        else if (isBand) td.style.background = `rgba(${ar}, ${ag}, ${ab}, 0.12)`;
        td.style.border = '1px solid #c4c4c4';
        for (const [tag, prop] of [['lnL', 'borderLeft'], ['lnR', 'borderRight'], ['lnT', 'borderTop'], ['lnB', 'borderBottom']]) {
          const l = kid(tcPr, tag);
          if (!l) continue;
          if (kid(l, 'noFill')) { td.style[prop] = 'none'; continue; }
          const lc = colorFrom(kid(l, 'solidFill'), env);
          if (lc) td.style[prop] = `${Math.max(1, (nat(l, 'w') ?? 12700) / EMU)}px solid ${lc}`;
        }
        const pad = (tag, side) => { const v = nat(tcPr, tag); if (v !== null) td.style[side] = `${v / EMU}px`; };
        pad('marL', 'paddingLeft'); pad('marR', 'paddingRight'); pad('marT', 'paddingTop'); pad('marB', 'paddingBottom');
        const anchor = at(tcPr, 'anchor');
        td.style.verticalAlign = anchor === 'ctr' ? 'middle' : anchor === 'b' ? 'bottom' : 'top';
        const txBody = kid(tc, 'txBody');
        if (txBody) {
          const defColor = head ? lt1 : txtColor(env);
          const c = mkC(env, null, [], env.styles.other, defColor, env.theme.fonts.minor);
          for (const p of paragraphs(txBody, c)) td.append(p);
        }
        row.append(td);
      }
      tbody.append(row);
    });
    table.append(tbody);
    wrap.append(table);
    return wrap;
  }

  function frameEl(gf, env, T) {
    const xf = parseXfrm(kid(gf, 'xfrm'));
    if (!xf) return null;
    const r = boxOf(xf, T);
    const gd = kid(kid(gf, 'graphic'), 'graphicData');
    const uri = at(gd, 'uri', '');
    if (gd && uri.endsWith('/table')) return tableEl(kid(gd, 'tbl'), env, r, xf);
    const e = el('div', 'ph-empty');
    place(e, r, xf);
    e.textContent = uri.includes('chart') ? 'Graphique (aperçu non disponible)'
      : uri.includes('diagram') ? 'SmartArt (aperçu non disponible)' : 'Objet (aperçu non disponible)';
    return e;
  }

  function cxnEl(n, env, T) {
    const spPr = kid(n, 'spPr');
    const xf = parseXfrm(kid(spPr, 'xfrm'));
    if (!xf) return null;
    const r = boxOf(xf, T);
    const ln = lineSpec(spPr, kid(n, 'style'), env) || { w: 12700, c: '#444444', dash: 'solid' };
    const w = Math.max(1, r.w);
    const h = Math.max(1, r.h);
    const svg = svgEl('svg', { class: 'sh-svg', width: w, height: h, viewBox: `0 0 ${w} ${h}`, overflow: 'visible' });
    place(svg, { ...r, w, h }, xf);
    let x1 = xf.fh ? w : 0;
    let x2 = xf.fh ? 0 : w;
    let y1 = xf.fv ? h : 0;
    let y2 = xf.fv ? 0 : h;
    if (r.h < 1) { y1 = 0.5; y2 = 0.5; }
    if (r.w < 1) { x1 = 0.5; x2 = 0.5; }
    const dash = ln.dash === 'dashed' ? '6 4' : ln.dash === 'dotted' ? '2 3' : null;
    const sw = Math.max(1, ln.w / EMU);
    const attrs = { stroke: ln.c, 'stroke-width': sw, 'stroke-linecap': 'round' };
    if (dash) attrs['stroke-dasharray'] = dash;
    svg.append(svgEl('line', { x1, y1, x2, y2, ...attrs }));
    // Pointes de flèche
    const lnEl = kid(spPr, 'ln');
    const arrow = (x, y, from) => {
      const a = Math.atan2(y - from[1], x - from[0]);
      const s = 6 + sw * 3;
      const p1 = [x - s * Math.cos(a - 0.45), y - s * Math.sin(a - 0.45)];
      const p2 = [x - s * Math.cos(a + 0.45), y - s * Math.sin(a + 0.45)];
      svg.append(svgEl('polygon', { points: `${x},${y} ${p1[0]},${p1[1]} ${p2[0]},${p2[1]}`, fill: ln.c }));
    };
    const tail = kid(lnEl, 'tailEnd');
    const head = kid(lnEl, 'headEnd');
    if (tail && tail.getAttribute('type') && tail.getAttribute('type') !== 'none') arrow(x2, y2, [x1, y1]);
    if (head && head.getAttribute('type') && head.getAttribute('type') !== 'none') arrow(x1, y1, [x2, y2]);
    return svg;
  }

  // Un nœud de dessin : forme, image, tableau, groupe ou connecteur
  function renderNode(n, env, T, box, opts) {
    switch (n.localName) {
      case 'sp': {
        if (opts.nonPh && phOf(n)) return;
        const e = shapeEl(n, env, T);
        if (e) box.append(e);
        return;
      }
      case 'pic': { const e = picEl(n, env, T); if (e) box.append(e); return; }
      case 'grpSp': renderTree(n, env, groupT(n, T), box, opts); return;
      case 'graphicFrame': { const e = frameEl(n, env, T); if (e) box.append(e); return; }
      case 'cxnSp': { const e = cxnEl(n, env, T); if (e) box.append(e); return; }
      default: return;
    }
  }
  function renderTree(tree, env, T, box, opts) {
    if (!tree) return;
    for (const n of Array.from(tree.children)) {
      if (n.localName === 'AlternateContent') {
        // Variante de repli (plus simple) si elle existe, sinon le premier choix
        const branch = kid(n, 'Fallback') || kid(n, 'Choice');
        if (branch) for (const c of Array.from(branch.children)) renderNode(c, env, T, box, opts);
      } else {
        renderNode(n, env, T, box, opts);
      }
    }
  }

  function fillCss(holder, env) {
    const sf = kid(holder, 'solidFill');
    if (sf) return colorFrom(sf, env) || null;
    const gf = kid(holder, 'gradFill');
    if (gf) return gradCss(gf, env);
    const bf = kid(holder, 'blipFill');
    if (bf) { const u = imgUrl(bf, env); return u ? `url("${u}") center / cover no-repeat` : null; }
    return null;
  }
  // Fond : diapositive, puis mise en page, puis modèle, sinon blanc
  function bgOf(parts) {
    for (const { part, env } of parts) {
      const bg = part ? kid(kid(part.root, 'cSld'), 'bg') : null;
      if (!bg) continue;
      const css = fillCss(kid(bg, 'bgPr'), env);
      if (css) return css;
      const bgRef = kid(bg, 'bgRef');
      if (bgRef) { const c = colorFrom(bgRef, env); if (c) return c; }
    }
    return '#ffffff';
  }

  // Une diapositive complète : fond, formes du modèle, formes de la mise en page, formes de la diapositive
  function buildSlide(item, deck) {
    const { sl, lay, mas, theme } = item;
    const map = clrMapOf(mas, sl);
    const styles = stylesOf(mas);
    const envS = makeEnv(sl, deck, theme, map, styles, [treeOf(lay), treeOf(mas)]);
    const envL = makeEnv(lay, deck, theme, map, styles, [treeOf(mas)]);
    const envM = makeEnv(mas, deck, theme, map, styles, []);
    const box = el('div', 'sl');
    box.style.width = `${deck.W / EMU}px`;
    box.style.height = `${deck.H / EMU}px`;
    box.style.background = bgOf([{ part: sl, env: envS }, { part: lay, env: envL }, { part: mas, env: envM }]);
    box.style.fontFamily = familyCss(theme.fonts.minor);
    const showLayout = at(sl.root, 'showMasterSp', '1') !== '0';
    const showMaster = showLayout && at(lay ? lay.root : null, 'showMasterSp', '1') !== '0';
    const T = { sx: 1, sy: 1, dx: 0, dy: 0 };
    if (mas && showMaster) renderTree(treeOf(mas), envM, T, box, { nonPh: true });
    if (lay && showLayout) renderTree(treeOf(lay), envL, T, box, { nonPh: true });
    renderTree(treeOf(sl), envS, T, box, { nonPh: false });
    return box;
  }

  // Titre d'une diapositive : le placeholder titre, sinon le premier texte
  function titleOf(item, n) {
    const tree = treeOf(item.sl);
    for (const sp of kids(tree, 'sp')) {
      const ph = phOf(sp);
      if (ph && ['title', 'ctrTitle'].includes(at(ph, 'type', ''))) {
        const t = kids(kid(sp, 'txBody'), 'p').map(textOf).join(' ').trim();
        if (t) return t;
      }
    }
    return `Diapositive ${n}`;
  }

  /* ---------- Interface ---------- */
  function buildUi() {
    host.innerHTML = `
    <div class="sl-bar" role="toolbar" aria-label="Lecteur PowerPoint">
      <button type="button" class="icon-btn" id="sl-side-t" data-tip="Diapositives et plan" aria-label="Afficher ou masquer le panneau latéral">${ico('file')}</button>
      <div class="sl-title">${ico('slides')}<span id="sl-name">Présentation</span></div>
      <span class="sl-spacer"></span>
      <div class="r-group">
        <button type="button" class="icon-btn" id="sl-prev" data-tip="Diapositive précédente (←)" aria-label="Diapositive précédente">${ico('chevron', 'up')}</button>
        <span class="sl-page"><input id="sl-pg" type="number" min="1" aria-label="Numéro de diapositive"> / <span id="sl-tot">0</span></span>
        <button type="button" class="icon-btn" id="sl-next" data-tip="Diapositive suivante (→)" aria-label="Diapositive suivante">${ico('chevron')}</button>
      </div>
      <div class="r-group">
        <button type="button" class="icon-btn" id="sl-zout" data-tip="Zoom arrière (−)" aria-label="Zoom arrière">${ico('minus')}</button>
        <select id="sl-zsel" class="sl-zsel" aria-label="Zoom" data-tip="Zoom">
          <option value="w">Largeur</option><option value="p">Page entière</option>
          <option value="0.5">50 %</option><option value="0.75">75 %</option><option value="1">100 %</option>
          <option value="1.25">125 %</option><option value="1.5">150 %</option><option value="2">200 %</option>
          <option value="custom" hidden>Personnalisé</option>
        </select>
        <button type="button" class="icon-btn" id="sl-zin" data-tip="Zoom avant (+)" aria-label="Zoom avant">${ico('plus')}</button>
      </div>
      <button type="button" class="icon-btn" id="sl-notes-t" data-tip="Notes du présentateur (N)" aria-label="Afficher les notes du présentateur" aria-pressed="false">${ico('note')}</button>
      <div class="r-search">
        ${ico('search')}
        <input id="sl-q" placeholder="Rechercher" aria-label="Rechercher dans la présentation" autocomplete="off" spellcheck="false">
        <span class="r-qn" id="sl-qn"></span>
        <button type="button" class="icon-btn sm" id="sl-qprev" data-tip="Résultat précédent" aria-label="Résultat précédent">${ico('chevron', 'up')}</button>
        <button type="button" class="icon-btn sm" id="sl-qnext" data-tip="Résultat suivant" aria-label="Résultat suivant">${ico('chevron')}</button>
      </div>
      <span class="sl-sep"></span>
      <button type="button" class="btn primary" id="sl-play" data-tip="Lancer le diaporama (F5)">${ico('play')}<span class="lbl">Diaporama</span></button>
      <div class="menu">
        <button type="button" class="icon-btn" id="sl-more" aria-haspopup="menu" aria-expanded="false" aria-label="Plus d’options" data-tip="Plus d’options">${ico('more')}</button>
        <div class="menu-pop r-more-pop" id="sl-more-pop" role="menu" hidden>
          <button type="button" class="menu-item" role="menuitem" id="sl-print-b"><span class="mi-t"><b>Imprimer</b><small>Une diapositive par page</small></span></button>
          <button type="button" class="menu-item" role="menuitem" id="sl-full-b"><span class="mi-t"><b>Plein écran</b><small>Pour lire sans distraction</small></span></button>
          <button type="button" class="menu-item" role="menuitem" id="sl-close2"><span class="mi-t"><b>Fermer le fichier</b></span></button>
        </div>
      </div>
      <button type="button" class="icon-btn" id="sl-close" aria-label="Fermer le fichier" data-tip="Fermer le fichier">${ico('x')}</button>
    </div>
    <div class="sl-body">
      <aside class="sl-side" id="sl-side">
        <div class="r-tabs" role="tablist">
          <button type="button" role="tab" class="on" data-p="thumbs" aria-selected="true">Diapositives</button>
          <button type="button" role="tab" data-p="plan" aria-selected="false">Plan</button>
          <button type="button" role="tab" data-p="results" aria-selected="false">Résultats</button>
        </div>
        <div class="r-panel" id="sl-p-thumbs"></div>
        <div class="r-panel plan" id="sl-p-plan" hidden></div>
        <div class="r-panel" id="sl-p-results" hidden></div>
      </aside>
      <div class="sl-view" id="sl-view"><div class="sl-col" id="sl-col"></div></div>
    </div>
    <aside class="sl-notes" id="sl-notes" hidden aria-label="Notes du présentateur"><h3>Notes du présentateur</h3><p id="sl-notes-txt"></p></aside>
    <div class="sl-present" id="sl-present" hidden></div>`;
  }

  const q = (s) => $(s, host);
  let view;
  let col;
  let side;
  let qIn;
  let presentBox;
  let printBox;

  /* ---------- Affichage des diapositives ---------- */
  function fitZoom(mode) {
    const d = R.deck;
    const W = d.W / EMU;
    const H = d.H / EMU;
    const aw = view.clientWidth - 56;
    const ah = view.clientHeight - 56;
    if (mode === 'w') return Math.max(0.1, aw / W);
    if (mode === 'p') return Math.max(0.1, Math.min(aw / W, ah / H));
    return mode;
  }
  function setZoom(v) {
    R.zoom = v;
    host.style.setProperty('--sl-zoom', String(v));
    const sel = q('#sl-zsel');
    const pct = Math.round(v * 100);
    if (typeof R.zoomMode === 'string') sel.value = R.zoomMode;
    else {
      const preset = ['0.5', '0.75', '1', '1.25', '1.5', '2'].find((x) => Math.abs(Number(x) - v) < 0.005);
      sel.value = preset ?? 'custom';
      const c = sel.querySelector('option[value="custom"]');
      c.hidden = !!preset;
      c.textContent = `${pct} %`;
    }
  }
  function applyZoom(mode) {
    R.zoomMode = mode;
    setZoom(fitZoom(mode));
  }

  function syncNav() {
    const n = R.deck.slides.length;
    q('#sl-pg').value = String(R.cur + 1);
    q('#sl-prev').disabled = R.cur <= 0;
    q('#sl-next').disabled = R.cur >= n - 1;
    R.deck.slides.forEach((s, i) => {
      if (s.th) s.th.classList.toggle('on', i === R.cur);
    });
    const cur = R.deck.slides[R.cur];
    if (cur && cur.th && cur.th.scrollIntoView && side && !side.hidden) cur.th.scrollIntoView({ block: 'nearest' });
    q('#sl-notes-txt').textContent = cur && cur.notes ? cur.notes : 'Aucune note pour cette diapositive.';
  }

  function updateCurrent() {
    if (!R.deck) return;
    const mid = view.getBoundingClientRect().top + view.clientHeight / 3;
    let best = 0;
    let dist = Infinity;
    R.deck.slides.forEach((s, i) => {
      const d = Math.abs(s.wrap.getBoundingClientRect().top - mid);
      if (d < dist) { dist = d; best = i; }
    });
    if (best !== R.cur) { R.cur = best; syncNav(); }
  }

  function goTo(i) {
    if (!R.deck) return;
    const n = R.deck.slides.length;
    const k = Math.max(0, Math.min(n - 1, i));
    R.cur = k;
    syncNav();
    R.deck.slides[k].wrap.scrollIntoView({ block: 'center', behavior: api.prefs.get('reduceMotion') ? 'auto' : 'smooth' });
  }
  function flash(i) {
    const w = R.deck.slides[i].wrap;
    w.classList.add('flash');
    setTimeout(() => w.classList.remove('flash'), 1200);
  }

  /* ---------- Miniatures, plan, résultats ---------- */
  function buildPanels() {
    const thumbs = q('#sl-p-thumbs');
    thumbs.replaceChildren();
    R.thIO && R.thIO.disconnect();
    R.thIO = new IntersectionObserver((entries) => {
      entries.forEach((en) => {
        if (!en.isIntersecting || en.target.dataset.done) return;
        en.target.dataset.done = '1';
        const s = R.deck.slides[+en.target.dataset.i];
        const box = en.target.querySelector('.th-box');
        box.append(s.el.cloneNode(true));
      });
    }, { root: side, rootMargin: '300px 0px' });
    const plan = q('#sl-p-plan');
    plan.replaceChildren();
    R.deck.slides.forEach((s, i) => {
      const b = el('button', 'th');
      b.type = 'button';
      b.dataset.i = String(i);
      const box = el('div', 'th-box');
      const cap = el('small');
      cap.textContent = String(i + 1);
      b.append(box, cap);
      b.addEventListener('click', () => goTo(i));
      thumbs.append(b);
      s.th = b;
      R.thIO.observe(b);

      const pb = el('button');
      pb.type = 'button';
      const num = el('b');
      num.textContent = String(i + 1);
      const t = el('span');
      t.textContent = s.title;
      pb.append(num, t);
      pb.addEventListener('click', () => goTo(i));
      plan.append(pb);
    });
    q('#sl-tot').textContent = String(R.deck.slides.length);
  }

  function showPanel(name) {
    side.querySelectorAll('.r-tabs button').forEach((b) => {
      const on = b.dataset.p === name;
      b.classList.toggle('on', on);
      b.setAttribute('aria-selected', String(on));
    });
    q('#sl-p-thumbs').hidden = name !== 'thumbs';
    q('#sl-p-plan').hidden = name !== 'plan';
    q('#sl-p-results').hidden = name !== 'results';
  }

  // Recherche dans le texte des diapositives
  function search(term) {
    const low = term.toLowerCase();
    const out = [];
    R.deck.slides.forEach((s, i) => {
      const t = s.text;
      const lt = t.toLowerCase();
      let k = lt.indexOf(low);
      while (k >= 0 && out.length < 400) {
        out.push({ i, snip: t.slice(Math.max(0, k - 32), k + term.length + 32).replace(/\s+/g, ' ') });
        k = lt.indexOf(low, k + low.length);
      }
    });
    return out;
  }
  function updateHitCount() {
    const n = R.hits.length;
    q('#sl-qn').textContent = n ? `${R.hitI + 1} / ${n}` : (R.hitQ ? '0' : '');
  }
  function renderResults() {
    const box = q('#sl-p-results');
    box.replaceChildren();
    if (!R.hits.length) {
      const p = el('p', 'r-note');
      p.textContent = R.hitQ ? 'Aucun résultat.' : 'Tape un mot dans la recherche, puis Entrée.';
      box.append(p);
      return;
    }
    R.hits.forEach((h, k) => {
      const b = el('button');
      b.type = 'button';
      b.className = k === R.hitI ? 'on' : '';
      const title = el('b');
      title.textContent = `Diapositive ${h.i + 1}`;
      const sn = el('span');
      sn.textContent = `…${h.snip}…`;
      b.append(title, sn);
      b.addEventListener('click', () => jumpHit(k));
      box.append(b);
    });
  }
  function jumpHit(k) {
    const n = R.hits.length;
    if (!n) return;
    R.hitI = ((k % n) + n) % n;
    const h = R.hits[R.hitI];
    goTo(h.i);
    flash(h.i);
    updateHitCount();
    renderResults();
    status(`${n} résultat${n > 1 ? 's' : ''} pour « ${R.hitQ} »`);
  }

  /* ---------- Diaporama plein écran ---------- */
  let hintT = 0;
  function openPresent(i = R.cur) {
    if (!R.deck) return;
    R.present = true;
    R.pIdx = Math.max(0, Math.min(R.deck.slides.length - 1, i));
    presentBox.hidden = false;
    presentDraw();
    const req = document.documentElement.requestFullscreen;
    if (req) req.call(document.documentElement).catch(() => {});
  }
  function presentDraw() {
    const s = R.deck.slides[R.pIdx];
    const Wpx = R.deck.W / EMU;
    const Hpx = R.deck.H / EMU;
    const clone = s.el.cloneNode(true);
    clone.style.zoom = String(Math.min(window.innerWidth / Wpx, window.innerHeight / Hpx));
    const count = el('div', 'sl-present-count');
    count.textContent = `${R.pIdx + 1} / ${R.deck.slides.length}`;
    const hint = el('div', 'sl-present-hint');
    hint.textContent = 'Flèches pour naviguer · Échap pour quitter';
    presentBox.replaceChildren(clone, count, hint);
    clearTimeout(hintT);
    hintT = setTimeout(() => hint.classList.add('hide'), 2400);
  }
  function presentGo(i) {
    const n = R.deck.slides.length;
    R.pIdx = Math.max(0, Math.min(n - 1, i));
    presentDraw();
  }
  function closePresent() {
    if (!R.present) return;
    R.present = false;
    presentBox.hidden = true;
    presentBox.replaceChildren();
    if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
    goTo(R.pIdx);
  }

  /* ---------- Impression : une diapositive par page ---------- */
  function preparePrint() {
    if (!R.deck) return;
    const Wpx = R.deck.W / EMU;
    const zoom = 1122.5 / Wpx; // largeur d'une page A4 en paysage à 96 dpi
    const frag = document.createDocumentFragment();
    for (const s of R.deck.slides) {
      const pg = el('div', 'sl-pp');
      const c = s.el.cloneNode(true);
      c.style.zoom = String(zoom);
      pg.append(c);
      frag.append(pg);
    }
    printBox.replaceChildren(frag);
  }
  const clearPrint = () => printBox && printBox.replaceChildren();

  /* ---------- Ouverture, fermeture ---------- */
  function closeDeck() {
    closePresent();
    if (R.deck) R.deck.urls.forEach((u) => URL.revokeObjectURL(u));
    R.deck = null;
    R.hits = [];
    R.hitI = -1;
    R.hitQ = '';
    if (R.thIO) R.thIO.disconnect();
    if (host && view) { col.replaceChildren(); q('#sl-p-thumbs').replaceChildren(); q('#sl-p-plan').replaceChildren(); }
  }

  async function open(file) {
    status(`Ouverture de ${file.name}…`, 'busy');
    try {
      const deck = await loadDeck(file);
      closeDeck();
      R.deck = deck;
      R.name = file.name;
      R.cur = 0;
      R.zoomMode = 'w';
      deck.slides.forEach((item, i) => {
        item.el = buildSlide(item, deck);
        item.title = titleOf(item, i + 1);
        item.notes = item.notes || '';
        item.text = Array.from(item.el.querySelectorAll('.p')).map((p) => p.textContent).join('\n');
      });
      deck.slides.forEach((item, i) => {
        const wrap = el('div', 'sl-wrap');
        wrap.dataset.i = String(i);
        wrap.append(item.el);
        col.append(wrap);
        item.wrap = wrap;
      });
      buildPanels();
      q('#sl-name').textContent = file.name;
      q('#sl-notes-t').setAttribute('aria-pressed', String(R.notesOn));
      host.hidden = false;
      api.setDocName(file.name.replace(/\.pptx$/i, ''));
      api.setDirty(false);
      api.setView('slides');
      applyZoom(R.zoomMode);
      setNotes(api.prefs.get('slideNotes'));
      showPanel('thumbs');
      side.hidden = window.matchMedia('(max-width: 760px)').matches;
      syncNav();
      view.scrollTop = 0;
      const n = deck.slides.length;
      status(`Ouvert : ${file.name} · ${n} diapositive${n > 1 ? 's' : ''}`, 'ok');
      toast(`Ouvert : ${file.name}`);
    } catch (err) {
      const msg = err && err.message ? err.message : 'fichier illisible';
      status(`Erreur : ${msg}`, 'err');
      toast(`Ouverture impossible : ${msg}`, 'err');
    }
  }

  function close() {
    closeDeck();
    host.hidden = true;
    api.setView('home');
  }

  function setNotes(on) {
    R.notesOn = !!on;
    q('#sl-notes').hidden = !R.notesOn;
    q('#sl-notes-t').classList.toggle('on', R.notesOn);
    q('#sl-notes-t').setAttribute('aria-pressed', String(R.notesOn));
    if (R.deck) syncNav();
  }

  /* ---------- Branchements ---------- */
  function wire() {
    view = q('#sl-view');
    col = q('#sl-col');
    side = q('#sl-side');
    qIn = q('#sl-q');
    presentBox = q('#sl-present');
    printBox = $('#sl-print');

    q('#sl-side-t').addEventListener('click', () => { side.hidden = !side.hidden; });
    side.querySelectorAll('.r-tabs button').forEach((b) => b.addEventListener('click', () => showPanel(b.dataset.p)));
    q('#sl-prev').addEventListener('click', () => goTo(R.cur - 1));
    q('#sl-next').addEventListener('click', () => goTo(R.cur + 1));
    q('#sl-pg').addEventListener('change', (e) => {
      const n = Number(e.target.value);
      if (Number.isFinite(n)) goTo(n - 1);
    });
    q('#sl-zout').addEventListener('click', () => applyZoom([...ZOOMS].reverse().find((z) => z < R.zoom - 0.01) || R.zoom / 1.2));
    q('#sl-zin').addEventListener('click', () => applyZoom(ZOOMS.find((z) => z > R.zoom + 0.01) || R.zoom * 1.2));
    q('#sl-zsel').addEventListener('change', (e) => {
      const v = e.target.value;
      if (v === 'custom') return;
      applyZoom(v === 'w' || v === 'p' ? v : Number(v));
    });
    q('#sl-notes-t').addEventListener('click', () => setNotes(!R.notesOn));
    q('#sl-play').addEventListener('click', () => openPresent());
    q('#sl-close').addEventListener('click', async () => { if (await api.confirmDiscard()) close(); });
    q('#sl-close2').addEventListener('click', async () => { q('#sl-more-pop').hidden = true; if (await api.confirmDiscard()) close(); });

    const more = q('#sl-more');
    const pop = q('#sl-more-pop');
    more.addEventListener('click', (e) => {
      e.stopPropagation();
      const open = pop.hidden;
      pop.hidden = !open;
      more.setAttribute('aria-expanded', String(open));
    });
    document.addEventListener('click', (e) => {
      if (!pop.hidden && !e.target.closest('#sl-more, #sl-more-pop')) pop.hidden = true;
    });
    q('#sl-print-b').addEventListener('click', () => { pop.hidden = true; preparePrint(); window.print(); });
    q('#sl-full-b').addEventListener('click', () => {
      pop.hidden = true;
      if (document.fullscreenElement) document.exitFullscreen();
      else document.documentElement.requestFullscreen?.();
    });

    // Recherche
    qIn.addEventListener('keydown', (e) => {
      if (e.key !== 'Enter') return;
      e.preventDefault();
      const term = qIn.value.trim();
      if (!term || !R.deck) return;
      if (term !== R.hitQ) {
        R.hitQ = term;
        R.hits = search(term);
        R.hitI = -1;
        showPanel('results');
        renderResults();
        if (R.hits.length) jumpHit(0);
        else { updateHitCount(); status(`Aucun résultat pour « ${term} »`); }
      } else {
        jumpHit(R.hitI + (e.shiftKey ? -1 : 1));
      }
    });
    q('#sl-qprev').addEventListener('click', () => { if (R.hits.length) jumpHit(R.hitI - 1); });
    q('#sl-qnext').addEventListener('click', () => { if (R.hits.length) jumpHit(R.hitI + 1); });
    qIn.addEventListener('input', () => { if (!qIn.value.trim()) { R.hits = []; R.hitQ = ''; R.hitI = -1; updateHitCount(); renderResults(); } });

    // Diaporama : clic = diapositive suivante
    presentBox.addEventListener('click', () => presentGo(R.pIdx + 1));
    document.addEventListener('fullscreenchange', () => { if (!document.fullscreenElement && R.present) closePresent(); });

    // Suivi de la diapositive courante, zoom adapté à la fenêtre, zoom à la molette
    view.addEventListener('scroll', updateCurrent, { passive: true });
    let rt = 0;
    new ResizeObserver(() => {
      clearTimeout(rt);
      rt = setTimeout(() => { if (R.deck && typeof R.zoomMode === 'string') applyZoom(R.zoomMode); }, 120);
    }).observe(view);
    view.addEventListener('wheel', (e) => {
      if (!(e.ctrlKey || e.metaKey) || !R.deck) return;
      e.preventDefault();
      applyZoom(e.deltaY < 0 ? (ZOOMS.find((z) => z > R.zoom + 0.01) || R.zoom * 1.2) : ([...ZOOMS].reverse().find((z) => z < R.zoom - 0.01) || R.zoom / 1.2));
    }, { passive: false });

    window.addEventListener('beforeprint', () => { if (S.view === 'slides') preparePrint(); });
    window.addEventListener('afterprint', clearPrint);

    // Clavier : navigation et raccourcis (hors champs de saisie)
    document.addEventListener('keydown', (e) => {
      if (S.view !== 'slides' || !R.deck) return;
      if (R.present) return presentKey(e);
      if (document.querySelector('dialog[open]')) return;
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') { e.preventDefault(); return qIn.focus(); }
      if (e.ctrlKey || e.metaKey || e.altKey) return;
      const tgt = document.activeElement;
      if (tgt && ['INPUT', 'SELECT', 'TEXTAREA'].includes(tgt.tagName)) return;
      const k = e.key;
      const n = R.deck.slides.length;
      if (['ArrowRight', 'ArrowDown', 'PageDown', ' '].includes(k)) { e.preventDefault(); return goTo(R.cur + 1); }
      if (['ArrowLeft', 'ArrowUp', 'PageUp'].includes(k)) { e.preventDefault(); return goTo(R.cur - 1); }
      if (k === 'Home') { e.preventDefault(); return goTo(0); }
      if (k === 'End') { e.preventDefault(); return goTo(n - 1); }
      if (k === 'F5') { e.preventDefault(); return openPresent(); }
      if (k === 'n' || k === 'N') return setNotes(!R.notesOn);
      if (k === 'f' || k === 'F') return document.documentElement.requestFullscreen?.();
      if (k === '+' || k === '=') { e.preventDefault(); return applyZoom(ZOOMS.find((z) => z > R.zoom + 0.01) || R.zoom * 1.2); }
      if (k === '-') { e.preventDefault(); return applyZoom([...ZOOMS].reverse().find((z) => z < R.zoom - 0.01) || R.zoom / 1.2); }
      return undefined;
    });
  }

  function presentKey(e) {
    const k = e.key;
    if (k === 'Escape') { e.preventDefault(); return closePresent(); }
    if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter'].includes(k)) { e.preventDefault(); return presentGo(R.pIdx + 1); }
    if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(k)) { e.preventDefault(); return presentGo(R.pIdx - 1); }
    if (k === 'Home') { e.preventDefault(); return presentGo(0); }
    if (k === 'End') { e.preventDefault(); return presentGo(R.deck.slides.length - 1); }
    return undefined;
  }

  buildUi();
  wire();
  api.on('pref', ({ key, value }) => {
    if (key === 'slideNotes' && R.deck) setNotes(value);
    if (key === '*' && R.deck) setNotes(api.prefs.get('slideNotes'));
  });
  api.slides = {
    open,
    close,
    hasDoc: () => !!R.deck,
    present: openPresent,
  };
});
