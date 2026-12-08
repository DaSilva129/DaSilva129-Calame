/* Calame · lecteur PDF (type Acrobat) : affichage fidèle (pdf.js), sélection, surlignage, barré et souligné,
 * zones de texte, notes, formes, dessin à main levée, images et signature, modification du texte existant,
 * pages (pivoter, insérer, supprimer, réordonner), recherche, propriétés, enregistrement et aplatissement (pdf-lib).
 * Les annotations sont stockées en coordonnées PDF : elles suivent la page quand on la fait pivoter. */
Calame.use((api) => {
  'use strict';
  const { $, S, status, toast, ico } = api;
  const host = $('#reader');
  const A4 = [0, 0, 595.28, 841.89];
  const ZOOMS = [0.5, 0.75, 1, 1.25, 1.5, 2, 2.5, 3];
  const WA = /[^\x20-\x7E\xA0-\xFF\u20AC\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u017D\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u017E\u0178]/g;
  const wa = (s) => String(s).replace(/\t/g, '    ').replace(WA, '?');
  const TOOLS = [
    ['sel', 'select', 'Sélection et déplacement (V)'],
    ['edit', 'edit', 'Modifier le texte existant'],
    ['hl', 'highlight', 'Surligner la sélection'],
    ['ul', 'U', 'Souligner la sélection'],
    ['st', 'S', 'Barrer la sélection'],
    ['text', 'text', 'Zone de texte (T)'],
    ['note', 'note', 'Note adhésive'],
    ['rect', 'rect', 'Rectangle'],
    ['ell', 'ellipse', 'Ellipse'],
    ['line', 'arrow-line', 'Ligne'],
    ['arrow', 'arrow-line', 'Flèche'],
    ['ink', 'brush', 'Dessin à main levée'],
    ['img', 'image', 'Insérer une image'],
    ['sig', 'signature', 'Signature'],
  ];
  const HINT = {
    sel: 'Clique une annotation pour la sélectionner ou la déplacer.',
    edit: 'Clique sur un mot du PDF pour le remplacer.',
    hl: 'Sélectionne du texte : il est surligné.',
    ul: 'Sélectionne du texte : il est souligné.',
    st: 'Sélectionne du texte : il est barré.',
    text: 'Clique sur la page, puis écris. Ctrl+Entrée valide.',
    note: 'Clique sur la page pour placer une note.',
    rect: 'Glisse pour dessiner un rectangle.',
    ell: 'Glisse pour dessiner une ellipse.',
    line: 'Glisse pour tracer une ligne.',
    arrow: 'Glisse pour tracer une flèche.',
    ink: 'Dessine à main levée.',
    img: 'Choisis une image, puis clique sur la page pour la placer.',
    sig: 'Dessine ta signature, puis clique sur la page pour la placer.',
  };
  const MEASURE = document.createElement('canvas').getContext('2d');
  const measure = (text, size) => { MEASURE.font = `${size}px Helvetica, Arial, sans-serif`; return MEASURE.measureText(text).width; };
  const rgbOf = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
  const union = (list) => [Math.min(...list.map((b) => b[0])), Math.min(...list.map((b) => b[1])), Math.max(...list.map((b) => b[2])), Math.max(...list.map((b) => b[3]))];

  let pdfjs = null;
  let PageViewportCls = null;
  const R = {
    name: '', key: '', bytes: null, doc: null, pages: [], annots: [], info: new Map(), els: new Map(),
    scale: 1, tool: 'sel', color: '#e53935', size: 14, sel: null, undo: [], redo: [],
    cur: 0, pending: null, meta: {}, nid: 1, uid: 1, preview: null, flash: null, flashT: 0, editing: null, drag: null, img: new Map(),
    layout: 'scroll', look: { preset: 'original', bright: 100, contrast: 100 }, zoomMode: 'w',
    jump: false, jumpT: 0,
    hits: [], hitI: -1, hitQ: '', outline: null, annotating: false, tts: 0, ttsOn: false,
  };
  let thumbIO = null;
  let pageIO = null;

  // Bibliothèque de rendu, chargée une seule fois
  async function loadPdfjs() {
    if (!pdfjs) {
      pdfjs = await api.importModule('/vendor/pdfjs/pdf.min.mjs');
      pdfjs.GlobalWorkerOptions.workerSrc = '/vendor/pdfjs/pdf.worker.min.mjs';
      if (!document.querySelector('link[href="/vendor/pdf_viewer.css"]')) {
        document.head.append(Object.assign(document.createElement('link'), { rel: 'stylesheet', href: '/vendor/pdf_viewer.css' }));
      }
    }
    return pdfjs;
  }

  /* ---------- Interface du lecteur ---------- */
  host.hidden = true;
  const LAYOUTS = [['scroll', 'lay-scroll', 'Défilement continu'], ['single', 'lay-one', 'Une page à la fois'], ['double', 'lay-two', 'Deux pages côte à côte']];
  const ZOOM_PRESETS = [['w', 'Largeur'], ['p', 'Page entière'], ['h', 'Hauteur'], ['0.5', '50 %'], ['0.75', '75 %'], ['1', '100 %'], ['1.25', '125 %'], ['1.5', '150 %'], ['2', '200 %'], ['3', '300 %']];
  host.innerHTML = `
  <div class="r-bar" role="toolbar" aria-label="Lecture du PDF">
    <button type="button" class="icon-btn" id="r-side-t" data-tip="Pages, sommaire et résultats" aria-label="Afficher ou masquer le panneau latéral">${ico('file')}</button>
    <div class="r-title">${ico('book')}<span id="r-name">PDF</span></div>
    <span class="r-spacer"></span>
    <div class="r-group">
      <button type="button" class="icon-btn" id="r-prev" data-tip="Page précédente (PgUp)" aria-label="Page précédente">${ico('chevron', 'up')}</button>
      <span class="r-page"><input id="r-pg" type="number" min="1" aria-label="Numéro de page"> / <span id="r-tot">0</span></span>
      <button type="button" class="icon-btn" id="r-next" data-tip="Page suivante (PgDn)" aria-label="Page suivante">${ico('chevron')}</button>
    </div>
    <div class="r-group">
      <button type="button" class="icon-btn" id="r-zout" data-tip="Zoom arrière (−)" aria-label="Zoom arrière">${ico('minus')}</button>
      <select id="r-zsel" class="r-zsel" aria-label="Zoom" data-tip="Zoom">${ZOOM_PRESETS.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}<option value="custom" hidden>Personnalisé</option></select>
      <button type="button" class="icon-btn" id="r-zin" data-tip="Zoom avant (+)" aria-label="Zoom avant">${ico('plus')}</button>
    </div>
    <div class="r-group" role="group" aria-label="Mise en page">
      ${LAYOUTS.map(([v, icon, label]) => `<button type="button" class="icon-btn" data-layout="${v}" data-tip="${label}" aria-label="${label}" aria-pressed="false">${ico(icon)}</button>`).join('')}
    </div>
    <button type="button" class="icon-btn" id="r-look" data-tip="Fond, luminosité, contraste" aria-label="Réglages d’affichage">${ico('contrast')}</button>
    <button type="button" class="icon-btn" id="r-tts" data-tip="Lire à voix haute" aria-label="Lire à voix haute" aria-pressed="false">${ico('volume')}</button>
    <span class="r-sep"></span>
    <div class="r-search">
      ${ico('search')}
      <input id="r-q" placeholder="Rechercher" aria-label="Rechercher dans le PDF" autocomplete="off" spellcheck="false">
      <span class="r-qn" id="r-qn"></span>
      <button type="button" class="icon-btn sm" id="r-qprev" data-tip="Résultat précédent (Maj+Entrée)" aria-label="Résultat précédent">${ico('chevron', 'up')}</button>
      <button type="button" class="icon-btn sm" id="r-qnext" data-tip="Résultat suivant (Entrée)" aria-label="Résultat suivant">${ico('chevron')}</button>
    </div>
    <span class="r-sep"></span>
    <button type="button" class="icon-btn" id="r-annot" data-tip="Outils d’annotation" aria-label="Outils d’annotation" aria-pressed="false">${ico('edit')}</button>
    <button type="button" class="icon-btn" id="r-full" data-tip="Plein écran (F)" aria-label="Plein écran">${ico('fullscreen')}</button>
    <button type="button" class="btn primary" id="r-save" aria-label="Enregistrer le PDF (Ctrl+S)">${ico('save')}<span class="lbl">Enregistrer</span></button>
    <div class="menu">
      <button type="button" class="icon-btn" id="r-more" aria-haspopup="menu" aria-expanded="false" aria-label="Plus d’options" data-tip="Plus d’options">${ico('more')}</button>
      <div class="menu-pop r-more-pop" id="r-more-pop" role="menu" hidden>
        <button type="button" class="menu-item" role="menuitem" id="r-meta"><span class="mi-t"><b>Propriétés</b><small>Titre, auteur, sujet</small></span></button>
        <button type="button" class="menu-item" role="menuitem" id="r-print"><span class="mi-t"><b>Imprimer</b><small>Ouvre le PDF dans la fenêtre d’impression</small></span></button>
        <button type="button" class="menu-item" role="menuitem" id="r-flat"><span class="mi-t"><b>Aplatir</b><small>Chaque page devient une image</small></span></button>
        <button type="button" class="menu-item" role="menuitem" id="r-close2"><span class="mi-t"><b>Fermer le PDF</b></span></button>
      </div>
    </div>
    <button type="button" class="icon-btn" id="r-close" aria-label="Fermer le PDF" data-tip="Fermer le PDF">${ico('x')}</button>
  </div>
  <div class="r-prog" aria-hidden="true"><i id="r-prog"></i></div>
  <div class="r-tools" role="toolbar" aria-label="Outils d’annotation" hidden>
    ${TOOLS.map(([k, icon, label]) => `<button type="button" class="tb" data-tool="${k}" data-tip="${label}" aria-label="${label}" aria-pressed="false">${icon.length > 2 ? ico(icon) : `<b class="glyph" style="${k === 'ul' ? 'text-decoration:underline' : k === 'st' ? 'text-decoration:line-through' : ''}">${icon}</b>`}</button>`).join('')}
    <span class="r-sep"></span>
    <input type="color" id="r-col" value="#e53935" class="r-col" data-tip="Couleur" aria-label="Couleur des annotations">
    <select id="r-size" class="pro-sel" data-tip="Taille du texte" aria-label="Taille du texte">${[8, 10, 12, 14, 16, 18, 22, 28, 36].map((s) => `<option${s === 14 ? ' selected' : ''}>${s}</option>`).join('')}</select>
    <span class="r-sep"></span>
    <button type="button" class="tb" id="r-rot" data-tip="Pivoter la page" aria-label="Pivoter la page">${ico('rotate')}</button>
    <button type="button" class="tb" id="r-add" data-tip="Insérer une page vierge après celle-ci" aria-label="Insérer une page vierge">${ico('page-add')}</button>
    <button type="button" class="tb" id="r-up" data-tip="Monter la page" aria-label="Monter la page">${ico('up')}</button>
    <button type="button" class="tb" id="r-down" data-tip="Descendre la page" aria-label="Descendre la page">${ico('down')}</button>
    <button type="button" class="tb danger" id="r-del" data-tip="Supprimer la page" aria-label="Supprimer la page">${ico('trash')}</button>
    <span class="r-spacer"></span>
    <span class="r-hint-t" id="r-hint"></span>
    <button type="button" class="tb danger" id="r-erase" data-tip="Supprimer l’annotation sélectionnée (Suppr)" aria-label="Supprimer l’annotation sélectionnée">${ico('trash')}</button>
    <button type="button" class="btn" id="r-annot-off">Terminer</button>
  </div>
  <div class="r-body">
    <aside class="r-side" id="r-side">
      <div class="r-tabs" role="tablist">
        <button type="button" role="tab" class="on" data-p="pages" aria-selected="true">Pages</button>
        <button type="button" role="tab" data-p="outline" aria-selected="false">Sommaire</button>
        <button type="button" role="tab" data-p="results" aria-selected="false">Résultats</button>
      </div>
      <div class="r-panel" id="r-p-pages"><div id="r-thumbs"></div></div>
      <div class="r-panel" id="r-p-outline" hidden><div id="r-outline"></div></div>
      <div class="r-panel" id="r-p-results" hidden><div class="r-res" id="r-res"></div></div>
    </aside>
    <div class="r-view" id="r-view"><div class="r-pages" id="r-pages"></div></div>
  </div>`;
  const view = $('#r-view');
  const pagesBox = $('#r-pages');
  const side = $('#r-side');
  const thumbs = $('#r-thumbs');
  const qIn = $('#r-q');

  /* ---------- Pages et affichage ---------- */
  const pageOf = (uid) => R.pages.find((p) => p.uid === uid);
  const pageIndex = (uid) => R.pages.findIndex((p) => p.uid === uid);
  const isPaged = () => R.layout !== 'scroll';
  const cols = () => (R.layout === 'double' ? 2 : 1);
  const step = () => cols();
  const motion = () => (api.prefs.get('reduceMotion') ? 'auto' : 'smooth');

  async function infoOf(pg) {
    if (pg.src == null) return { view: A4, rotate: 0, blank: true };
    if (!R.info.has(pg.src)) {
      const page = await R.doc.getPage(pg.src + 1);
      // Le build minifié de pdf.js n'exporte pas PageViewport : on reprend la classe depuis une page réelle
      PageViewportCls ||= page.getViewport({ scale: 1 }).constructor;
      R.info.set(pg.src, { view: page.view, rotate: page.rotate, page });
    }
    return R.info.get(pg.src);
  }

  // Fenêtre d'affichage : la rotation ajoutée par l'utilisateur s'ajoute à celle du PDF
  function vpOf(pg, info, scale) {
    const rot = (((info.rotate || 0) + pg.rot) % 360 + 360) % 360;
    return new PageViewportCls({ viewBox: info.view, scale, rotation: rot, userUnit: 1 });
  }

  function sizeCanvas(cv, w, h, dpr) {
    cv.width = Math.round(w * dpr);
    cv.height = Math.round(h * dpr);
    cv.style.width = `${w}px`;
    cv.style.height = `${h}px`;
  }

  async function buildPages(keepIndex) {
    const keep = keepIndex !== undefined ? keepIndex : R.cur;
    pagesBox.innerHTML = '';
    R.els = new Map();
    if (pageIO) pageIO.disconnect();
    pagesBox.classList.toggle('paged', isPaged());
    pagesBox.classList.toggle('two', R.layout === 'double');
    for (let i = 0; i < R.pages.length; i++) {
      const pg = R.pages[i];
      const info = await infoOf(pg);
      const vp = vpOf(pg, info, R.scale);
      const d = document.createElement('div');
      d.className = `pg${pg.src == null ? ' blank' : ''}`;
      d.dataset.uid = pg.uid;
      d.style.width = `${vp.width}px`;
      d.style.height = `${vp.height}px`;
      d.innerHTML = '<canvas class="pg-cv"></canvas><div class="textLayer"></div><canvas class="an-cv"></canvas><span class="pg-no"></span>';
      d.querySelector('.pg-no').textContent = String(i + 1);
      d._vp = vp;
      pagesBox.append(d);
      R.els.set(pg.uid, d);
      pageIO.observe(d);
    }
    $('#r-tot').textContent = String(R.pages.length);
    R.cur = Math.max(0, Math.min(keep, R.pages.length - 1));
    if (isPaged()) showPaged();
    else R.els.get(R.pages[R.cur]?.uid)?.scrollIntoView({ block: 'start' });
    buildThumbs();
    updateCurrent();
    updateToolUi();
  }

  async function renderEl(d) {
    if (d.dataset.done) return;
    d.dataset.done = '1';
    const pg = pageOf(+d.dataset.uid);
    if (!pg) return;
    const info = await infoOf(pg);
    const vp = d._vp;
    const dpr = Math.min(2, window.devicePixelRatio || 1);
    const cv = d.querySelector('.pg-cv');
    sizeCanvas(cv, vp.width, vp.height, dpr);
    const ctx = cv.getContext('2d');
    if (pg.src == null) {
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, vp.width, vp.height);
    } else {
      await info.page.render({ canvasContext: ctx, viewport: vp, transform: [dpr, 0, 0, dpr, 0, 0] }).promise;
    }
    const tl = d.querySelector('.textLayer');
    tl.innerHTML = '';
    const tc = pg.src == null ? { items: [], styles: {} } : await info.page.getTextContent();
    new pdfjs.TextLayer({ textContentSource: tc, container: tl, viewport: vp }).render();
    paintAnnots(d);
    if (R.tool === 'edit') buildHits(d);
  }

  function repaint(uid) {
    const d = R.els.get(uid);
    if (d) paintAnnots(d);
  }
  const repaintAll = () => R.els.forEach((d) => paintAnnots(d));

  // Mise en page « une page » ou « deux pages » : seules les pages visibles sont dessinées
  function showPaged() {
    const n = cols();
    R.cur = Math.max(0, Math.min(R.cur, R.pages.length - 1));
    R.pages.forEach((pg, i) => {
      const d = R.els.get(pg.uid);
      if (!d) return;
      const show = i >= R.cur && i < R.cur + n;
      d.hidden = !show;
      if (show) renderEl(d);
    });
    view.scrollTop = 0;
    syncNav();
  }

  function syncNav() {
    const n = R.pages.length || 1;
    $('#r-pg').value = String(R.cur + 1);
    const seen = Math.min(n, R.cur + (isPaged() ? cols() : 1));
    $('#r-prog').style.width = `${(seen / n) * 100}%`;
    thumbs.querySelectorAll('.r-th').forEach((t, i) => t.classList.toggle('on', i === R.cur));
    savePos();
  }

  function updateCurrent() {
    if (!R.els.size || R.jump) return;
    if (isPaged()) return syncNav();
    const mid = view.getBoundingClientRect().top + view.clientHeight / 3;
    let best = 0;
    let bestDist = Infinity;
    R.pages.forEach((pg, i) => {
      const d = R.els.get(pg.uid);
      if (!d) return;
      const dist = Math.abs(d.getBoundingClientRect().top - mid);
      if (dist < bestDist) { bestDist = dist; best = i; }
    });
    R.cur = best;
    syncNav();
  }
  view.addEventListener('scroll', updateCurrent, { passive: true });

  function goTo(index) {
    if (!R.pages.length) return;
    const i = Math.max(0, Math.min(R.pages.length - 1, index));
    R.cur = i;
    if (isPaged()) { showPaged(); return; }
    syncNav();
    // Pendant un saut programmé, la page courante reste la cible : pas de page intermédiaire enregistrée
    R.jump = true;
    clearTimeout(R.jumpT);
    R.jumpT = setTimeout(() => { R.jump = false; updateCurrent(); }, api.prefs.get('reduceMotion') ? 60 : 650);
    R.els.get(R.pages[i].uid)?.scrollIntoView({ block: 'start', behavior: motion() });
  }

  /* ---------- Zoom : facteur (1 = 100 %), ou mode « w » largeur, « p » page entière, « h » hauteur ---------- */
  async function computeFit(mode) {
    const pg = R.pages[Math.min(R.cur, R.pages.length - 1)];
    if (!pg) return 1;
    const info = await infoOf(pg);
    const v = vpOf(pg, info, 1);
    const availW = (view.clientWidth - 48 - (R.layout === 'double' ? 16 : 0)) / cols();
    const availH = view.clientHeight - 60;
    if (mode === 'w') return availW / v.width;
    if (mode === 'h') return availH / v.height;
    return Math.min(availW / v.width, availH / v.height);
  }
  function syncZoomUi() {
    const sel = $('#r-zsel');
    if (typeof R.zoomMode === 'string') {
      sel.value = R.zoomMode;
      return;
    }
    const preset = ['0.5', '0.75', '1', '1.25', '1.5', '2', '3'].find((x) => Math.abs(Number(x) - R.scale) < 0.005);
    sel.value = preset ?? 'custom';
    const c = sel.querySelector('option[value="custom"]');
    c.hidden = !!preset;
    c.textContent = `${Math.round(R.scale * 100)} %`;
  }
  function setScale(s) {
    R.scale = Math.max(0.25, Math.min(4, s));
    syncZoomUi();
    buildPages(R.cur);
  }
  async function applyZoom(mode) {
    R.zoomMode = mode;
    if (typeof mode === 'number') return setScale(mode);
    return setScale(await computeFit(mode));
  }
  const zoomIn = () => applyZoom(ZOOMS.find((z) => z > R.scale + 0.01) || R.scale * 1.2);
  const zoomOut = () => applyZoom([...ZOOMS].reverse().find((z) => z < R.scale - 0.01) || R.scale / 1.2);

  const LAYOUT_IDS = ['scroll', 'single', 'double'];
  function syncLayoutUi() {
    host.querySelectorAll('[data-layout]').forEach((b) => {
      const on = b.dataset.layout === R.layout;
      b.classList.toggle('on', on);
      b.setAttribute('aria-pressed', String(on));
    });
  }
  function setLayout(mode) {
    if (!LAYOUT_IDS.includes(mode)) return;
    R.layout = mode;
    api.prefs.set('pdfLayout', mode);
    syncLayoutUi();
    if (!R.doc) return;
    if (typeof R.zoomMode === 'string') applyZoom(R.zoomMode);
    else buildPages(R.cur);
  }

  // Miniatures : rendues à la demande, cliquables
  function buildThumbs() {
    if (thumbIO) thumbIO.disconnect();
    thumbs.innerHTML = '';
    thumbIO = new IntersectionObserver((entries) => {
      entries.forEach((en) => { if (en.isIntersecting && !en.target.dataset.done) renderThumb(en.target); });
    }, { root: side, rootMargin: '300px 0px' });
    R.pages.forEach((pg, i) => {
      const t = document.createElement('button');
      t.type = 'button';
      t.className = `r-th${i === R.cur ? ' on' : ''}`;
      t.dataset.i = i;
      t.innerHTML = `<canvas></canvas><small>${i + 1}</small>`;
      t.addEventListener('click', () => goTo(i));
      thumbs.append(t);
      thumbIO.observe(t);
    });
  }
  async function renderThumb(t) {
    t.dataset.done = '1';
    const pg = R.pages[+t.dataset.i];
    const info = await infoOf(pg);
    const vp = vpOf(pg, info, 0.2);
    const cv = t.querySelector('canvas');
    sizeCanvas(cv, vp.width, vp.height, 1);
    const ctx = cv.getContext('2d');
    if (pg.src == null) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, vp.width, vp.height); return; }
    await info.page.render({ canvasContext: ctx, viewport: vp }).promise;
  }

  function showPanel(name) {
    side.querySelectorAll('.r-tabs button').forEach((b) => {
      const on = b.dataset.p === name;
      b.classList.toggle('on', on);
      b.setAttribute('aria-selected', String(on));
    });
    $('#r-p-pages').hidden = name !== 'pages';
    $('#r-p-outline').hidden = name !== 'outline';
    $('#r-p-results').hidden = name !== 'results';
  }
  side.querySelectorAll('.r-tabs button').forEach((b) => b.addEventListener('click', () => showPanel(b.dataset.p)));

  /* ---------- Sommaire du PDF (signets) ---------- */
  async function loadOutline() {
    R.outline = null;
    try { R.outline = await R.doc.getOutline(); } catch (_) { R.outline = null; }
    renderOutline();
  }
  function renderOutline() {
    const box = $('#r-outline');
    box.innerHTML = '';
    if (!R.outline || !R.outline.length) {
      box.innerHTML = '<p class="r-note">Ce PDF n’a pas de sommaire.</p>';
      return;
    }
    const walk = (items, depth) => items.forEach((it) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.style.paddingLeft = `${8 + depth * 12}px`;
      b.textContent = (it.title || '').trim() || '(sans titre)';
      b.title = b.textContent;
      b.addEventListener('click', () => gotoDest(it.dest));
      box.append(b);
      if (it.items && it.items.length) walk(it.items, depth + 1);
    });
    walk(R.outline, 0);
  }
  async function gotoDest(dest) {
    try {
      let d = dest;
      if (typeof d === 'string') d = await R.doc.getDestination(d);
      if (!Array.isArray(d) || !d.length) return;
      const ref = d[0];
      const idx = typeof ref === 'object' && ref !== null ? await R.doc.getPageIndex(ref) : Number(ref);
      const i = R.pages.findIndex((p) => p.src === idx);
      if (i >= 0) goTo(i);
    } catch (_) {
      toast('Destination introuvable dans ce PDF.', 'err');
    }
  }

  /* ---------- Reprise de lecture : dernière page par fichier (dans ce navigateur) ---------- */
  const POS_KEY = 'calame-pdf-pos';
  let posT = 0;
  function savePos() {
    clearTimeout(posT);
    posT = setTimeout(() => {
      if (!R.doc || !R.key || !api.prefs.get('pdfRemember')) return;
      try {
        const all = JSON.parse(localStorage.getItem(POS_KEY) || '{}');
        all[R.key] = R.cur;
        const keys = Object.keys(all);
        if (keys.length > 60) delete all[keys[0]];
        localStorage.setItem(POS_KEY, JSON.stringify(all));
      } catch (_) { /* stockage indisponible */ }
    }, 400);
  }
  function savedPage(key) {
    try {
      const p = Number(JSON.parse(localStorage.getItem(POS_KEY) || '{}')[key]);
      return Number.isInteger(p) && p > 0 && p < R.pages.length ? p : 0;
    } catch (_) { return 0; }
  }

  /* ---------- Affichage : fond de lecture, luminosité, contraste (écran seulement) ---------- */
  const VIEW_BG = { sepia: '#f3ead6', night: '#1a1a1a' };
  function lookFilter() {
    const { preset, bright, contrast } = R.look;
    let f = `brightness(${bright}%) contrast(${contrast}%)`;
    if (preset === 'sepia') f += ' sepia(0.4)';
    if (preset === 'night') f += ' invert(0.9) hue-rotate(180deg)';
    return f;
  }
  let dlgLook = null;
  function applyLook() {
    host.style.setProperty('--r-filter', lookFilter());
    if (VIEW_BG[R.look.preset]) host.style.setProperty('--r-view-bg', VIEW_BG[R.look.preset]);
    else host.style.removeProperty('--r-view-bg');
    syncLookDlg();
  }
  function syncLookDlg() {
    if (!dlgLook) return;
    dlgLook.querySelectorAll('#lk-preset [role="radio"]').forEach((b) => b.setAttribute('aria-checked', String(b.dataset.v === R.look.preset)));
    dlgLook.querySelector('#lk-b').value = String(R.look.bright);
    dlgLook.querySelector('#lk-bo').textContent = `${R.look.bright} %`;
    dlgLook.querySelector('#lk-c').value = String(R.look.contrast);
    dlgLook.querySelector('#lk-co').textContent = `${R.look.contrast} %`;
  }
  function openLook() {
    if (!dlgLook) {
      dlgLook = document.createElement('dialog');
      dlgLook.id = 'look-dlg';
      dlgLook.className = 'dlg dlg-sm';
      dlgLook.innerHTML = `<div class="dlg-body">
        <button type="button" class="icon-btn dlg-x" data-close aria-label="Fermer">${ico('x')}</button>
        <h2 class="with-ic">${ico('contrast')}Affichage du PDF</h2>
        <p>Ces réglages changent seulement l’écran. Le PDF enregistré n’est pas modifié.</p>
        <div class="pref-line"><span>Fond de lecture</span>
          <div class="seg" id="lk-preset" role="radiogroup" aria-label="Fond de lecture">
            <button type="button" role="radio" data-v="original" aria-checked="false">Original</button>
            <button type="button" role="radio" data-v="sepia" aria-checked="false">Sépia</button>
            <button type="button" role="radio" data-v="night" aria-checked="false">Nuit</button>
          </div>
        </div>
        <label class="range-line"><span>Luminosité<output id="lk-bo"></output></span><input type="range" id="lk-b" min="60" max="140" step="5"></label>
        <label class="range-line"><span>Contraste<output id="lk-co"></output></span><input type="range" id="lk-c" min="60" max="160" step="5"></label>
        <div class="dlg-actions"><button type="button" class="btn" id="lk-reset">Réinitialiser</button><span class="grow"></span><button type="button" class="btn primary" data-close>Terminé</button></div>
      </div>`;
      document.body.append(dlgLook);
      dlgLook.querySelectorAll('#lk-preset [role="radio"]').forEach((b) => b.addEventListener('click', () => {
        R.look.preset = b.dataset.v;
        api.prefs.set('pdfLook', R.look.preset);
        applyLook();
      }));
      dlgLook.querySelector('#lk-b').addEventListener('input', (e) => {
        R.look.bright = Number(e.target.value);
        api.prefs.set('pdfBright', R.look.bright);
        applyLook();
      });
      dlgLook.querySelector('#lk-c').addEventListener('input', (e) => {
        R.look.contrast = Number(e.target.value);
        api.prefs.set('pdfContrast', R.look.contrast);
        applyLook();
      });
      dlgLook.querySelector('#lk-reset').addEventListener('click', () => {
        R.look = { preset: 'original', bright: 100, contrast: 100 };
        api.prefs.set('pdfLook', 'original');
        api.prefs.set('pdfBright', 100);
        api.prefs.set('pdfContrast', 100);
        applyLook();
      });
    }
    syncLookDlg();
    dlgLook.showModal();
  }

  /* ---------- Lecture vocale : la page courante, puis les suivantes (voix du navigateur) ---------- */
  const synth = 'speechSynthesis' in window ? window.speechSynthesis : null;
  function ttsButton(on) {
    const b = $('#r-tts');
    b.innerHTML = ico(on ? 'stop' : 'volume');
    b.classList.toggle('on', on);
    b.setAttribute('aria-pressed', String(on));
    const label = on ? 'Arrêter la lecture' : 'Lire à voix haute';
    b.setAttribute('aria-label', label);
    b.dataset.tip = label;
  }
  async function pageText(i) {
    const pg = R.pages[i];
    if (!pg || pg.src == null) return '';
    const info = await infoOf(pg);
    const tc = await info.page.getTextContent();
    return tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
  }
  function speak(text) {
    return new Promise((resolve) => {
      const rate = Number(api.prefs.get('speechRate')) || 1;
      const u = new SpeechSynthesisUtterance(text);
      const fr = synth.getVoices().find((v) => /^fr/i.test(v.lang));
      u.lang = fr ? fr.lang : 'fr-FR';
      if (fr) u.voice = fr;
      u.rate = rate;
      // Garde-fou : si le navigateur ne signale pas la fin, on passe à la page suivante
      const guard = setTimeout(resolve, ((text.length / 10) + 6) * 1000 / rate);
      u.onend = () => { clearTimeout(guard); resolve(); };
      u.onerror = () => { clearTimeout(guard); resolve(); };
      synth.speak(u);
    });
  }
  async function ttsRun(from) {
    const token = ++R.tts;
    R.ttsOn = true;
    ttsButton(true);
    for (let i = from; i < R.pages.length; i++) {
      if (token !== R.tts) return;
      if (isPaged()) { R.cur = i; showPaged(); } else goTo(i);
      const text = await pageText(i);
      if (token !== R.tts) return;
      if (text) await speak(text);
    }
    if (token === R.tts) {
      R.ttsOn = false;
      ttsButton(false);
      status('Lecture terminée');
    }
  }
  function ttsStop() {
    if (!synth) return;
    R.tts++;
    R.ttsOn = false;
    synth.cancel();
    ttsButton(false);
  }
  function toggleTts() {
    if (!synth || !('SpeechSynthesisUtterance' in window)) {
      toast('La lecture vocale n’est pas disponible dans ce navigateur.', 'err');
      return;
    }
    if (R.ttsOn) ttsStop();
    else if (R.doc) ttsRun(R.cur);
  }

  function toggleFull() {
    if (document.fullscreenElement) document.exitFullscreen();
    else document.documentElement.requestFullscreen?.();
  }

  // Barre des outils d'annotation : masquée par défaut pour une lecture sans encombrement
  function setAnnotating(on) {
    R.annotating = !!on;
    host.querySelector('.r-tools').hidden = !R.annotating;
    const b = $('#r-annot');
    b.classList.toggle('on', R.annotating);
    b.setAttribute('aria-pressed', String(R.annotating));
    if (!R.annotating && R.tool !== 'sel') setTool('sel');
  }

  /* ---------- Annotations : dessin, géométrie ---------- */
  const P = (vp, x, y) => vp.convertToViewportPoint(x, y);

  function getImg(src) {
    if (!R.img.has(src)) {
      const im = new Image();
      im.src = src;
      im.onload = () => repaintAll();
      R.img.set(src, im);
    }
    return R.img.get(src);
  }

  function boxOf(a) {
    if (a.rects) return union(a.rects);
    if (a.r) return a.r;
    if (a.cover) return a.cover;
    if (a.p) return union(a.p.map(([x, y]) => [x, y, x, y]));
    if (a.type === 'text') return [a.x, a.y - 0.25 * a.size, a.x + a.w, a.y + 0.8 * a.size + (a.lines - 1) * a.size * 1.2];
    return [0, 0, 0, 0];
  }

  function shiftAnnot(a, dx, dy) {
    const b = { ...a };
    if (a.rects) b.rects = a.rects.map((r) => [r[0] + dx, r[1] + dy, r[2] + dx, r[3] + dy]);
    if (a.r) b.r = [a.r[0] + dx, a.r[1] + dy, a.r[2] + dx, a.r[3] + dy];
    if (a.cover) b.cover = [a.cover[0] + dx, a.cover[1] + dy, a.cover[2] + dx, a.cover[3] + dy];
    if (a.p) b.p = a.p.map(([x, y]) => [x + dx, y + dy]);
    if (a.x !== undefined) { b.x = a.x + dx; b.y = a.y + dy; }
    return b;
  }

  function hitAt(uid, x, y, tol) {
    for (let i = R.annots.length - 1; i >= 0; i--) {
      const a = R.annots[i];
      if (a.uid !== uid) continue;
      const b = boxOf(a);
      if (x >= b[0] - tol && x <= b[2] + tol && y >= b[1] - tol && y <= b[3] + tol) return a;
    }
    return null;
  }

  // Dessin d'une annotation sur le canevas de la page (coordonnées d'affichage)
  function drawOn(ctx, vp, a, selected) {
    const s = vp.scale;
    const col = a.color || '#000000';
    const rectV = (r) => {
      const [X1, Y1] = P(vp, r[0], r[1]);
      const [X2, Y2] = P(vp, r[2], r[3]);
      return [Math.min(X1, X2), Math.min(Y1, Y2), Math.abs(X2 - X1), Math.abs(Y2 - Y1)];
    };
    ctx.save();
    ctx.lineJoin = 'round';
    ctx.lineCap = 'round';
    switch (a.type) {
      case 'hl':
        ctx.globalCompositeOperation = 'multiply';
        ctx.fillStyle = 'rgba(255, 224, 0, 0.5)';
        a.rects.forEach((r) => ctx.fillRect(...rectV(r)));
        break;
      case 'ul':
      case 'st':
        ctx.strokeStyle = col;
        ctx.lineWidth = Math.max(1, s * 0.9);
        a.rects.forEach((r) => {
          const y = a.type === 'ul' ? r[1] + 0.8 : (r[1] + r[3]) / 2;
          const [X1, Y1] = P(vp, r[0], y);
          const [X2] = P(vp, r[2], y);
          ctx.beginPath(); ctx.moveTo(X1, Y1); ctx.lineTo(X2, Y1); ctx.stroke();
        });
        break;
      case 'rect': {
        ctx.strokeStyle = col;
        ctx.lineWidth = Math.max(1, a.w * s);
        const [x, y, w, h] = rectV(a.r);
        ctx.strokeRect(x, y, w, h);
        break;
      }
      case 'ell': {
        ctx.strokeStyle = col;
        ctx.lineWidth = Math.max(1, a.w * s);
        const [x, y, w, h] = rectV(a.r);
        ctx.beginPath();
        ctx.ellipse(x + w / 2, y + h / 2, w / 2, h / 2, 0, 0, Math.PI * 2);
        ctx.stroke();
        break;
      }
      case 'line':
      case 'arrow': {
        ctx.strokeStyle = col;
        ctx.fillStyle = col;
        ctx.lineWidth = Math.max(1, a.w * s);
        const [A, B] = a.p.map(([x, y]) => P(vp, x, y));
        ctx.beginPath(); ctx.moveTo(A[0], A[1]); ctx.lineTo(B[0], B[1]); ctx.stroke();
        if (a.type === 'arrow') {
          const ang = Math.atan2(B[1] - A[1], B[0] - A[0]);
          const L = 10 + a.w * 2;
          ctx.beginPath();
          ctx.moveTo(B[0], B[1]);
          ctx.lineTo(B[0] - L * Math.cos(ang - 0.45), B[1] - L * Math.sin(ang - 0.45));
          ctx.lineTo(B[0] - L * Math.cos(ang + 0.45), B[1] - L * Math.sin(ang + 0.45));
          ctx.closePath();
          ctx.fill();
        }
        break;
      }
      case 'ink':
        ctx.strokeStyle = col;
        ctx.lineWidth = Math.max(1, a.w * s);
        ctx.beginPath();
        a.p.forEach(([x, y], i) => {
          const [X, Y] = P(vp, x, y);
          if (i) ctx.lineTo(X, Y); else ctx.moveTo(X, Y);
        });
        ctx.stroke();
        break;
      case 'text':
        ctx.fillStyle = col;
        ctx.font = `${a.size * s}px Helvetica, Arial, sans-serif`;
        ctx.textBaseline = 'alphabetic';
        a.text.split('\n').forEach((t, k) => {
          const [X, Y] = P(vp, a.x, a.y - k * a.size * 1.2);
          ctx.fillText(t, X, Y);
        });
        break;
      case 'note': {
        ctx.fillStyle = '#fff6b0';
        ctx.strokeStyle = '#c9a400';
        ctx.lineWidth = 0.8 * s;
        const [x, y, w, h] = rectV(a.r);
        ctx.fillRect(x, y, w, h);
        ctx.strokeRect(x, y, w, h);
        ctx.fillStyle = col;
        ctx.font = `${a.size * s}px Helvetica, Arial, sans-serif`;
        a.text.split('\n').forEach((t, k) => {
          const [X, Y] = P(vp, a.r[0] + 5, a.r[3] - 5 - a.size * 0.8 - k * a.size * 1.2);
          ctx.fillText(t, X, Y);
        });
        break;
      }
      case 'img': {
        const im = getImg(a.src);
        const [x, y, w, h] = rectV(a.r);
        if (im.complete && im.naturalWidth) ctx.drawImage(im, x, y, w, h);
        break;
      }
      case 'rep': {
        const [x, y, w, h] = rectV(a.cover);
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(x, y, w, h);
        const fs = fitSize(a.text, a.size, a.w);
        ctx.fillStyle = col;
        ctx.font = `${fs * s}px Helvetica, Arial, sans-serif`;
        a.text.split('\n').forEach((t, k) => {
          const [X, Y] = P(vp, a.x, a.y - k * fs * 1.2);
          ctx.fillText(t, X, Y);
        });
        break;
      }
      case 'mask': {
        ctx.fillStyle = '#000000';
        const [x, y, w, h] = rectV(a.r);
        ctx.fillRect(x, y, w, h);
        break;
      }
      default: break;
    }
    if (selected) {
      const [x, y, w, h] = rectV(boxOf(a));
      ctx.setLineDash([4, 3]);
      ctx.strokeStyle = '#2f5bff';
      ctx.lineWidth = 1;
      ctx.strokeRect(x - 2, y - 2, w + 4, h + 4);
    }
    ctx.restore();
  }

  // Réduit la taille d'un texte pour qu'il tienne dans la largeur d'origine (remplacement)
  function fitSize(text, size, maxW) {
    const w = measure(text, size);
    return maxW > 0 && w > maxW ? Math.max(size * 0.6, size * maxW / w) : size;
  }

  function paintAnnots(d) {
    const uid = +d.dataset.uid;
    const cv = d.querySelector('.an-cv');
    if (!cv) return;
    const vp = d._vp;
    const dpr = Math.min(2, window.devicePixelRatio || 1);
    sizeCanvas(cv, vp.width, vp.height, dpr);
    const ctx = cv.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, vp.width, vp.height);
    R.annots.filter((a) => a.uid === uid).forEach((a) => drawOn(ctx, vp, a, a.id === R.sel));
    if (R.preview && R.preview.uid === uid) drawOn(ctx, vp, R.preview, false);
    if (R.flash && R.flash.uid === uid) {
      const [x1, y1] = P(vp, R.flash.box[0], R.flash.box[1]);
      const [x2, y2] = P(vp, R.flash.box[2], R.flash.box[3]);
      ctx.fillStyle = 'rgba(255, 120, 0, 0.35)';
      ctx.fillRect(Math.min(x1, x2), Math.min(y1, y2), Math.abs(x2 - x1), Math.abs(y2 - y1));
    }
  }

  /* ---------- Historique (annuler / rétablir) ---------- */
  function pushHistory() {
    R.undo.push({ annots: R.annots, pages: R.pages });
    if (R.undo.length > 100) R.undo.shift();
    R.redo = [];
  }
  function markDirty() {
    api.setDirty(true);
  }
  function restoreSnap(snap, forward) {
    const pagesChanged = snap.pages.length !== R.pages.length || snap.pages.some((p, i) => p.uid !== R.pages[i]?.uid || p.rot !== R.pages[i]?.rot);
    R.annots = snap.annots;
    R.pages = snap.pages;
    if (pagesChanged) buildPages(Math.min(R.cur, R.pages.length - 1));
    else repaintAll();
    markDirty();
    return forward;
  }
  function undo() {
    if (!R.undo.length) return status('Rien à annuler dans le PDF.');
    R.redo.push({ annots: R.annots, pages: R.pages });
    restoreSnap(R.undo.pop());
  }
  function redo() {
    if (!R.redo.length) return status('Rien à rétablir dans le PDF.');
    R.undo.push({ annots: R.annots, pages: R.pages });
    restoreSnap(R.redo.pop());
  }

  function addAnnot(a) {
    pushHistory();
    a.id = R.nid++;
    R.annots = [...R.annots, a];
    markDirty();
    repaint(a.uid);
    return a;
  }

  /* ---------- Outils : sélection de l'outil et indications ---------- */
  function updateToolUi() {
    host.querySelectorAll('[data-tool]').forEach((b) => {
      const on = b.dataset.tool === R.tool;
      b.classList.toggle('on', on);
      b.setAttribute('aria-pressed', String(on));
    });
    $('#r-hint').textContent = HINT[R.tool] || '';
    R.els.forEach((d) => {
      d.classList.toggle('tool-draw', ['rect', 'ell', 'line', 'arrow', 'ink', 'img', 'sig'].includes(R.tool));
      d.classList.toggle('tool-text', R.tool === 'text');
      d.classList.toggle('tool-note', R.tool === 'note');
      d.classList.toggle('tool-edit', R.tool === 'edit');
      const tl = d.querySelector('.textLayer');
      if (tl) tl.style.pointerEvents = ['rect', 'ell', 'line', 'arrow', 'ink', 'img', 'sig', 'text', 'note'].includes(R.tool) ? 'none' : '';
      d.querySelectorAll('.hits').forEach((n) => n.remove());
    });
    if (R.tool === 'edit') R.els.forEach((d) => { if (d.dataset.done) buildHits(d); });
  }
  function setTool(t) {
    closeEditor(true);
    if (t !== 'sel') setAnnotating(true);
    R.tool = t;
    R.sel = null;
    R.pending = (t === 'img' || t === 'sig') ? R.pending : null;
    updateToolUi();
    repaintAll();
  }
  host.addEventListener('click', (e) => {
    const b = e.target.closest('[data-tool]');
    if (b) {
      if (b.dataset.tool === 'img') return pickImage();
      if (b.dataset.tool === 'sig') return openSignature();
      setTool(b.dataset.tool);
    }
  });
  $('#r-col').addEventListener('input', (e) => { R.color = e.target.value; });
  $('#r-size').addEventListener('change', (e) => { R.size = Number(e.target.value); });

  /* ---------- Édition du texte existant ---------- */
  // Zone cliquable : un mot ou un segment du PDF (les textes tournés ne sont pas modifiables)
  function itemBox(it) {
    const t = it.transform;
    if (Math.abs(t[1]) > 0.5 || Math.abs(t[2]) > 0.5) return null;
    const fs = Math.abs(t[3]) || Math.abs(t[0]) || it.height || 10;
    const x = t[4];
    const y = t[5];
    return { x, y, w: it.width, fs, box: [x, y - 0.22 * fs, x + it.width, y + 0.8 * fs] };
  }

  async function buildHits(d) {
    const pg = pageOf(+d.dataset.uid);
    if (!pg || pg.src == null) return;
    const info = await infoOf(pg);
    const tc = await info.page.getTextContent();
    d.querySelectorAll('.hits').forEach((n) => n.remove());
    const layer = document.createElement('div');
    layer.className = 'hits';
    layer.style.cssText = 'position:absolute;inset:0;z-index:3';
    tc.items.forEach((it) => {
      if (!it.str.trim()) return;
      const ib = itemBox(it);
      if (!ib) return;
      const r = d._vp.convertToViewportRectangle(ib.box);
      const div = document.createElement('div');
      div.className = 'hit';
      div.style.left = `${Math.min(r[0], r[2])}px`;
      div.style.top = `${Math.min(r[1], r[3])}px`;
      div.style.width = `${Math.abs(r[2] - r[0])}px`;
      div.style.height = `${Math.abs(r[3] - r[1])}px`;
      div.dataset.x = ib.x;
      div.dataset.y = ib.y;
      div.dataset.w = ib.w;
      div.dataset.fs = ib.fs;
      div.dataset.str = it.str;
      layer.append(div);
    });
    d.append(layer);
  }

  /* ---------- Éditeur en place (zone de texte, note, remplacement) ---------- */
  function openEditor(d, p, kind, init) {
    closeEditor(true);
    const size = init ? init.size : R.size;
    const ed = document.createElement('div');
    ed.className = 'r-ed';
    ed.contentEditable = 'true';
    ed.spellcheck = false;
    const vp = d._vp;
    const [X, Y] = P(vp, p.x, p.y);
    ed.style.left = `${init ? init.X : X}px`;
    ed.style.top = `${(init ? init.Y : Y) - size * vp.scale}px`;
    ed.style.fontSize = `${size * vp.scale}px`;
    ed.style.color = kind === 'rep' ? '#000' : R.color;
    if (kind === 'rep' && init.w) ed.style.minWidth = `${init.w * vp.scale}px`;
    if (kind === 'note') ed.style.background = '#fff6b0';
    ed.textContent = init ? init.text : '';
    d.append(ed);
    R.editing = { ed, d, p, kind, init, size };
    ed.focus();
    const range = document.createRange();
    range.selectNodeContents(ed);
    range.collapse(false);
    const s = getSelection();
    s.removeAllRanges();
    s.addRange(range);
    ed.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') { e.preventDefault(); closeEditor(false); }
      else if (e.key === 'Enter' && (kind === 'rep' || e.ctrlKey || e.metaKey)) { e.preventDefault(); closeEditor(true); }
    });
    ed.addEventListener('blur', () => setTimeout(() => closeEditor(true), 0));
  }

  function closeEditor(save) {
    const e = R.editing;
    if (!e) return;
    R.editing = null;
    const text = e.ed.innerText.replace(/\n$/, '');
    e.ed.remove();
    if (!save) return;
    if (e.kind === 'rep') return applyReplace(e, text);
    if (!text.trim()) return;
    const lines = text.split('\n');
    const w = Math.max(...lines.map((t) => measure(wa(t), e.size)));
    const uid = +e.d.dataset.uid;
    if (e.kind === 'note') {
      const h = lines.length * e.size * 1.2 + 8;
      addAnnot({ type: 'note', uid, color: R.color, size: e.size, text, r: [e.p.x, e.p.y - h, e.p.x + w + 10, e.p.y] });
    } else {
      addAnnot({ type: 'text', uid, color: R.color, size: e.size, text, x: e.p.x, y: e.p.y, w, lines: lines.length });
    }
  }

  // Remplacement : un seul segment du PDF est couvert par du texte blanc puis réécrit
  function applyReplace(e, text) {
    const uid = +e.d.dataset.uid;
    const it = e.init.item;
    const existing = R.annots.find((a) => a.type === 'rep' && a.uid === uid && Math.abs(a.x - it.x) < 0.5 && Math.abs(a.y - it.y) < 0.5);
    if (!text.trim() || text === it.orig) {
      if (existing) { pushHistory(); R.annots = R.annots.filter((a) => a !== existing); markDirty(); repaint(uid); }
      return;
    }
    const cover = [it.x, it.y - 0.22 * it.fs, it.x + it.w, it.y + 0.8 * it.fs];
    if (existing) {
      pushHistory();
      R.annots = R.annots.map((a) => (a === existing ? { ...a, text, color: R.color } : a));
      markDirty();
      return repaint(uid);
    }
    addAnnot({ type: 'rep', uid, x: it.x, y: it.y, size: it.fs, w: it.w, cover, text, orig: it.orig, color: '#000000' });
  }

  /* ---------- Pointeur : sélection, déplacement, formes, texte ---------- */
  const localPt = (d, e) => {
    const r = d.getBoundingClientRect();
    const X = e.clientX - r.left;
    const Y = e.clientY - r.top;
    const [x, y] = d._vp.convertToPdfPoint(X, Y);
    return { x, y, X, Y };
  };

  function onDown(e) {
    if (e.button !== 0 || R.editing || !R.doc) return;
    if (e.target.closest('.r-ed')) return;
    const d = e.target.closest('.pg');
    if (!d) return;
    const uid = +d.dataset.uid;
    const p = localPt(d, e);
    if (e.target.closest('.hit')) {
      e.preventDefault();
      const h = e.target.closest('.hit');
      const x = +h.dataset.x;
      const y = +h.dataset.y;
      const existing = R.annots.find((a) => a.type === 'rep' && a.uid === uid && Math.abs(a.x - x) < 0.5 && Math.abs(a.y - y) < 0.5);
      const [X, Y] = P(d._vp, x, y);
      return openEditor(d, { x, y }, 'rep', {
        X, Y, size: +h.dataset.fs, w: +h.dataset.w, text: existing ? existing.text : h.dataset.str,
        item: { x, y, w: +h.dataset.w, fs: +h.dataset.fs, orig: h.dataset.str },
      });
    }
    if (R.tool === 'sel') {
      const a = hitAt(uid, p.x, p.y, 3);
      R.sel = a ? a.id : null;
      repaint(uid);
      if (a) {
        e.preventDefault();
        R.drag = { type: 'move', d, uid, start: p, orig: a, snap: { annots: R.annots, pages: R.pages }, moved: false };
      }
      return;
    }
    if (['hl', 'ul', 'st', 'edit'].includes(R.tool)) return;
    e.preventDefault();
    if (R.tool === 'text' || R.tool === 'note') return openEditor(d, p, R.tool, null);
    if (R.tool === 'img' || R.tool === 'sig') {
      if (R.pending) placePending(d, p);
      return;
    }
    R.drag = { type: 'shape', d, uid, start: p, pts: [p], cur: p };
  }

  document.addEventListener('pointermove', (e) => {
    const g = R.drag;
    if (!g || !g.d.isConnected) return;
    const p = localPt(g.d, e);
    if (g.type === 'move') {
      const dx = p.x - g.start.x;
      const dy = p.y - g.start.y;
      if (!g.moved && Math.hypot(dx, dy) < 2) return;
      g.moved = true;
      R.annots = R.annots.map((a) => (a.id === g.orig.id ? shiftAnnot(g.orig, dx, dy) : a));
      repaint(g.uid);
      return;
    }
    g.cur = p;
    if (R.tool === 'ink') g.pts.push(p);
    R.preview = previewOf(g);
    repaint(g.uid);
  });

  document.addEventListener('pointerup', () => {
    const g = R.drag;
    if (!g) return;
    R.drag = null;
    if (g.type === 'move') {
      if (g.moved) {
        R.undo.push(g.snap);
        R.redo = [];
        markDirty();
      }
      return repaint(g.uid);
    }
    R.preview = null;
    const a = finishShape(g);
    if (a) addAnnot(a);
    else repaint(g.uid);
  });

  function previewOf(g) {
    return finishShape(g, true);
  }

  // Forme créée par glisser : rectangle, ellipse, ligne, flèche ou tracé
  function finishShape(g, preview) {
    const s = g.start;
    const e = g.cur;
    const size = Math.hypot(e.x - s.x, e.y - s.y);
    const base = { uid: g.uid, color: R.color, w: 2 };
    if (R.tool === 'rect' || R.tool === 'ell') {
      if (!preview && Math.abs(e.x - s.x) < 2 && Math.abs(e.y - s.y) < 2) return null;
      return { ...base, type: R.tool === 'rect' ? 'rect' : 'ell', r: [Math.min(s.x, e.x), Math.min(s.y, e.y), Math.max(s.x, e.x), Math.max(s.y, e.y)] };
    }
    if (R.tool === 'line' || R.tool === 'arrow') {
      if (!preview && size < 2) return null;
      return { ...base, type: R.tool, p: [[s.x, s.y], [e.x, e.y]] };
    }
    if (R.tool === 'ink') {
      if (!preview && g.pts.length < 2) return null;
      return { ...base, type: 'ink', p: g.pts.map((q) => [q.x, q.y]) };
    }
    return null;
  }

  /* ---------- Images et signature ---------- */
  function pickImage() {
    const inp = Object.assign(document.createElement('input'), { type: 'file', accept: 'image/*', hidden: true });
    document.body.append(inp);
    inp.addEventListener('change', async () => {
      const f = inp.files[0];
      inp.remove();
      if (!f) return;
      const data = await imageDataUrl(f);
      R.pending = data;
      setTool('img');
      toast('Clique sur la page pour placer l’image.');
    });
    inp.click();
  }

  async function imageDataUrl(file) {
    const url = URL.createObjectURL(file);
    const im = new Image();
    await new Promise((ok, ko) => { im.onload = ok; im.onerror = ko; im.src = url; });
    const keepJpg = file.type === 'image/jpeg';
    const canvas = Object.assign(document.createElement('canvas'), { width: im.naturalWidth, height: im.naturalHeight });
    const ctx = canvas.getContext('2d');
    if (keepJpg) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height); }
    ctx.drawImage(im, 0, 0);
    URL.revokeObjectURL(url);
    return { src: canvas.toDataURL(keepJpg ? 'image/jpeg' : 'image/png', 0.92), w: im.naturalWidth, h: im.naturalHeight };
  }

  function placePending(d, p) {
    const pend = R.pending;
    const maxW = 220;
    const k = Math.min(1, maxW / pend.w);
    const w = pend.w * k;
    const h = pend.h * k;
    addAnnot({ type: 'img', uid: +d.dataset.uid, src: pend.src, r: [p.x, p.y - h, p.x + w, p.y] });
    if (R.tool === 'sig') toast('Signature placée. Tu peux la déplacer.');
  }

  function openSignature() {
    const dlg = $('#sig-dlg') || createSigDialog();
    const cv = dlg.querySelector('canvas');
    const ctx = cv.getContext('2d');
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, cv.width, cv.height);
    ctx.lineWidth = 2.6;
    ctx.lineCap = 'round';
    ctx.strokeStyle = '#111';
    dlg.showModal();
  }

  function createSigDialog() {
    const dlg = document.createElement('dialog');
    dlg.id = 'sig-dlg';
    dlg.className = 'dlg';
    dlg.innerHTML = `<div class="dlg-body"><button type="button" class="icon-btn dlg-x" data-close aria-label="Fermer">${ico('x')}</button>
      <h2 class="with-ic">${ico('signature')}Signature</h2><p>Dessine ta signature avec la souris ou le doigt.</p>
      <canvas class="sig" width="900" height="360"></canvas>
      <div class="dlg-actions"><button type="button" class="btn" id="sig-clear">Effacer</button><span class="grow"></span>
      <button type="button" class="btn" data-close>Annuler</button><button type="button" class="btn primary" id="sig-ok">Utiliser</button></div></div>`;
    document.body.append(dlg);
    const cv = dlg.querySelector('canvas');
    let drawing = false;
    const pos = (e) => { const r = cv.getBoundingClientRect(); return [(e.clientX - r.left) * cv.width / r.width, (e.clientY - r.top) * cv.height / r.height]; };
    cv.addEventListener('pointerdown', (e) => {
      drawing = true;
      const ctx = cv.getContext('2d');
      const [x, y] = pos(e);
      ctx.beginPath();
      ctx.moveTo(x, y);
      cv.setPointerCapture(e.pointerId);
    });
    cv.addEventListener('pointermove', (e) => {
      if (!drawing) return;
      const ctx = cv.getContext('2d');
      const [x, y] = pos(e);
      ctx.lineTo(x, y);
      ctx.stroke();
    });
    cv.addEventListener('pointerup', () => { drawing = false; });
    dlg.querySelector('#sig-clear').addEventListener('click', () => cv.getContext('2d').clearRect(0, 0, cv.width, cv.height));
    dlg.querySelector('#sig-ok').addEventListener('click', () => {
      // Recadrage autour du tracé pour une signature nette
      const ctx = cv.getContext('2d');
      const data = ctx.getImageData(0, 0, cv.width, cv.height).data;
      let x0 = cv.width; let y0 = cv.height; let x1 = 0; let y1 = 0;
      for (let y = 0; y < cv.height; y++) for (let x = 0; x < cv.width; x++) {
        if (data[(y * cv.width + x) * 4 + 3] > 10) { x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x); y1 = Math.max(y1, y); }
      }
      if (x1 <= x0) return toast('Dessine ta signature avant de valider.', 'err');
      const pad = 10;
      const out = Object.assign(document.createElement('canvas'), { width: x1 - x0 + 2 * pad, height: y1 - y0 + 2 * pad });
      out.getContext('2d').drawImage(cv, x0 - pad, y0 - pad, out.width, out.height, 0, 0, out.width, out.height);
      dlg.close();
      R.pending = { src: out.toDataURL('image/png'), w: out.width / 2, h: out.height / 2 };
      setTool('sig');
      toast('Clique sur la page pour placer la signature.');
    });
    return dlg;
  }

  /* ---------- Clavier ---------- */
  document.addEventListener('keydown', (e) => {
    if (S.view !== 'pdf' || !R.doc) return;
    const ctrl = e.ctrlKey || e.metaKey;
    const tgt = document.activeElement;
    if (document.querySelector('dialog[open]')) return;
    if (ctrl && e.key.toLowerCase() === 'z' && !e.shiftKey && !R.editing) { e.preventDefault(); return undo(); }
    if (ctrl && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey)) && !R.editing) { e.preventDefault(); return redo(); }
    if (ctrl && e.key.toLowerCase() === 'f') { e.preventDefault(); return qIn.focus(); }
    if (R.editing) return;
    if (['INPUT', 'SELECT', 'TEXTAREA'].includes(tgt.tagName)) return;
    if ((e.key === 'Delete' || e.key === 'Backspace') && R.sel) { e.preventDefault(); return eraseSel(); }
    if (ctrl || e.altKey) return;
    const k = e.key;
    if (k === 'PageDown' || (k === ' ' && !e.shiftKey)) { e.preventDefault(); return goTo(R.cur + step()); }
    if (k === 'PageUp' || (k === ' ' && e.shiftKey)) { e.preventDefault(); return goTo(R.cur - step()); }
    if (isPaged() && (k === 'ArrowRight' || k === 'ArrowDown')) { e.preventDefault(); return goTo(R.cur + step()); }
    if (isPaged() && (k === 'ArrowLeft' || k === 'ArrowUp')) { e.preventDefault(); return goTo(R.cur - step()); }
    if (!isPaged() && (k === 'ArrowDown' || k === 'ArrowUp')) { e.preventDefault(); return view.scrollBy({ top: k === 'ArrowDown' ? 70 : -70 }); }
    if (k === 'Home') { e.preventDefault(); return goTo(0); }
    if (k === 'End') { e.preventDefault(); return goTo(R.pages.length - 1); }
    if (k === '+' || k === '=') { e.preventDefault(); return zoomIn(); }
    if (k === '-') { e.preventDefault(); return zoomOut(); }
    if (k === 'f' || k === 'F') return toggleFull();
    if (k === 'Escape') { R.sel = null; if (R.tool !== 'sel') setTool('sel'); else repaintAll(); R.pending = null; return; }
    const tool = { v: 'sel', t: 'text', n: 'note' }[k.toLowerCase()];
    if (tool) setTool(tool);
  });

  function eraseSel() {
    if (!R.sel) return;
    pushHistory();
    const uid = (R.annots.find((a) => a.id === R.sel) || {}).uid;
    R.annots = R.annots.filter((a) => a.id !== R.sel);
    R.sel = null;
    markDirty();
    if (uid !== undefined) repaint(uid);
  }
  $('#r-erase').addEventListener('click', eraseSel);

  /* ---------- Navigation, zoom et affichage ---------- */
  $('#r-prev').addEventListener('click', () => goTo(R.cur - step()));
  $('#r-next').addEventListener('click', () => goTo(R.cur + step()));
  $('#r-pg').addEventListener('change', (e) => {
    const n = Number(e.target.value);
    if (Number.isFinite(n)) goTo(n - 1);
  });
  $('#r-zin').addEventListener('click', zoomIn);
  $('#r-zout').addEventListener('click', zoomOut);
  $('#r-zsel').addEventListener('change', (e) => {
    const v = e.target.value;
    if (v === 'custom') return;
    applyZoom(['w', 'p', 'h'].includes(v) ? v : Number(v));
  });
  $('#r-side-t').addEventListener('click', () => { side.hidden = !side.hidden; });
  host.querySelectorAll('[data-layout]').forEach((b) => b.addEventListener('click', () => setLayout(b.dataset.layout)));
  $('#r-look').addEventListener('click', openLook);
  $('#r-tts').addEventListener('click', toggleTts);
  $('#r-full').addEventListener('click', toggleFull);
  $('#r-annot').addEventListener('click', () => setAnnotating(!R.annotating));
  $('#r-annot-off').addEventListener('click', () => setAnnotating(false));

  // Molette + Ctrl : zoom
  view.addEventListener('wheel', (e) => {
    if (!(e.ctrlKey || e.metaKey) || !R.doc) return;
    e.preventDefault();
    if (e.deltaY < 0) zoomIn();
    else zoomOut();
  }, { passive: false });

  // Le zoom suit la taille de la fenêtre quand il est réglé sur « largeur », « page » ou « hauteur »
  let rzT = 0;
  new ResizeObserver(() => {
    clearTimeout(rzT);
    rzT = setTimeout(() => { if (R.doc && typeof R.zoomMode === 'string') applyZoom(R.zoomMode); }, 150);
  }).observe(view);

  // Menu « plus d'options »
  const moreBtn = $('#r-more');
  const morePop = $('#r-more-pop');
  moreBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    const open = morePop.hidden;
    morePop.hidden = !open;
    moreBtn.setAttribute('aria-expanded', String(open));
  });
  document.addEventListener('click', (e) => {
    if (!morePop.hidden && !e.target.closest('#r-more, #r-more-pop')) {
      morePop.hidden = true;
      moreBtn.setAttribute('aria-expanded', 'false');
    }
  });
  morePop.addEventListener('click', (e) => { if (e.target.closest('button')) morePop.hidden = true; });
  $('#r-close2').addEventListener('click', close);

  // Les réglages changés dans la fenêtre des préférences s'appliquent au PDF ouvert
  function syncFromPrefs() {
    R.look = { preset: api.prefs.get('pdfLook'), bright: api.prefs.get('pdfBright'), contrast: api.prefs.get('pdfContrast') };
    applyLook();
    if (R.layout !== api.prefs.get('pdfLayout')) setLayout(api.prefs.get('pdfLayout'));
  }
  api.on('pref', ({ key }) => {
    if (!R.doc) return;
    if (key === 'pdfLayout' && api.prefs.get('pdfLayout') !== R.layout) setLayout(api.prefs.get('pdfLayout'));
    if (key === 'pdfLook' || key === 'pdfBright' || key === 'pdfContrast' || key === '*') syncFromPrefs();
  });

  /* ---------- Pages : pivoter, insérer, supprimer, ordonner ---------- */
  function curPage() { return R.pages[R.cur]; }
  function editPages(fn) {
    if (!R.doc) return;
    pushHistory();
    R.pages = fn(R.pages.slice());
    markDirty();
    buildPages(Math.min(R.cur, R.pages.length - 1));
  }
  $('#r-rot').addEventListener('click', () => { const c = curPage(); if (c) editPages((ps) => ps.map((p) => (p.uid === c.uid ? { ...p, rot: (p.rot + 90) % 360 } : p))); });
  $('#r-add').addEventListener('click', () => editPages((ps) => { ps.splice(R.cur + 1, 0, { uid: R.uid++, src: null, rot: 0 }); return ps; }));
  $('#r-up').addEventListener('click', () => { if (R.cur > 0) editPages((ps) => { [ps[R.cur - 1], ps[R.cur]] = [ps[R.cur], ps[R.cur - 1]]; return ps; }); });
  $('#r-down').addEventListener('click', () => { if (R.cur < R.pages.length - 1) editPages((ps) => { [ps[R.cur + 1], ps[R.cur]] = [ps[R.cur], ps[R.cur + 1]]; return ps; }); });
  $('#r-del').addEventListener('click', () => {
    if (R.pages.length < 2) return toast('Un PDF doit garder au moins une page.', 'err');
    const c = curPage();
    if (!confirm(`Supprimer la page ${R.cur + 1} ?`)) return;
    pushHistory();
    R.annots = R.annots.filter((a) => a.uid !== c.uid);
    R.pages = R.pages.filter((p) => p.uid !== c.uid);
    markDirty();
    buildPages(Math.min(R.cur, R.pages.length - 1));
  });

  /* ---------- Recherche : Entrée = résultat suivant, Maj+Entrée = précédent ---------- */
  async function search(term) {
    const low = term.toLowerCase();
    const out = [];
    for (const pg of R.pages) {
      if (pg.src == null) continue;
      const info = await infoOf(pg);
      const tc = await info.page.getTextContent();
      let text = '';
      const starts = [];
      for (const it of tc.items) { starts.push(text.length); text += it.str + (it.hasEOL ? ' ' : ''); }
      const lt = text.toLowerCase();
      let k = lt.indexOf(low);
      while (k >= 0 && out.length < 300) {
        let j = starts.length - 1;
        while (j > 0 && starts[j] > k) j--;
        const ib = tc.items[j] ? itemBox(tc.items[j]) : null;
        out.push({ uid: pg.uid, page: R.pages.indexOf(pg) + 1, snip: text.slice(Math.max(0, k - 28), k + term.length + 28).replace(/\s+/g, ' '), box: ib ? ib.box : null });
        k = lt.indexOf(low, k + low.length);
      }
      if (out.length >= 300) break;
    }
    return out;
  }
  function updateHitCount() {
    const n = R.hits.length;
    $('#r-qn').textContent = n ? `${R.hitI + 1} / ${n}` : (R.hitQ ? '0' : '');
  }
  function renderResults() {
    const res = $('#r-res');
    res.innerHTML = '';
    if (!R.hits.length) {
      const p = document.createElement('p');
      p.className = 'r-note';
      p.textContent = R.hitQ ? 'Aucun résultat.' : 'Tape un mot dans la recherche, puis Entrée.';
      res.append(p);
      return;
    }
    R.hits.forEach((r, k) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = k === R.hitI ? 'on' : '';
      b.innerHTML = `<b>Page ${r.page}</b>`;
      const t = document.createElement('span');
      t.textContent = `…${r.snip}…`;
      b.append(t);
      b.addEventListener('click', () => jumpHit(k));
      res.append(b);
    });
  }
  function jumpHit(k) {
    const n = R.hits.length;
    if (!n) return;
    R.hitI = ((k % n) + n) % n;
    const r = R.hits[R.hitI];
    const idx = pageIndex(r.uid);
    if (idx >= 0) {
      if (isPaged()) { R.cur = idx; showPaged(); }
      else {
        R.cur = idx;
        syncNav();
        R.els.get(r.uid)?.scrollIntoView({ block: 'center', behavior: motion() });
      }
    }
    if (r.box) {
      R.flash = { uid: r.uid, box: r.box };
      repaint(r.uid);
      clearTimeout(R.flashT);
      R.flashT = setTimeout(() => { R.flash = null; repaint(r.uid); }, 1600);
    }
    updateHitCount();
    renderResults();
    status(`${n} résultat${n > 1 ? 's' : ''} pour « ${R.hitQ} » · ${R.hitI + 1} sur ${n}`);
  }
  qIn.addEventListener('keydown', async (e) => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const term = qIn.value.trim();
    if (!term || !R.doc) return;
    if (term !== R.hitQ) {
      status('Recherche…', 'busy');
      R.hits = await search(term);
      R.hitQ = term;
      R.hitI = -1;
      showPanel('results');
      side.hidden = false;
      renderResults();
      if (R.hits.length) jumpHit(0);
      else { updateHitCount(); status(`Aucun résultat pour « ${term} »`); }
    } else {
      jumpHit(R.hitI + (e.shiftKey ? -1 : 1));
    }
  });
  qIn.addEventListener('input', () => {
    if (qIn.value.trim()) return;
    R.hits = [];
    R.hitQ = '';
    R.hitI = -1;
    updateHitCount();
    renderResults();
  });
  $('#r-qprev').addEventListener('click', () => { if (R.hits.length) jumpHit(R.hitI - 1); });
  $('#r-qnext').addEventListener('click', () => { if (R.hits.length) jumpHit(R.hitI + 1); });

  /* ---------- Propriétés ---------- */
  function openMeta() {
    let dlg = $('#meta-dlg');
    if (!dlg) {
      dlg = document.createElement('dialog');
      dlg.id = 'meta-dlg';
      dlg.className = 'dlg dlg-sm';
      dlg.innerHTML = `<form method="dialog" class="dlg-body" id="meta-form"><button type="button" class="icon-btn dlg-x" data-close aria-label="Fermer">${ico('x')}</button>
        <h2 class="with-ic">${ico('info')}Propriétés du PDF</h2>
        <label class="field"><span>Titre</span><input type="text" id="m-title" maxlength="200"></label>
        <label class="field"><span>Auteur</span><input type="text" id="m-author" maxlength="200"></label>
        <label class="field"><span>Sujet</span><input type="text" id="m-subject" maxlength="200"></label>
        <div class="dlg-actions"><button type="button" class="btn" data-close>Annuler</button><button type="submit" class="btn primary">Valider</button></div></form>`;
      document.body.append(dlg);
      dlg.querySelector('#meta-form').addEventListener('submit', (e) => {
        e.preventDefault();
        R.meta = { title: dlg.querySelector('#m-title').value, author: dlg.querySelector('#m-author').value, subject: dlg.querySelector('#m-subject').value };
        markDirty();
        dlg.close();
        toast('Propriétés mises à jour (incluses à l’enregistrement).');
      });
    }
    dlg.querySelector('#m-title').value = R.meta.title ?? R.name;
    dlg.querySelector('#m-author').value = R.meta.author ?? '';
    dlg.querySelector('#m-subject').value = R.meta.subject ?? '';
    dlg.showModal();
  }
  $('#r-meta').addEventListener('click', openMeta);

  /* ---------- Écriture du PDF (pdf-lib) ---------- */
  async function pdfLib() {
    await api.loadScript('/vendor/pdf-lib.min.js');
    return window.PDFLib;
  }

  const bytesOf = (dataUrl) => Uint8Array.from(atob(dataUrl.split(',')[1]), (c) => c.charCodeAt(0));

  async function drawAnnotsPdf(L, out, page, uid, font) {
    for (const a of R.annots.filter((x) => x.uid === uid)) {
      const c = rgbOf(a.color || '#000000');
      const col = L.rgb(c[0], c[1], c[2]);
      switch (a.type) {
        case 'hl':
          a.rects.forEach((r) => page.drawRectangle({ x: r[0], y: r[1], width: r[2] - r[0], height: r[3] - r[1], color: L.rgb(1, 0.88, 0), opacity: 0.45 }));
          break;
        case 'ul':
          a.rects.forEach((r) => page.drawLine({ start: { x: r[0], y: r[1] + 0.8 }, end: { x: r[2], y: r[1] + 0.8 }, thickness: 0.9, color: col }));
          break;
        case 'st':
          a.rects.forEach((r) => { const y = (r[1] + r[3]) / 2; page.drawLine({ start: { x: r[0], y }, end: { x: r[2], y }, thickness: 0.9, color: col }); });
          break;
        case 'rect':
          page.drawRectangle({ x: a.r[0], y: a.r[1], width: a.r[2] - a.r[0], height: a.r[3] - a.r[1], borderColor: col, borderWidth: a.w });
          break;
        case 'ell': {
          const rx = (a.r[2] - a.r[0]) / 2;
          const ry = (a.r[3] - a.r[1]) / 2;
          page.drawEllipse({ x: a.r[0] + rx, y: a.r[1] + ry, xScale: rx, yScale: ry, borderColor: col, borderWidth: a.w });
          break;
        }
        case 'line':
        case 'arrow': {
          const [A, B] = a.p;
          page.drawLine({ start: { x: A[0], y: A[1] }, end: { x: B[0], y: B[1] }, thickness: a.w, color: col });
          if (a.type === 'arrow') {
            const ang = Math.atan2(B[1] - A[1], B[0] - A[0]);
            const Lh = 10 + a.w * 2;
            [0.45, -0.45].forEach((d2) => page.drawLine({ start: { x: B[0], y: B[1] }, end: { x: B[0] - Lh * Math.cos(ang + d2), y: B[1] - Lh * Math.sin(ang + d2) }, thickness: a.w, color: col }));
          }
          break;
        }
        case 'ink': {
          const x0 = Math.min(...a.p.map((q) => q[0]));
          const y1 = Math.max(...a.p.map((q) => q[1]));
          const path = a.p.map((q, i) => `${i ? 'L' : 'M'} ${q[0] - x0} ${y1 - q[1]}`).join(' ');
          page.drawSvgPath(path, { x: x0, y: y1, borderColor: col, borderWidth: a.w, borderLineCap: L.LineCapStyle.Round });
          break;
        }
        case 'text':
          a.text.split('\n').forEach((t, k) => page.drawText(wa(t), { x: a.x, y: a.y - k * a.size * 1.2, size: a.size, font, color: col }));
          break;
        case 'note': {
          page.drawRectangle({ x: a.r[0], y: a.r[1], width: a.r[2] - a.r[0], height: a.r[3] - a.r[1], color: L.rgb(1, 0.96, 0.69), borderColor: L.rgb(0.79, 0.64, 0), borderWidth: 0.8 });
          a.text.split('\n').forEach((t, k) => page.drawText(wa(t), { x: a.r[0] + 5, y: a.r[3] - 5 - a.size * 0.8 - k * a.size * 1.2, size: a.size, font, color: col }));
          break;
        }
        case 'img': {
          const bytes = bytesOf(a.src);
          const im = a.src.startsWith('data:image/png') ? await out.embedPng(bytes) : await out.embedJpg(bytes);
          page.drawImage(im, { x: a.r[0], y: a.r[1], width: a.r[2] - a.r[0], height: a.r[3] - a.r[1] });
          break;
        }
        case 'rep': {
          page.drawRectangle({ x: a.cover[0], y: a.cover[1], width: a.cover[2] - a.cover[0], height: a.cover[3] - a.cover[1], color: L.rgb(1, 1, 1) });
          const t = wa(a.text);
          const w = font.widthOfTextAtSize(t, a.size);
          const fs = a.w > 0 && w > a.w ? Math.max(a.size * 0.6, a.size * a.w / w) : a.size;
          page.drawText(t, { x: a.x, y: a.y, size: fs, font, color: L.rgb(0, 0, 0) });
          break;
        }
        case 'mask':
          page.drawRectangle({ x: a.r[0], y: a.r[1], width: a.r[2] - a.r[0], height: a.r[3] - a.r[1], color: L.rgb(0, 0, 0) });
          break;
        default: break;
      }
    }
  }

  async function compose() {
    const L = await pdfLib();
    const src = await L.PDFDocument.load(R.bytes.slice(), { ignoreEncryption: true });
    const out = await L.PDFDocument.create();
    const font = await out.embedFont(L.StandardFonts.Helvetica);
    const indices = R.pages.filter((p) => p.src != null).map((p) => p.src);
    const copied = indices.length ? await out.copyPages(src, indices) : [];
    let k = 0;
    for (const pg of R.pages) {
      let page;
      if (pg.src == null) page = out.addPage(A4.slice(2));
      else { page = copied[k++]; out.addPage(page); }
      if (pg.rot) page.setRotation(L.degrees((page.getRotation().angle + pg.rot) % 360));
      await drawAnnotsPdf(L, out, page, pg.uid, font);
    }
    if (R.meta.title !== undefined) out.setTitle(wa(R.meta.title).slice(0, 200));
    if (R.meta.author !== undefined) out.setAuthor(wa(R.meta.author).slice(0, 200));
    if (R.meta.subject !== undefined) out.setSubject(wa(R.meta.subject).slice(0, 200));
    return out.save({ useObjectStreams: true });
  }

  // Aplatissement : chaque page est rendue en image (texte caché et annotations inclus, rien n'est sélectionnable)
  async function flatten() {
    const L = await pdfLib();
    const out = await L.PDFDocument.create();
    for (let i = 0; i < R.pages.length; i++) {
      const pg = R.pages[i];
      status(`Aplatissement : page ${i + 1} / ${R.pages.length}`, 'busy');
      const info = await infoOf(pg);
      const vp = vpOf(pg, info, 2);
      const cv = Object.assign(document.createElement('canvas'), { width: Math.round(vp.width), height: Math.round(vp.height) });
      const ctx = cv.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, cv.width, cv.height);
      if (pg.src != null) await info.page.render({ canvasContext: ctx, viewport: vp }).promise;
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      R.annots.filter((a) => a.uid === pg.uid).forEach((a) => drawOn(ctx, vp, a, false));
      const blob = await new Promise((ok) => cv.toBlob(ok, 'image/jpeg', 0.9));
      const img = await out.embedJpg(new Uint8Array(await blob.arrayBuffer()));
      const page = out.addPage([vp.width / 2, vp.height / 2]);
      page.drawImage(img, { x: 0, y: 0, width: vp.width / 2, height: vp.height / 2 });
    }
    return out.save();
  }

  const baseName = () => (R.name || 'document').replace(/\.pdf$/i, '');

  async function save() {
    if (!R.doc) return;
    try {
      status('Enregistrement du PDF…', 'busy');
      const bytes = await compose();
      api.download(new Blob([bytes], { type: 'application/pdf' }), `${baseName()}.pdf`);
      api.setDirty(false);
      status(`PDF enregistré : ${baseName()}.pdf`, 'ok');
      toast(`PDF enregistré : ${baseName()}.pdf`);
    } catch (err) {
      status(`Erreur : ${api.errText(err)}`, 'err');
      toast(`Enregistrement impossible : ${api.errText(err)}`, 'err');
    }
  }

  $('#r-save').addEventListener('click', save);
  $('#r-flat').addEventListener('click', async () => {
    if (!R.doc) return;
    if (!confirm('Aplatir le PDF ? Chaque page devient une image : le texte n’est plus sélectionnable, mais les anciens mots cachés disparaissent réellement.')) return;
    try {
      const bytes = await flatten();
      api.download(new Blob([bytes], { type: 'application/pdf' }), `${baseName()}-aplati.pdf`);
      status(`PDF aplati : ${baseName()}-aplati.pdf`, 'ok');
      toast('PDF aplati et téléchargé.');
    } catch (err) {
      status(`Erreur : ${api.errText(err)}`, 'err');
      toast(`Aplatissement impossible : ${api.errText(err)}`, 'err');
    }
  });
  $('#r-print').addEventListener('click', async () => {
    if (!R.doc) return;
    const win = window.open('', '_blank');
    try {
      const bytes = await compose();
      const url = URL.createObjectURL(new Blob([bytes], { type: 'application/pdf' }));
      if (win) win.location.href = url;
      else toast('Autorise les fenêtres pop-up pour imprimer.', 'err');
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    } catch (err) {
      if (win) win.close();
      toast(`Impression impossible : ${api.errText(err)}`, 'err');
    }
  });

  /* ---------- Ouverture et fermeture ---------- */
  async function open(file) {
    ttsStop();
    status(`Ouverture de ${file.name}…`, 'busy');
    try {
      const lib = await loadPdfjs();
      const bytes = new Uint8Array(await file.arrayBuffer());
      const doc = await lib.getDocument({
        data: bytes.slice(),
        cMapUrl: '/vendor/pdfjs/cmaps/',
        cMapPacked: true,
        standardFontDataUrl: '/vendor/pdfjs/standard_fonts/',
        isEvalSupported: false,
      }).promise;
      R.bytes = bytes;
      R.doc = doc;
      R.name = file.name;
      R.key = `${file.name}:${file.size}`;
      R.pages = Array.from({ length: doc.numPages }, (_, i) => ({ uid: R.uid++, src: i, rot: 0 }));
      R.annots = [];
      R.info = new Map();
      R.els = new Map();
      R.undo = [];
      R.redo = [];
      R.sel = null;
      R.meta = {};
      R.tool = 'sel';
      R.pending = null;
      R.cur = 0;
      R.hits = [];
      R.hitI = -1;
      R.hitQ = '';
      qIn.value = '';
      $('#r-qn').textContent = '';
      R.layout = api.prefs.get('pdfLayout') || 'scroll';
      R.look = { preset: api.prefs.get('pdfLook'), bright: api.prefs.get('pdfBright'), contrast: api.prefs.get('pdfContrast') };
      R.zoomMode = 'w';
      $('#r-name').textContent = file.name;
      $('#r-tot').textContent = String(R.pages.length);
      host.hidden = false;
      api.setDocName(file.name.replace(/\.pdf$/i, ''));
      api.setDirty(false);
      api.setView('pdf');
      pageIO = new IntersectionObserver((entries) => {
        entries.forEach((en) => { if (en.isIntersecting) renderEl(en.target); });
      }, { root: view, rootMargin: '900px 0px' });
      applyLook();
      syncLayoutUi();
      setAnnotating(false);
      showPanel('pages');
      // Sur téléphone, le panneau latéral laisse la place à la page
      side.hidden = window.matchMedia('(max-width: 760px)').matches;
      loadOutline();
      R.scale = await computeFit('w');
      const start = api.prefs.get('pdfRemember') ? savedPage(R.key) : 0;
      syncZoomUi();
      await buildPages(start);
      updateToolUi();
      status(`Ouvert : ${file.name} · ${doc.numPages} page${doc.numPages > 1 ? 's' : ''}`, 'ok');
      toast(`Ouvert : ${file.name}`);
      if (start > 0) toast(`Reprise à la page ${start + 1}`);
    } catch (err) {
      const msg = err && err.name === 'PasswordException' ? 'ce PDF est protégé par un mot de passe.' : api.errText(err);
      status(`Erreur : ${msg}`, 'err');
      toast(`Ouverture impossible : ${msg}`, 'err');
    }
  }

  async function close() {
    if (!(await api.confirmDiscard())) return;
    ttsStop();
    closeEditor(false);
    R.doc = null;
    R.bytes = null;
    R.pages = [];
    R.annots = [];
    R.info = new Map();
    R.els = new Map();
    R.outline = null;
    pagesBox.innerHTML = '';
    thumbs.innerHTML = '';
    $('#r-outline').innerHTML = '';
    $('#r-res').innerHTML = '';
    host.hidden = true;
    api.setDirty(false);
    api.setView('home');
  }
  $('#r-close').addEventListener('click', close);

  // Pointeur : on écoute sur la zone de défilement (les pages sont créées dynamiquement)
  view.addEventListener('pointerdown', onDown);
  // Fin de la sélection de texte : surlignage, barré ou souligné appliqués immédiatement
  document.addEventListener('mouseup', () => {
    if (S.view !== 'pdf' || !R.doc || !['hl', 'ul', 'st'].includes(R.tool)) return;
    const s = getSelection();
    if (!s.rangeCount || s.isCollapsed) return;
    const range = s.getRangeAt(0);
    if (!host.contains(range.commonAncestorContainer)) return;
    const byPage = new Map();
    for (const rc of range.getClientRects()) {
      if (rc.width < 1 || rc.height < 1) continue;
      const cx = rc.left + rc.width / 2;
      const cy = rc.top + rc.height / 2;
      const d = [...R.els.values()].find((el) => {
        const r = el.getBoundingClientRect();
        return cx >= r.left && cx <= r.right && cy >= r.top && cy <= r.bottom;
      });
      if (!d) continue;
      const r = d.getBoundingClientRect();
      const [ax, ay] = d._vp.convertToPdfPoint(rc.left - r.left, rc.top - r.top);
      const [bx, by] = d._vp.convertToPdfPoint(rc.right - r.left, rc.bottom - r.top);
      const uid = +d.dataset.uid;
      if (!byPage.has(uid)) byPage.set(uid, []);
      byPage.get(uid).push([Math.min(ax, bx), Math.min(ay, by), Math.max(ax, bx), Math.max(ay, by)]);
    }
    s.removeAllRanges();
    if (!byPage.size) return;
    pushHistory();
    for (const [uid, rects] of byPage) {
      R.annots = [...R.annots, { id: R.nid++, type: R.tool, uid, color: R.tool === 'hl' ? '#ffe000' : R.color, rects }];
    }
    markDirty();
    repaintAll();
  });

  api.reader = {
    open,
    save,
    close,
    hasDoc: () => !!R.doc,
    loadPdfjs,
  };

  // Le lecteur reste visible quand on passe à l'accueil et qu'un PDF est ouvert
  api.on('view', (v) => {
    if (v === 'pdf') { host.hidden = false; }
  });
});
