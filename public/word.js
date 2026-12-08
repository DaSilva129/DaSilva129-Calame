/* Calame · éditeur de documents (ruban Word) : styles, mise en forme, paragraphes, listes,
 * tableaux, images, liens, table des matières, recherche, mise en page et export .docx. */
Calame.use((api) => {
  'use strict';
  const { $, $$, ico, S, status, toast } = api;
  const page = $('#page');
  const esc = (s) => String(s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
  const BAD = 'script,style,iframe,object,embed,link,meta,base,form,input,button,select,textarea,svg,math';
  const STATE = ['bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript', 'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList'];
  const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Trebuchet MS', 'Courier New', 'Consolas'];
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48];
  const SYMBOLS = '€ £ $ ¥ © ® ™ ° ± × ÷ ≠ ≈ ≤ ≥ ∞ µ § ¶ • – — … « » ‘ ’ “ ” → ← ↑ ↓ ½ ¼ ¾ ² ³ α β π Σ Ω ✓ ✗ ★ ♥ ☐ ☑'.split(' ');
  const BLOCKS = 'h1,h2,h3,h4,h5,h6,blockquote,pre,li,p,div';
  const PAGE_H = { A4: 1123, Letter: 1056 };

  let lastRange = null;
  let tbl = null; // cellule de tableau sous le curseur

  // Sélection et curseur
  function remember() {
    const s = getSelection();
    if (s.rangeCount && page.contains(s.anchorNode)) lastRange = s.getRangeAt(0).cloneRange();
  }
  function restore() {
    page.focus({ preventScroll: true });
    if (lastRange) {
      const s = getSelection();
      s.removeAllRanges();
      s.addRange(lastRange);
    }
  }
  const focusPage = () => { if (document.activeElement !== page) restore(); };
  const changed = () => page.dispatchEvent(new Event('input', { bubbles: true }));
  const afterEdit = () => { api.markDirty(); updateInfo(); syncToolbar(); };

  function currentBlock() {
    const n = getSelection().anchorNode;
    if (!n) return null;
    const el = n.nodeType === 1 ? n : n.parentElement;
    const b = el && el.closest(BLOCKS);
    return b && page.contains(b) && b !== page ? b : null;
  }
  // Blocs (paragraphes, titres, éléments de liste…) touchés par la sélection
  function blocksInSelection() {
    const s = getSelection();
    if (!s.rangeCount || !page.contains(s.anchorNode)) return [];
    const range = s.getRangeAt(0);
    const list = [...page.querySelectorAll('p,h1,h2,h3,h4,h5,h6,blockquote,pre,li,div')].filter((el) =>
      el !== page && !el.closest('.toc') && !el.querySelector('p,h1,h2,h3,h4,h5,h6,li,div,blockquote,pre') && range.intersectsNode(el));
    if (list.length) return list;
    const b = currentBlock();
    return b ? [b] : [];
  }

  function curCell() {
    const s = getSelection();
    if (!s.rangeCount || !page.contains(s.anchorNode)) return null;
    const n = s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement;
    return n ? n.closest('td,th') : null;
  }

  // Reflète l'état de la sélection dans le ruban
  let frame = 0;
  function syncToolbar() {
    if (S.mode !== 'doc' || S.view !== 'editor') return;
    const s = getSelection();
    if (!s.rangeCount || !page.contains(s.anchorNode)) return;
    $$('#ribbon [data-cmd]').forEach((b) => {
      if (!STATE.includes(b.dataset.cmd)) return;
      let on = false;
      try { on = document.queryCommandState(b.dataset.cmd); } catch (_) { /* commande non gérée */ }
      b.classList.toggle('on', on);
      b.setAttribute('aria-pressed', String(on));
    });
    const blk = currentBlock();
    let st = blk ? blk.tagName.toLowerCase() : 'p';
    if (blk && blk.classList.contains('caption')) st = 'caption';
    $('#w-style').value = ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'pre', 'caption'].includes(st) ? st : 'p';
    tbl = curCell();
    $('#w-tbl-grp').hidden = !tbl;
  }
  document.addEventListener('selectionchange', () => {
    if (frame) return;
    frame = requestAnimationFrame(() => { frame = 0; remember(); syncToolbar(); });
  });

  /* ---------- Statistiques et pages ---------- */
  function updateInfo() {
    if (S.mode !== 'doc' || S.view !== 'editor') return;
    const text = page.innerText.trim();
    const words = text ? text.split(/\s+/).length : 0;
    const z = api.getZoom();
    const h = page.dataset.orient === 'landscape' ? (page.dataset.size === 'Letter' ? 816 : 794) : PAGE_H[page.dataset.size];
    const pages = Math.max(1, Math.ceil(page.offsetHeight / (h * z)));
    page.toggleAttribute('data-empty', !text && !page.querySelector('img,table,hr,li,pre,blockquote') && page.children.length <= 1);
    api.setInfo(`<span class="stat">${ico('align-left')}${words} mot${words > 1 ? 's' : ''}</span>`
      + `<span class="stat">${ico('hash')}${text.length} car.</span>`
      + `<span class="stat">${ico('file')}${pages} page${pages > 1 ? 's' : ''}</span>`);
  }
  api.on('zoom', updateInfo);
  api.on('view', updateInfo);

  /* ---------- Nettoyage du HTML importé ---------- */
  function sanitize(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    doc.querySelectorAll(BAD).forEach((n) => n.remove());
    doc.querySelectorAll('*').forEach((n) => {
      for (const a of [...n.attributes]) {
        const v = a.value.replace(/[\s\u0000-\u001f]/g, '').toLowerCase();
        const badUrl = /^(href|src|xlink:href)$/.test(a.name) && /^(javascript|vbscript|data:text)/.test(v);
        if (a.name.startsWith('on') || badUrl) n.removeAttribute(a.name);
      }
    });
    return doc.body.innerHTML;
  }

  /* ---------- Historique : annuler / rétablir du document ---------- */
  api.registerHistory('doc', {
    undo() { focusPage(); document.execCommand('undo'); afterEdit(); },
    redo() { focusPage(); document.execCommand('redo'); afterEdit(); },
  });

  /* ---------- Commandes de mise en forme (execCommand) ---------- */
  function runCmd(cmd) {
    focusPage();
    document.execCommand(cmd, false, '');
    afterEdit();
  }
  // Mise en forme en CSS (police, taille, couleurs) : on revient ensuite au mode par défaut
  function cssCmd(cmd, value) {
    restore();
    document.execCommand('styleWithCSS', false, true);
    document.execCommand(cmd, false, value);
    document.execCommand('styleWithCSS', false, false);
    afterEdit();
  }

  // Convertit un élément de liste en paragraphe ou titre : la liste est coupée en deux si besoin
  function liftFromList(li, tag) {
    const list = li.parentElement;
    const items = [...list.children];
    const idx = items.indexOf(li);
    const el = document.createElement(tag);
    el.innerHTML = li.innerHTML.trim() ? li.innerHTML : '<br>';
    const parts = [];
    if (idx > 0) {
      const head = list.cloneNode(false);
      head.append(...items.slice(0, idx));
      parts.push(head);
    }
    parts.push(el);
    if (idx < items.length - 1) {
      const tail = list.cloneNode(false);
      tail.append(...items.slice(idx + 1));
      parts.push(tail);
    }
    list.replaceWith(...parts);
    return el;
  }

  function setBlock(tag) {
    focusPage();
    const cap = tag === 'caption';
    const realTag = cap ? 'p' : tag;
    let b = currentBlock();
    if (b && b.tagName === 'LI' && realTag !== 'p') {
      b = liftFromList(b, realTag);
      b.className = cap ? 'caption' : '';
      const r = document.createRange();
      r.selectNodeContents(b);
      r.collapse(false);
      const s = getSelection();
      s.removeAllRanges();
      s.addRange(r);
      return afterEdit();
    }
    document.execCommand('formatBlock', false, `<${realTag}>`);
    b = currentBlock();
    if (b) {
      b.classList.toggle('caption', cap);
      if (!b.className) b.removeAttribute('class');
    }
    afterEdit();
  }

  function eachBlock(fn) {
    const list = blocksInSelection();
    if (!list.length) return toast('Place le curseur dans un paragraphe.', 'err');
    list.forEach(fn);
    afterEdit();
  }

  function indent(delta) {
    focusPage();
    const b = currentBlock();
    if (b && b.tagName === 'LI') {
      document.execCommand(delta > 0 ? 'indent' : 'outdent');
      afterEdit();
      return;
    }
    eachBlock((el) => {
      if (el.tagName === 'LI') return;
      const cur = parseFloat(el.style.marginLeft) || 0;
      el.style.marginLeft = `${Math.max(0, cur + 36 * Math.sign(delta))}px`;
    });
  }

  // Liste de contrôle : une case à cocher devant chaque élément (clic sur la case = cocher)
  function toggleCheck() {
    focusPage();
    const b = currentBlock();
    if (!b) return;
    const list = b.closest('ul,ol');
    if (list && list.classList.contains('check')) { list.classList.remove('check'); afterEdit(); return; }
    if (b.tagName === 'LI' && list && list.tagName === 'UL') { list.classList.add('check'); afterEdit(); return; }
    const ul = document.createElement('ul');
    ul.className = 'check';
    const items = blocksInSelection().filter((el) => el.tagName !== 'LI');
    const targets = items.length ? items : [b];
    targets.forEach((el) => {
      const li = document.createElement('li');
      li.innerHTML = el.innerHTML || '<br>';
      ul.append(li);
    });
    targets[0].before(ul);
    targets.forEach((el) => el.remove());
    afterEdit();
  }

  function changeCase(kind) {
    focusPage();
    const text = getSelection().toString();
    if (!text) return toast('Sélectionne d’abord du texte.', 'err');
    const out = kind === 'upper' ? text.toLocaleUpperCase('fr-FR')
      : kind === 'lower' ? text.toLocaleLowerCase('fr-FR')
        : text.toLowerCase().replace(/(^|[\s'’-])(\p{L})/gu, (m, a, b) => a + b.toLocaleUpperCase('fr-FR'));
    document.execCommand('insertText', false, out);
    afterEdit();
  }

  function insertText(t) {
    restore();
    document.execCommand('insertText', false, t);
    afterEdit();
  }

  /* ---------- Police, taille, couleurs ---------- */
  $('#w-font').innerHTML = FONTS.map((f) => `<option>${f}</option>`).join('');
  $('#w-size').innerHTML = SIZES.map((s) => `<option${s === 11 ? ' selected' : ''}>${s}</option>`).join('');
  $('#w-style').addEventListener('change', (e) => setBlock(e.target.value));
  $('#w-font').addEventListener('change', (e) => cssCmd('fontName', e.target.value));
  // 7 = « xxx-large » en CSS : on remplace cette valeur par la taille choisie en points
  $('#w-size').addEventListener('change', (e) => {
    cssCmd('fontSize', '7');
    page.querySelectorAll('span').forEach((s) => { if (/xxx-large/.test(s.style.fontSize)) s.style.fontSize = `${e.target.value}pt`; });
    afterEdit();
  });
  const bindColor = (id, bar, apply) => {
    const inp = $(`#${id}`);
    inp.addEventListener('input', () => { $(`#${bar}`).style.background = inp.value; });
    inp.addEventListener('change', () => apply(inp.value));
  };
  bindColor('w-fc', 'w-fc-bar', (v) => cssCmd('foreColor', v));
  bindColor('w-hl', 'w-hl-bar', (v) => cssCmd('hiliteColor', v));
  bindColor('w-cell', 'w-cell-bar', (v) => {
    if (tbl && tbl.isConnected) { tbl.style.backgroundColor = v; afterEdit(); }
  });
  $('#w-fc-bar').style.background = 'var(--ink)';
  $('#w-hl-bar').style.background = '#fff176';
  $('#w-cell-bar').style.background = '#dbe6ff';

  /* ---------- Paragraphe : interligne, espacement, retrait, casse, listes ---------- */
  $('#w-line').addEventListener('change', (e) => eachBlock((el) => { el.style.lineHeight = e.target.value; }));
  $('#w-space').addEventListener('change', (e) => eachBlock((el) => { el.style.marginBottom = `${e.target.value}pt`; }));

  /* ---------- Insertions ---------- */
  $('#w-date').addEventListener('click', () => insertText(new Date().toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' })));
  $('#w-time').addEventListener('click', () => insertText(new Date().toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })));
  $('#w-break').addEventListener('click', () => {
    restore();
    document.execCommand('insertHTML', false, '<div class="page-break" contenteditable="false"></div><p><br></p>');
    afterEdit();
  });

  // Table des matières : liste des titres h1 à h3, mise à jour à la demande
  function tocHtml() {
    const heads = [...page.querySelectorAll('h1,h2,h3')].filter((h) => !h.closest('.toc'));
    const items = heads.length
      ? heads.map((h) => `<li data-level="${h.tagName[1]}">${esc(h.textContent.trim() || '—')}</li>`).join('')
      : '<li data-level="1">Aucun titre pour le moment</li>';
    return `<div class="toc" contenteditable="false"><p class="toc-title">Table des matières</p><ol>${items}</ol></div><p><br></p>`;
  }
  function refreshToc() {
    page.querySelectorAll('.toc').forEach((t) => {
      const heads = [...page.querySelectorAll('h1,h2,h3')].filter((h) => !h.closest('.toc'));
      const ol = t.querySelector('ol');
      if (!ol) return;
      ol.innerHTML = heads.length
        ? heads.map((h) => `<li data-level="${h.tagName[1]}">${esc(h.textContent.trim() || '—')}</li>`).join('')
        : '<li data-level="1">Aucun titre pour le moment</li>';
    });
  }
  $('#w-toc').addEventListener('click', () => {
    restore();
    document.execCommand('insertHTML', false, tocHtml());
    afterEdit();
  });
  $('#w-toc-upd').addEventListener('click', () => {
    refreshToc();
    afterEdit();
    toast('Table des matières mise à jour.');
  });

  /* ---------- Tableaux ---------- */
  const cell = (tag) => { const c = document.createElement(tag); c.innerHTML = '<br>'; return c; };
  const newRow = (n) => { const tr = document.createElement('tr'); for (let i = 0; i < n; i++) tr.append(cell('td')); return tr; };
  function insertTable(rows, cols) {
    const head = `<tr>${'<th><br></th>'.repeat(cols)}</tr>`;
    const body = `<tr>${'<td><br></td>'.repeat(cols)}</tr>`.repeat(rows - 1);
    restore();
    document.execCommand('insertHTML', false, `<table class="cal-table"><thead>${head}</thead><tbody>${body}</tbody></table><p><br></p>`);
    afterEdit();
  }
  function addCol(at) {
    tbl.closest('table').querySelectorAll('tr').forEach((row) => {
      const head = row.parentElement.tagName === 'THEAD';
      row.insertBefore(cell(head ? 'th' : 'td'), row.cells[at] || null);
    });
    afterEdit();
  }
  function placeIn(el) {
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(true);
    page.focus({ preventScroll: true });
    const s = getSelection();
    s.removeAllRanges();
    s.addRange(r);
  }
  const tableOps = {
    rowUp() { const tr = tbl.parentElement; tr.before(newRow(tr.cells.length)); afterEdit(); },
    rowDown() { const tr = tbl.parentElement; tr.after(newRow(tr.cells.length)); afterEdit(); },
    colLeft: () => addCol(tbl.cellIndex),
    colRight: () => addCol(tbl.cellIndex + 1),
    delRow() {
      const tr = tbl.parentElement;
      const table = tr.closest('table');
      if (table.rows.length < 2) return tableOps.delTable();
      const i = tr.rowIndex;
      tr.remove();
      placeIn(table.rows[Math.min(i, table.rows.length - 1)].cells[0]);
      afterEdit();
    },
    delCol() {
      const idx = tbl.cellIndex;
      const table = tbl.closest('table');
      if (table.rows[0].cells.length < 2) return tableOps.delTable();
      table.querySelectorAll('tr').forEach((row) => row.cells[idx]?.remove());
      const first = table.rows[0].cells;
      placeIn(first[Math.min(idx, first.length - 1)]);
      afterEdit();
    },
    delTable() {
      const p = document.createElement('p');
      p.innerHTML = '<br>';
      tbl.closest('table').replaceWith(p);
      placeIn(p);
      afterEdit();
    },
    borders() { tbl.closest('table').classList.toggle('nob'); afterEdit(); },
  };
  $('#w-tbl-grp').addEventListener('click', (e) => {
    const b = e.target.closest('[data-tb]');
    if (b && tbl?.isConnected) tableOps[b.dataset.tb]();
  });

  // Tab passe à la cellule suivante ; dans la dernière cellule, il ajoute une ligne
  page.addEventListener('keydown', (e) => {
    const c = curCell();
    if (e.key !== 'Tab' || !c?.isConnected) return;
    e.preventDefault();
    const table = c.closest('table');
    const cells = [...table.querySelectorAll('th,td')];
    const i = cells.indexOf(c) + (e.shiftKey ? -1 : 1);
    if (i < 0) return;
    if (i < cells.length) return placeIn(cells[i]);
    const tr = newRow(table.rows[0].cells.length);
    (table.tBodies[0] || table.appendChild(document.createElement('tbody'))).append(tr);
    placeIn(tr.cells[0]);
    afterEdit();
  });

  // Sélecteur de tableau : grille 10 × 8, survol pour choisir la taille
  const pop = (id, html) => {
    const el = document.createElement('div');
    Object.assign(el, { id, className: 'pop', hidden: true, innerHTML: html });
    document.body.append(el);
    return el;
  };
  const closePops = (except) => document.querySelectorAll('.pop').forEach((p) => { if (p !== except) p.hidden = true; });
  function togglePop(el, anchor) {
    const wasOpen = !el.hidden;
    closePops();
    if (wasOpen) return;
    el.hidden = false;
    const r = anchor.getBoundingClientRect();
    el.style.top = `${r.bottom + 8}px`;
    el.style.left = `${Math.max(8, Math.min(r.left, innerWidth - el.offsetWidth - 8))}px`;
  }
  document.addEventListener('mousedown', (e) => { if (!e.target.closest('.pop, .pop-trigger')) closePops(); }, true);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closePops(); });

  const tpick = pop('tpick', `<div class="tgrid">${Array.from({ length: 80 }, (_, i) => `<span data-r="${Math.floor(i / 10)}" data-c="${i % 10}"></span>`).join('')}</div><p class="tlabel">Insérer un tableau</p>`);
  const tlabel = tpick.querySelector('.tlabel');
  tpick.addEventListener('mouseover', (e) => {
    const s = e.target.closest('.tgrid span');
    if (!s) return;
    const R = +s.dataset.r;
    const C = +s.dataset.c;
    tpick.querySelectorAll('.tgrid span').forEach((x) => x.classList.toggle('on', +x.dataset.r <= R && +x.dataset.c <= C));
    tlabel.textContent = `${R + 1} × ${C + 1}`;
  });
  tpick.addEventListener('click', (e) => {
    const s = e.target.closest('.tgrid span');
    if (!s) return;
    closePops();
    insertTable(+s.dataset.r + 1, +s.dataset.c + 1);
  });
  $('#w-tbl').addEventListener('click', (e) => togglePop(tpick, e.currentTarget));

  const spop = pop('spop', `<div class="sgrid">${SYMBOLS.map((s) => `<button type="button">${s}</button>`).join('')}</div>`);
  spop.addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    closePops();
    restore();
    document.execCommand('insertText', false, b.textContent);
    afterEdit();
  });
  $('#w-sym').addEventListener('click', (e) => togglePop(spop, e.currentTarget));

  // Images : réduites à 1600 px pour garder le document léger
  const imgIn = Object.assign(document.createElement('input'), { type: 'file', accept: 'image/*', hidden: true });
  document.body.append(imgIn);
  imgIn.addEventListener('change', () => {
    const f = imgIn.files[0];
    imgIn.value = '';
    if (f) addImage(f);
  });
  function addImage(file) {
    if (!file.type.startsWith('image/')) return toast('Ce fichier n’est pas une image.', 'err');
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, 1600 / Math.max(img.naturalWidth, img.naturalHeight));
      const c = Object.assign(document.createElement('canvas'), { width: Math.round(img.naturalWidth * k), height: Math.round(img.naturalHeight * k) });
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      const type = file.type === 'image/png' ? 'image/png' : 'image/jpeg';
      restore();
      document.execCommand('insertHTML', false, `<p><img src="${c.toDataURL(type, 0.86)}" alt=""></p>`);
      URL.revokeObjectURL(url);
      afterEdit();
      toast('Image insérée.');
    };
    img.onerror = () => { URL.revokeObjectURL(url); toast('Image illisible.', 'err'); };
    img.src = url;
  }
  $('#w-img').addEventListener('click', () => { remember(); imgIn.click(); });

  // Liens : fenêtre dédiée (Ctrl+K)
  function anchorAt() {
    if (!lastRange) return null;
    const n = lastRange.commonAncestorContainer;
    const el = n.nodeType === 1 ? n : n.parentElement;
    const a = el && el.closest('a');
    return a && page.contains(a) ? a : null;
  }
  function openLink() {
    remember();
    const a = anchorAt();
    $('#link-url').value = a ? a.getAttribute('href') || '' : '';
    $('#link-remove').hidden = !a;
    $('#link-dlg').showModal();
    $('#link-url').select();
  }
  $$('[data-act="link"]').forEach((b) => b.addEventListener('click', openLink));
  $('#link-form').addEventListener('submit', (e) => {
    e.preventDefault();
    let url = $('#link-url').value.trim();
    $('#link-dlg').close();
    if (!url) return;
    if (/^(javascript|vbscript|data):/i.test(url)) return toast('Adresse refusée.', 'err');
    if (!/^([a-z][a-z0-9+.-]*:|#|\/)/i.test(url)) url = (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(url) ? 'mailto:' : 'https://') + url;
    const a = anchorAt();
    if (a) { a.setAttribute('href', url); afterEdit(); return; }
    restore();
    if (getSelection().isCollapsed) document.execCommand('insertHTML', false, `<a href="${esc(url)}">${esc(url)}</a>`);
    else document.execCommand('createLink', false, url);
    afterEdit();
  });
  $('#link-remove').addEventListener('click', () => {
    $('#link-dlg').close();
    const a = anchorAt();
    if (a) { a.replaceWith(...a.childNodes); afterEdit(); }
  });

  /* ---------- Recherche et remplacement ---------- */
  const fb = document.createElement('div');
  fb.className = 'findbar editor-only';
  fb.hidden = true;
  fb.setAttribute('role', 'search');
  fb.innerHTML = `
    <input id="fb-q" placeholder="Rechercher" aria-label="Rechercher" autocomplete="off">
    <span class="fb-n" id="fb-n"></span>
    <button type="button" class="icon-btn" id="fb-prev" aria-label="Résultat précédent" data-tip="Précédent">${ico('chevron', 'up')}</button>
    <button type="button" class="icon-btn" id="fb-next" aria-label="Résultat suivant" data-tip="Suivant">${ico('chevron')}</button>
    <input id="fb-r" placeholder="Remplacer par" aria-label="Remplacer par" autocomplete="off">
    <button type="button" class="btn" id="fb-one">Remplacer</button>
    <button type="button" class="btn" id="fb-all">Tout</button>
    <button type="button" class="icon-btn" id="fb-x" aria-label="Fermer la recherche">${ico('x')}</button>`;
  $('#stage').append(fb);
  const fq = $('#fb-q');
  const fr = $('#fb-r');
  const fn = $('#fb-n');
  const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

  function count() {
    const q = fq.value.toLowerCase();
    const n = q ? page.textContent.toLowerCase().split(q).length - 1 : 0;
    fn.textContent = q ? `${n} résultat${n > 1 ? 's' : ''}` : '';
  }
  function find(back) {
    if (!fq.value) return;
    if (lastRange) { const s = getSelection(); s.removeAllRanges(); s.addRange(lastRange); }
    if (!window.find(fq.value, false, back, true)) status('Aucun résultat.');
  }
  function replaceOne() {
    const s = getSelection();
    if (fq.value && page.contains(s.anchorNode) && s.toString().toLowerCase() === fq.value.toLowerCase()) {
      page.focus({ preventScroll: true });
      document.execCommand('insertText', false, fr.value);
      afterEdit();
      count();
    }
    find(false);
  }
  function replaceAll() {
    if (!fq.value) return;
    const re = new RegExp(escRe(fq.value), 'gi');
    const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT);
    const nodes = [];
    for (let n = walker.nextNode(); n; n = walker.nextNode()) nodes.push(n);
    let k = 0;
    nodes.forEach((t) => {
      const m = t.nodeValue.match(re);
      if (m) { k += m.length; t.nodeValue = t.nodeValue.replace(re, () => fr.value); }
    });
    if (k) afterEdit();
    count();
    status(k ? `${k} remplacement${k > 1 ? 's' : ''}.` : 'Aucun résultat.', k ? 'ok' : 'info');
  }
  function openFind(replace) {
    closePops();
    remember();
    const txt = lastRange && !lastRange.collapsed ? lastRange.toString() : '';
    if (txt && txt.length < 80 && !txt.includes('\n')) fq.value = txt;
    fb.hidden = false;
    count();
    const target = replace ? fr : fq;
    target.focus();
    target.select();
  }
  function closeFind() { fb.hidden = true; restore(); }

  fq.addEventListener('input', count);
  fq.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); find(e.shiftKey); }
    else if (e.key === 'Escape') closeFind();
  });
  fr.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); replaceOne(); }
    else if (e.key === 'Escape') closeFind();
  });
  $('#fb-next').addEventListener('click', () => find(false));
  $('#fb-prev').addEventListener('click', () => find(true));
  $('#fb-one').addEventListener('click', replaceOne);
  $('#fb-all').addEventListener('click', replaceAll);
  $('#fb-x').addEventListener('click', closeFind);
  $('#w-find').addEventListener('click', () => openFind(false));
  $('#w-count').addEventListener('click', () => {
    const text = page.innerText.trim();
    const words = text ? text.split(/\s+/).length : 0;
    const paras = page.querySelectorAll('p,li,h1,h2,h3,h4,h5,h6').length;
    toast(`${words} mots · ${text.length} caractères · ${paras} paragraphes`);
  });

  /* ---------- Mise en page ---------- */
  const MARGIN_CSS = { normal: '2.54cm', narrow: '1.27cm', wide: '2.54cm 5.08cm' };
  function applyPage() {
    page.dataset.size = $('#w-psize').value;
    page.dataset.orient = $('#w-orient').value;
    page.dataset.margin = $('#w-margin').value;
    const portrait = page.dataset.orient !== 'landscape';
    const [w, h] = page.dataset.size === 'Letter' ? ['21.59cm', '27.94cm'] : ['21cm', '29.7cm'];
    let st = $('#page-print');
    if (!st) { st = document.createElement('style'); st.id = 'page-print'; document.head.append(st); }
    st.textContent = `@page { size: ${portrait ? `${w} ${h}` : `${h} ${w}`}; margin: ${MARGIN_CSS[page.dataset.margin]}; }`;
    updateInfo();
  }
  $('#w-psize').addEventListener('change', () => { applyPage(); afterEdit(); });
  $('#w-orient').addEventListener('change', () => { applyPage(); afterEdit(); });
  $('#w-margin').addEventListener('change', () => { applyPage(); afterEdit(); });

  /* ---------- Affichage ---------- */
  $('#w-readonly').addEventListener('click', (e) => {
    const on = page.contentEditable !== 'true';
    page.contentEditable = on ? 'true' : 'false';
    e.currentTarget.classList.toggle('on', !on);
    e.currentTarget.textContent = on ? 'Lecture seule' : 'Modifier';
  });
  $('#w-full').addEventListener('click', () => {
    if (document.fullscreenElement) document.exitFullscreen();
    else document.documentElement.requestFullscreen?.();
  });

  /* ---------- Clavier et clics ---------- */
  page.addEventListener('click', (e) => {
    // Clic sur la case d'une liste de contrôle : coche ou décoche l'élément
    const li = e.target.closest('li');
    if (li && li.parentElement.classList.contains('check')) {
      const r = li.getBoundingClientRect();
      if (e.clientX - r.left < 26) { li.classList.toggle('done'); afterEdit(); }
    }
  });
  // Après Entrée, le nouveau paragraphe ne doit pas hériter du gras, de la couleur ou du lien du précédent
  page.addEventListener('input', (e) => {
    if (e.inputType === 'insertParagraph') {
      const b = currentBlock();
      if (b && b.textContent === '' && b.querySelector('b,i,u,s,strike,span,sup,sub,mark,a,font')) {
        b.innerHTML = '<br>';
        const r = document.createRange();
        r.setStart(b, 0);
        r.collapse(true);
        const s = getSelection();
        s.removeAllRanges();
        s.addRange(r);
      }
    }
  });
  page.addEventListener('input', () => { api.markDirty(); updateInfo(); });
  page.addEventListener('paste', () => setTimeout(updateInfo, 0));

  document.addEventListener('keydown', (e) => {
    if (!(e.ctrlKey || e.metaKey) || S.view !== 'editor' || S.mode !== 'doc') return;
    const k = e.key.toLowerCase();
    if (k === 'f' || k === 'h') { e.preventDefault(); openFind(k === 'h'); }
    else if (k === 'k') { e.preventDefault(); openLink(); }
  }, true);

  /* ---------- Ruban : boutons ---------- */
  $$('#ribbon [data-cmd]').forEach((b) => {
    b.addEventListener('click', () => runCmd(b.dataset.cmd));
  });
  $$('[data-wcmd]').forEach((b) => b.addEventListener('click', () => {
    const cmd = b.dataset.wcmd;
    if (cmd === 'check') toggleCheck();
    else if (cmd === 'indent') indent(36);
    else if (cmd === 'outdent') indent(-36);
    else if (cmd === 'upper') changeCase('upper');
    else if (cmd === 'lower') changeCase('lower');
    else if (cmd === 'capital') changeCase('capital');
  }));
  $('#w-psize').innerHTML = '<option value="A4">A4</option><option value="Letter">Letter</option>';
  page.dataset.size = 'A4';
  page.dataset.orient = 'portrait';
  page.dataset.margin = 'normal';

  /* ---------- Interface publique (utilisée par app.js et docx.js) ---------- */
  function reset() {
    page.innerHTML = '<p><br></p>';
    $('#w-psize').value = 'A4';
    $('#w-orient').value = 'portrait';
    $('#w-margin').value = 'normal';
    applyPage();
    lastRange = null;
    page.focus({ preventScroll: true });
  }
  function load(html) {
    page.innerHTML = sanitize(html) || '<p><br></p>';
    lastRange = null;
    refreshToc();
    updateInfo();
  }
  function html() { return page.innerHTML; }
  async function toDocx(name) {
    await api.loadScript('/vendor/jszip.min.js');
    return window.CalameDocx.build(page, {
      title: name, size: page.dataset.size, orient: page.dataset.orient, margin: page.dataset.margin,
    });
  }
  applyPage();
  api.word = { reset, load, html, toDocx };
});
