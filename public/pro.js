/* Calame Pro · extensions de l’éditeur de documents (chargé après app.js).
 * Tableaux complets, police, taille et couleurs, images, symboles, date,
 * saut de page, styles supplémentaires, recherche et remplacement. */
(() => {
  'use strict';

  const $ = (s) => document.querySelector(s);
  const page = $('#page');
  const block = $('#block');
  const msg = $('#msg');
  const msgT = $('#msg-t');
  const ico = (id, cls = '') => `<svg class="i ${cls}" aria-hidden="true"><use href="#i-${id}"/></svg>`;

  const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Georgia', 'Verdana', 'Trebuchet MS', 'Courier New'];
  const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48];
  const SYMBOLS = '€ £ $ ¥ © ® ™ ° ± × ÷ ≠ ≈ ≤ ≥ ∞ µ § ¶ • – — … « » ‘ ’ “ ” → ← ↑ ↓ ½ ¼ ¾ ² ³ α β π Σ Ω ✓ ✗ ★ ♥'.split(' ');
  const ICONS = {
    image: '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/>',
    search: '<circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>',
    calendar: '<rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>',
    pagebreak: '<line x1="3" y1="12" x2="21" y2="12" stroke-dasharray="3 3"/><polyline points="9 6 12 3 15 6"/><polyline points="9 18 12 21 15 18"/>',
    fill: '<path d="m19 11-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2a2 2 0 0 0 2.8 0z"/><path d="M5 2l5 5"/><path d="M2 13h15"/>',
  };
  $('.sprite').insertAdjacentHTML('beforeend',
    Object.entries(ICONS).map(([k, d]) => `<symbol id="i-${k}" viewBox="0 0 24 24">${d}</symbol>`).join(''));

  let saved = null;   // dernière sélection dans le document
  let curCell = null; // cellule de tableau où se trouve le curseur

  /* ---------- Utilitaires ---------- */
  const say = (text, kind = 'info') => { msg.dataset.kind = kind; msgT.textContent = text; };
  const changed = () => page.dispatchEvent(new Event('input', { bubbles: true }));

  function setSel(range) {
    page.focus({ preventScroll: true });
    const s = getSelection();
    s.removeAllRanges();
    s.addRange(range);
  }
  const restore = () => (saved ? setSel(saved) : page.focus({ preventScroll: true }));

  function placeIn(el) {
    const r = document.createRange();
    r.selectNodeContents(el);
    r.collapse(true);
    setSel(r);
  }
  const insert = (html) => { restore(); document.execCommand('insertHTML', false, html); changed(); };
  const cell = (tag) => { const c = document.createElement(tag); c.innerHTML = '<br>'; return c; };
  const newRow = (n) => {
    const tr = document.createElement('tr');
    for (let i = 0; i < n; i++) tr.append(cell('td'));
    return tr;
  };

  // Commande de style en CSS (balises span). On revient ensuite au mode par défaut
  // pour que gras et italique restent des balises b et i (export propre).
  function cssCmd(cmd, value) {
    restore();
    document.execCommand('styleWithCSS', false, true);
    document.execCommand(cmd, false, value);
    document.execCommand('styleWithCSS', false, false);
    changed();
  }

  /* ---------- Fenêtres flottantes : tableau et symboles ---------- */
  function pop(id, html) {
    const el = document.createElement('div');
    Object.assign(el, { id, className: 'pop', hidden: true, innerHTML: html });
    document.body.append(el);
    return el;
  }
  function closePops(except) {
    document.querySelectorAll('.pop').forEach((p) => { if (p !== except) p.hidden = true; });
  }
  function togglePop(el, anchor) {
    const wasOpen = !el.hidden;
    closePops();
    if (wasOpen) return;
    el.hidden = false;
    const r = anchor.getBoundingClientRect();
    el.style.top = `${r.bottom + 8}px`;
    el.style.left = `${Math.max(8, Math.min(r.left, innerWidth - el.offsetWidth - 8))}px`;
  }
  document.addEventListener('mousedown', (e) => {
    if (!e.target.closest('.pop, .pop-trigger')) closePops();
  }, true);
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closePops(); });

  /* ---------- Suivi de la sélection ---------- */
  document.addEventListener('selectionchange', () => {
    const s = getSelection();
    if (!s.rangeCount || !page.contains(s.anchorNode)) return;
    saved = s.getRangeAt(0).cloneRange();
    const n = s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement;
    curCell = n.closest('td,th');
    $('#pro-tbl-grp').hidden = !curCell;
  });

  /* ---------- Tableaux ---------- */
  function insertTable(rows, cols) {
    const head = `<tr>${'<th><br></th>'.repeat(cols)}</tr>`;
    const body = `<tr>${'<td><br></td>'.repeat(cols)}</tr>`.repeat(rows - 1);
    insert(`<table class="cal-table"><thead>${head}</thead><tbody>${body}</tbody></table><p><br></p>`);
  }

  function addCol(at) {
    curCell.closest('table').querySelectorAll('tr').forEach((row) => {
      const head = row.parentElement.tagName === 'THEAD';
      row.insertBefore(cell(head ? 'th' : 'td'), row.cells[at] || null);
    });
    changed();
  }

  const tableOps = {
    rowUp() { const tr = curCell.parentElement; tr.before(newRow(tr.cells.length)); changed(); },
    rowDown() { const tr = curCell.parentElement; tr.after(newRow(tr.cells.length)); changed(); },
    colLeft: () => addCol(curCell.cellIndex),
    colRight: () => addCol(curCell.cellIndex + 1),
    delRow() {
      const tr = curCell.parentElement;
      const table = tr.closest('table');
      if (table.rows.length < 2) return tableOps.delTable();
      const i = tr.rowIndex;
      tr.remove();
      placeIn(table.rows[Math.min(i, table.rows.length - 1)].cells[0]);
      changed();
    },
    delCol() {
      const idx = curCell.cellIndex;
      const table = curCell.closest('table');
      if (table.rows[0].cells.length < 2) return tableOps.delTable();
      table.querySelectorAll('tr').forEach((row) => row.cells[idx]?.remove());
      const first = table.rows[0].cells;
      placeIn(first[Math.min(idx, first.length - 1)]);
      changed();
    },
    delTable() {
      const p = document.createElement('p');
      p.innerHTML = '<br>';
      curCell.closest('table').replaceWith(p);
      placeIn(p);
      changed();
    },
  };

  // Tab passe à la cellule suivante ; dans la dernière cellule, il ajoute une ligne (comme Word)
  page.addEventListener('keydown', (e) => {
    if (e.key !== 'Tab' || !curCell?.isConnected) return;
    e.preventDefault();
    const table = curCell.closest('table');
    const cells = [...table.querySelectorAll('th,td')];
    const i = cells.indexOf(curCell) + (e.shiftKey ? -1 : 1);
    if (i < 0) return;
    if (i < cells.length) return placeIn(cells[i]);
    const tr = newRow(table.rows[0].cells.length);
    (table.tBodies[0] || table.appendChild(document.createElement('tbody'))).append(tr);
    changed();
    placeIn(tr.cells[0]);
  });

  /* ---------- Ruban : nouveaux boutons ---------- */
  $('[data-act="table"]').remove(); // remplacé par le sélecteur de tableau
  [['h4', 'Titre 4'], ['blockquote', 'Citation'], ['pre', 'Code']].forEach(([v, t]) => block.add(new Option(t, v)));

  block.closest('.grp').insertAdjacentHTML('afterend', `
    <div class="grp">
      <select class="pro-sel" id="pro-fam" aria-label="Police" data-tip="Police">${FONTS.map((f) => `<option>${f}</option>`).join('')}</select>
      <select class="pro-sel" id="pro-size" aria-label="Taille du texte" data-tip="Taille du texte">${SIZES.map((s) => `<option${s === 11 ? ' selected' : ''}>${s}</option>`).join('')}</select>
    </div>
    <div class="grp">
      <label class="tb tb-col" data-tip="Couleur du texte" aria-label="Couleur du texte"><b>A</b><span class="bar" id="pro-fc-bar"></span><input type="color" id="pro-fc" value="#000000" tabindex="-1"></label>
      <label class="tb tb-col" data-tip="Surlignage" aria-label="Surlignage"><b class="hl">A</b><span class="bar" id="pro-hl-bar"></span><input type="color" id="pro-hl" value="#fff176" tabindex="-1"></label>
    </div>`);

  $('#ribbon').insertAdjacentHTML('beforeend', `
    <div class="grp">
      <button type="button" class="tb pop-trigger" id="pro-tbl" data-tip="Insérer un tableau" aria-label="Insérer un tableau">${ico('table')}</button>
      <button type="button" class="tb" id="pro-img" data-tip="Insérer une image" aria-label="Insérer une image">${ico('image')}</button>
      <button type="button" class="tb pop-trigger" id="pro-sym" data-tip="Symboles" aria-label="Symboles"><b class="glyph">Ω</b></button>
      <button type="button" class="tb" id="pro-date" data-tip="Insérer la date" aria-label="Insérer la date">${ico('calendar')}</button>
      <button type="button" class="tb" id="pro-break" data-tip="Saut de page" aria-label="Saut de page">${ico('pagebreak')}</button>
      <button type="button" class="tb" id="pro-find" data-tip="Rechercher · Ctrl+F" aria-label="Rechercher et remplacer">${ico('search')}</button>
    </div>
    <div class="grp" id="pro-tbl-grp" hidden>
      <span class="tgrp-t">Tableau</span>
      <button type="button" class="tb tb-txt" data-tb="rowUp">Ligne au-dessus</button>
      <button type="button" class="tb tb-txt" data-tb="rowDown">Ligne en dessous</button>
      <button type="button" class="tb tb-txt" data-tb="colLeft">Colonne à gauche</button>
      <button type="button" class="tb tb-txt" data-tb="colRight">Colonne à droite</button>
      <button type="button" class="tb tb-txt" data-tb="delRow">Supprimer la ligne</button>
      <button type="button" class="tb tb-txt" data-tb="delCol">Supprimer la colonne</button>
      <button type="button" class="tb tb-txt danger" data-tb="delTable">Supprimer le tableau</button>
      <label class="tb tb-col" data-tip="Couleur de fond de la cellule" aria-label="Couleur de fond de la cellule">${ico('fill')}<span class="bar" id="pro-cell-bar"></span><input type="color" id="pro-cell" value="#dbe6ff" tabindex="-1"></label>
    </div>`);

  // Sélecteur de tableau : grille 10 × 8, survol pour choisir la taille
  const tpick = pop('tpick', `<div class="tgrid">${Array.from({ length: 80 }, (_, i) =>
    `<span data-r="${Math.floor(i / 10)}" data-c="${i % 10}"></span>`).join('')}</div><p class="tlabel">Insérer un tableau</p>`);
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
  $('#pro-tbl').addEventListener('click', (e) => togglePop(tpick, e.currentTarget));

  // Symboles : grille de caractères courants
  const spop = pop('spop', `<div class="sgrid">${SYMBOLS.map((s) => `<button type="button">${s}</button>`).join('')}</div>`);
  spop.addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    closePops();
    restore();
    document.execCommand('insertText', false, b.textContent);
    changed();
  });
  $('#pro-sym').addEventListener('click', (e) => togglePop(spop, e.currentTarget));

  /* ---------- Police, taille, couleurs ---------- */
  $('#pro-fam').addEventListener('change', (e) => cssCmd('fontName', e.target.value));
  // 7 = « xxx-large » en CSS : on remplace cette valeur par la taille choisie en points
  $('#pro-size').addEventListener('change', (e) => {
    cssCmd('fontSize', '7');
    page.querySelectorAll('span').forEach((s) => {
      if (/xxx-large/.test(s.style.fontSize)) s.style.fontSize = `${e.target.value}pt`;
    });
  });

  const bindColor = (id, bar, apply) => {
    const inp = $(`#${id}`);
    inp.addEventListener('input', () => { $(`#${bar}`).style.background = inp.value; });
    inp.addEventListener('change', () => apply(inp.value));
  };
  bindColor('pro-fc', 'pro-fc-bar', (v) => cssCmd('foreColor', v));
  bindColor('pro-hl', 'pro-hl-bar', (v) => cssCmd('hiliteColor', v));
  bindColor('pro-cell', 'pro-cell-bar', (v) => {
    if (curCell?.isConnected) { curCell.style.backgroundColor = v; changed(); }
  });
  $('#pro-fc-bar').style.background = 'var(--ink)';
  $('#pro-hl-bar').style.background = '#fff176';
  $('#pro-cell-bar').style.background = '#dbe6ff';

  /* ---------- Actions du tableau (contextuelles) ---------- */
  $('#pro-tbl-grp').addEventListener('click', (e) => {
    const b = e.target.closest('[data-tb]');
    if (b && curCell?.isConnected) tableOps[b.dataset.tb]();
  });

  /* ---------- Images : réduites à 1600 px pour garder le document léger ---------- */
  const imgIn = Object.assign(document.createElement('input'), { type: 'file', accept: 'image/*', hidden: true });
  document.body.append(imgIn);
  imgIn.addEventListener('change', () => {
    const f = imgIn.files[0];
    imgIn.value = '';
    if (f) addImage(f);
  });
  function addImage(file) {
    if (!file.type.startsWith('image/')) return say('Ce fichier n’est pas une image.', 'err');
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, 1600 / Math.max(img.naturalWidth, img.naturalHeight));
      const c = Object.assign(document.createElement('canvas'), {
        width: Math.round(img.naturalWidth * k),
        height: Math.round(img.naturalHeight * k),
      });
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      const type = file.type === 'image/png' ? 'image/png' : 'image/jpeg';
      insert(`<p><img src="${c.toDataURL(type, 0.86)}" alt=""></p>`);
      URL.revokeObjectURL(url);
      say('Image insérée.', 'ok');
    };
    img.onerror = () => { URL.revokeObjectURL(url); say('Image illisible.', 'err'); };
    img.src = url;
  }
  $('#pro-img').addEventListener('click', () => imgIn.click());

  /* ---------- Insertions simples ---------- */
  $('#pro-date').addEventListener('click', () => {
    restore();
    document.execCommand('insertText', false, new Date().toLocaleDateString('fr-FR', { day: 'numeric', month: 'long', year: 'numeric' }));
    changed();
  });
  $('#pro-break').addEventListener('click', () => insert('<div class="page-break" contenteditable="false"></div><p><br></p>'));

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
    if (saved) { const s = getSelection(); s.removeAllRanges(); s.addRange(saved); }
    if (!window.find(fq.value, false, back, true)) say('Aucun résultat.');
  }
  function replaceOne() {
    const s = getSelection();
    if (fq.value && page.contains(s.anchorNode) && s.toString().toLowerCase() === fq.value.toLowerCase()) {
      page.focus({ preventScroll: true });
      document.execCommand('insertText', false, fr.value);
      changed();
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
      if (m) {
        k += m.length;
        t.nodeValue = t.nodeValue.replace(re, () => fr.value);
      }
    });
    if (k) changed();
    count();
    say(k ? `${k} remplacement${k > 1 ? 's' : ''}.` : 'Aucun résultat.', k ? 'ok' : 'info');
  }
  function openFind(replace) {
    closePops();
    const txt = saved && !saved.collapsed ? saved.toString() : '';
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
  $('#pro-find').addEventListener('click', () => openFind(false));

  /* ---------- Raccourcis ---------- */
  document.addEventListener('keydown', (e) => {
    if (!(e.ctrlKey || e.metaKey) || document.body.dataset.view !== 'editor' || document.body.dataset.mode !== 'doc') return;
    const k = e.key.toLowerCase();
    if (k === 'f' || k === 'h') {
      e.preventDefault();
      openFind(k === 'h');
    } else if (k === 'k') {
      e.preventDefault();
      restore();
      $('[data-act="link"]').click();
    }
  }, true);

  $('.kbd-list').insertAdjacentHTML('beforeend', [
    ['Rechercher', 'Ctrl F'],
    ['Remplacer', 'Ctrl H'],
    ['Insérer un lien', 'Ctrl K'],
    ['Tableau : cellule suivante', 'Tab'],
  ].map(([label, keys]) =>
    `<li><span>${label}</span><span>${keys.split(' ').map((k) => `<kbd>${k}</kbd>`).join('')}</span></li>`).join(''));
})();
