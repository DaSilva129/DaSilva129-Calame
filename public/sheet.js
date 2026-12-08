/* Calame · tableur (ruban Excel) : grille, formules calculées, styles, feuilles, tri, figer les volets,
 * copier-coller avec décalage des références, annuler/rétablir, insertion et suppression de lignes. */
Calame.use((api) => {
  'use strict';
  const { $, $$, S, status, toast } = api;
  const F = window.CalameFormula;
  const grid = $('#grid');
  const fx = $('#fx');
  const refBox = $('#ref');
  const tabsEl = $('#tabs');
  const esc = (s) => String(s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
  const ico = (id, cls = '') => `<svg class="i ${cls}" aria-hidden="true"><use href="#i-${id}"/></svg>`;
  const MAX_ROWS = 5000;
  const MAX_COLS = 200;
  const DEF_W = 96;
  const HIST_MAX = 60;

  let sheets = [];
  let cur = 0;
  let eng = null;
  let anchor = { r: 0, c: 0 };
  let act = { r: 0, c: 0 };
  let rows = 60;
  let cols = 26;
  let editing = false;
  let showf = false;
  let clip = null;     // presse-papiers interne : { w, h, cells, text }
  let undoStack = [];
  let redoStack = [];
  let dragging = false;
  let minRows = 60;
  let tabAnchor = null; // colonne de départ d'une saisie en Tab : Entrée y revient à la ligne suivante
  let minCols = 26;

  const sh = () => sheets[cur];
  const colName = (n) => F.colName(n);
  const engine = () => (eng ||= F.createEngine(sheets));
  const touch = () => { eng = null; };

  const norm = () => ({
    r1: Math.min(anchor.r, act.r), r2: Math.max(anchor.r, act.r),
    c1: Math.min(anchor.c, act.c), c2: Math.max(anchor.c, act.c),
  });

  function emptySheet(name) {
    return { name, data: [], styles: {}, widths: {}, freeze: { r: 0, c: 0 } };
  }
  function uniqueName(base) {
    const clean = String(base || 'Feuille').replace(/[[\]:*?/\\]/g, '').trim().slice(0, 28) || 'Feuille';
    const taken = new Set(sheets.map((s) => s.name.toLowerCase()));
    let name = clean;
    for (let k = 2; taken.has(name.toLowerCase()); k++) name = `${clean} (${k})`;
    return name.slice(0, 31);
  }

  /* ---------- Accès aux cellules ---------- */
  const raw = (r, c) => { const row = sh().data[r]; return row ? row[c] : undefined; };
  const rawOrNull = (r, c) => { const v = raw(r, c); return v === undefined ? null : v; };
  const isF = (v) => v !== null && typeof v === 'object' && typeof v.f === 'string';
  const styleOf = (r, c) => sh().styles[`${r},${c}`] || {};
  const valueOf = (r, c) => {
    const v = rawOrNull(r, c);
    if (isF(v)) return engine().getCell(cur, r, c);
    return v;
  };
  const widthOf = (c) => sh().widths[c] || DEF_W;

  // Modifications : on garde un instantané pour annuler
  function checkpoint() {
    undoStack.push(JSON.stringify({ sheets, cur, act, anchor }));
    if (undoStack.length > HIST_MAX) undoStack.shift();
    redoStack = [];
  }
  function restoreSnap(snap) {
    const o = JSON.parse(snap);
    sheets = o.sheets;
    cur = Math.min(o.cur, sheets.length - 1);
    act = o.act;
    anchor = o.anchor;
    touch();
    tabs();
    renderGrid();
    api.markDirty();
  }
  function undo() {
    if (!undoStack.length) return status('Rien à annuler.');
    redoStack.push(JSON.stringify({ sheets, cur, act, anchor }));
    restoreSnap(undoStack.pop());
  }
  function redo() {
    if (!redoStack.length) return status('Rien à rétablir.');
    undoStack.push(JSON.stringify({ sheets, cur, act, anchor }));
    restoreSnap(redoStack.pop());
  }
  api.registerHistory('sheet', { undo, redo });

  // Saisie : texte, nombre, date, pourcentage, booléen ou formule (=...)
  function parseInput(text) {
    if (text === '') return { v: null };
    if (text.length > 1 && text[0] === '=') {
      const f = F.normalizeFormula(text.slice(1));
      try { F.parse(f); } catch (e) { return { err: e.message }; }
      return { v: { f } };
    }
    const t = text.trim();
    if (/^[-+]?(\d+([.,]\d*)?|[.,]\d+)([eE][-+]?\d+)?$/.test(t)) return { v: Number(t.replace(',', '.')) };
    const pct = /^([-+]?\d+([.,]\d+)?)\s?%$/.exec(t);
    if (pct) return { v: Number(pct[1].replace(',', '.')) / 100, nf: 'pct' };
    const dt = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t);
    if (dt) return { v: Math.round(Date.UTC(+dt[3], +dt[2] - 1, +dt[1]) / 864e5) + 25569, nf: 'date' };
    const up = t.toUpperCase();
    if (up === 'VRAI' || up === 'TRUE') return { v: true };
    if (up === 'FAUX' || up === 'FALSE') return { v: false };
    return { v: text };
  }

  function setCell(r, c, text) {
    const p = parseInput(text);
    if (p.err) { toast(`Formule incorrecte : ${p.err}`, 'err'); return false; }
    const d = sh().data;
    const old = rawOrNull(r, c);
    const same = JSON.stringify(old) === JSON.stringify(p.v);
    if (same && !p.nf) return true;
    checkpoint();
    while (d.length <= r) d.push([]);
    while (d[r].length <= c) d[r].push(null);
    d[r][c] = p.v;
    if (p.nf) setStyle(r, c, 'nf', p.nf, true);
    touch();
    api.markDirty();
    return true;
  }

  function setStyle(r, c, prop, val, keepCheckpoint) {
    const s = sh().styles;
    const k = `${r},${c}`;
    const st = { ...(s[k] || {}) };
    if (val === null || val === undefined || val === false || val === '') delete st[prop];
    else st[prop] = val;
    if (Object.keys(st).length) s[k] = st;
    else delete s[k];
    if (!keepCheckpoint) api.markDirty();
  }

  /* ---------- Rendu de la grille ---------- */
  const styleCss = (st) => {
    const x = [];
    if (st.b) x.push('font-weight:700');
    if (st.i) x.push('font-style:italic');
    if (st.u) x.push('text-decoration:underline');
    if (st.c) x.push(`color:${st.c}`);
    if (st.bg) x.push(`background-color:${st.bg}`);
    if (st.al) x.push(`text-align:${{ l: 'left', c: 'center', r: 'right' }[st.al]}`);
    return x.join(';');
  };

  function cellHtml(r, c) {
    const rv = rawOrNull(r, c);
    const st = styleOf(r, c);
    const v = isF(rv) ? engine().getCell(cur, r, c) : rv;
    const text = showf && isF(rv) ? `=${rv.f}` : F.display(v, st);
    const num = typeof v === 'number' && !(st.al);
    return `<td data-r="${r}" data-c="${c}" class="${num ? 'num' : ''}" style="${styleCss(st)}">${esc(text)}</td>`;
  }

  function fit() {
    const d = sh().data;
    rows = Math.max(minRows, d.length + 30);
    cols = Math.max(minCols, d.reduce((m, row) => Math.max(m, row ? row.length : 0), 0) + 5);
    const maxC = Object.keys(sh().widths).reduce((m, k) => Math.max(m, +k + 1), 0);
    cols = Math.max(cols, maxC + 3);
  }

  function renderGrid() {
    fit();
    const s = sh();
    grid.classList.toggle('fz-r', !!s.freeze.r);
    grid.classList.toggle('fz-c', !!s.freeze.c);
    let h = '<colgroup><col style="width:46px">';
    for (let c = 0; c < cols; c++) h += `<col style="width:${widthOf(c)}px">`;
    h += '</colgroup><thead><tr><th class="corner" data-all="1"></th>';
    for (let c = 0; c < cols; c++) h += `<th data-c="${c}">${colName(c)}<span class="cr" data-cr="${c}" aria-hidden="true"></span></th>`;
    h += '</tr></thead><tbody>';
    for (let r = 0; r < rows; r++) {
      h += `<tr><th data-r="${r}">${r + 1}</th>`;
      for (let c = 0; c < cols; c++) h += cellHtml(r, c);
      h += '</tr>';
    }
    grid.innerHTML = `${h}</tbody>`;
    paint();
    api.setInfo(infoHtml());
  }

  const td = (r, c) => grid.querySelector(`td[data-r="${r}"][data-c="${c}"]`);

  // Rafraîchit une cellule (sans reconstruire la grille)
  function refreshCell(r, c) {
    const t = td(r, c);
    if (!t) return;
    const rv = rawOrNull(r, c);
    const st = styleOf(r, c);
    const v = isF(rv) ? engine().getCell(cur, r, c) : rv;
    t.textContent = showf && isF(rv) ? `=${rv.f}` : F.display(v, st);
    t.classList.toggle('num', typeof v === 'number' && !st.al);
    t.setAttribute('style', styleCss(st));
  }

  function paint() {
    grid.querySelectorAll('.sel, .in, .hl').forEach((n) => n.classList.remove('sel', 'in', 'hl'));
    const { r1, r2, c1, c2 } = norm();
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) td(r, c)?.classList.add('in');
    const t = td(act.r, act.c);
    if (t) {
      t.classList.add('sel');
      t.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
    const ch = grid.tHead && grid.tHead.rows[0] && grid.tHead.rows[0].cells[act.c + 1];
    const rr = grid.tBodies[0] && grid.tBodies[0].rows[act.r];
    if (ch) ch.classList.add('hl');
    if (rr) rr.cells[0].classList.add('hl');
    refBox.textContent = `${colName(act.c)}${act.r + 1}`;
    if (!editing) {
      const rv = rawOrNull(act.r, act.c);
      fx.value = isF(rv) ? `=${rv.f}` : rv === null ? '' : String(rv);
    }
    api.setInfo(infoHtml());
  }

  function infoHtml() {
    if (!sh()) return '';
    const n = sh().data.reduce((k, row) => k + (row ? row.filter((v) => v !== null && v !== undefined && v !== '').length : 0), 0);
    const { r1, r2, c1, c2 } = norm();
    let sum = 0;
    let cnt = 0;
    if (r1 !== r2 || c1 !== c2) {
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
        const v = valueOf(r, c);
        if (typeof v === 'number') { sum += v; cnt++; }
      }
    }
    const sumHtml = cnt ? `<span class="stat">${ico('sigma')}Somme ${F.display(sum, { nf: 'num2' })} · ${cnt} nombre${cnt > 1 ? 's' : ''}</span>` : '';
    return `<span class="stat">${ico('sheet')}${esc(sh().name)}</span>`
      + `<span class="stat">${ico('hash')}${n} cellule${n > 1 ? 's' : ''} remplie${n > 1 ? 's' : ''}</span>${sumHtml}`;
  }

  function select(r, c, extend) {
    if (editing) commit();
    tabAnchor = null;
    if (extend) act = { r: Math.max(0, Math.min(MAX_ROWS - 1, r)), c: Math.max(0, Math.min(MAX_COLS - 1, c)) };
    else { act = { r: Math.max(0, r), c: Math.max(0, c) }; anchor = { ...act }; }
    if (act.r > rows - 3 || act.c > cols - 3) {
      minRows = Math.max(minRows, act.r + 30);
      minCols = Math.max(minCols, act.c + 5);
      renderGrid();
    }
    paint();
  }

  function move(dr, dc, extend) {
    select(act.r + dr, act.c + dc, extend);
  }

  /* ---------- Édition ---------- */
  function startEdit(seed) {
    const t = td(act.r, act.c);
    if (!t || editing) return;
    editing = true;
    t.contentEditable = 'true';
    t.textContent = seed !== undefined ? seed : (() => {
      const rv = rawOrNull(act.r, act.c);
      return isF(rv) ? `=${rv.f}` : rv === null ? '' : String(rv);
    })();
    t.focus();
    const range = document.createRange();
    range.selectNodeContents(t);
    range.collapse(false);
    const s = getSelection();
    s.removeAllRanges();
    s.addRange(range);
  }

  function commit() {
    if (!editing) return true;
    const t = td(act.r, act.c);
    const text = t.textContent;
    const rv = rawOrNull(act.r, act.c);
    const before = isF(rv) ? `=${rv.f}` : rv === null ? '' : String(rv);
    if (text !== before) {
      if (!setCell(act.r, act.c, text)) { t.focus(); return false; }
    }
    editing = false;
    t.contentEditable = 'false';
    renderGrid();
    return true;
  }

  function cancel() {
    if (!editing) return;
    editing = false;
    const t = td(act.r, act.c);
    t.contentEditable = 'false';
    refreshCell(act.r, act.c);
    paint();
  }

  // Barre de formule
  fx.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === 'Tab') {
      e.preventDefault();
      if (setCell(act.r, act.c, fx.value)) renderGrid();
      fx.blur();
      move(e.key === 'Enter' ? 1 : 0, e.key === 'Tab' ? 1 : 0, false);
    } else if (e.key === 'Escape') {
      fx.value = '';
      paint();
      fx.blur();
    }
  });
  fx.addEventListener('blur', () => {
    if (!editing) {
      const rv = rawOrNull(act.r, act.c);
      const before = isF(rv) ? `=${rv.f}` : rv === null ? '' : String(rv);
      if (fx.value !== before && setCell(act.r, act.c, fx.value)) renderGrid();
    }
  });

  /* ---------- Souris ---------- */
  grid.addEventListener('mousedown', (e) => {
    const cr = e.target.closest('.cr');
    if (cr) return startResize(e, +cr.dataset.cr);
    const th = e.target.closest('th');
    if (th) {
      if (th.dataset.all) { anchor = { r: 0, c: 0 }; act = { r: rows - 1, c: cols - 1 }; paint(); return; }
      if (th.dataset.c !== undefined) { anchor = { r: 0, c: +th.dataset.c }; act = { r: rows - 1, c: +th.dataset.c }; paint(); return; }
      if (th.dataset.r !== undefined) { anchor = { r: +th.dataset.r, c: 0 }; act = { r: +th.dataset.r, c: cols - 1 }; paint(); return; }
      return;
    }
    const t = e.target.closest('td');
    if (!t || (editing && t === td(act.r, act.c))) return;
    if (editing) commit();
    if (e.shiftKey) { act = { r: +t.dataset.r, c: +t.dataset.c }; paint(); return; }
    select(+t.dataset.r, +t.dataset.c, false);
    dragging = true;
  });
  grid.addEventListener('mouseover', (e) => {
    if (!dragging) return;
    const t = e.target.closest('td');
    if (!t) return;
    act = { r: +t.dataset.r, c: +t.dataset.c };
    paint();
  });
  document.addEventListener('mouseup', () => { dragging = false; });
  grid.addEventListener('dblclick', (e) => { if (e.target.closest('td')) startEdit(); });
  grid.addEventListener('focusout', (e) => { if (editing && e.target.isContentEditable) commit(); });

  // Largeur des colonnes : glisser la bordure droite de l'en-tête
  function startResize(e, c) {
    e.preventDefault();
    const x0 = e.clientX;
    const w0 = widthOf(c);
    const col = grid.querySelector(`col:nth-child(${c + 2})`);
    const move2 = (ev) => {
      const w = Math.max(40, Math.min(600, w0 + ev.clientX - x0));
      sh().widths[c] = w;
      if (col) col.style.width = `${w}px`;
    };
    const up = () => {
      document.removeEventListener('mousemove', move2);
      document.removeEventListener('mouseup', up);
      api.markDirty();
    };
    document.addEventListener('mousemove', move2);
    document.addEventListener('mouseup', up);
  }

  /* ---------- Clavier ---------- */
  document.addEventListener('keydown', (e) => {
    if (S.view !== 'editor' || S.mode !== 'sheet') return;
    const ctrl = e.ctrlKey || e.metaKey;
    if (ctrl && e.key.toLowerCase() === 'z' && !e.shiftKey) {
      if (editing) return;
      e.preventDefault();
      return undo();
    }
    if (ctrl && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey))) {
      if (editing) return;
      e.preventDefault();
      return redo();
    }
    if (ctrl && ['b', 'i', 'u'].includes(e.key.toLowerCase()) && !editing) {
      e.preventDefault();
      return toggleStyle({ b: 'b', i: 'i', u: 'u' }[e.key.toLowerCase()]);
    }
    if (ctrl && e.key.toLowerCase() === 'a' && !editing) {
      const ae = document.activeElement;
      if (['INPUT', 'SELECT', 'TEXTAREA'].includes(ae.tagName)) return;
      e.preventDefault();
      anchor = { r: 0, c: 0 };
      act = { r: rows - 1, c: cols - 1 };
      return paint();
    }
    if (ctrl || e.altKey) return;
    if (document.querySelector('dialog[open]')) return;
    if (editing) {
      if (e.key === 'Enter') {
        e.preventDefault();
        const back = tabAnchor;
        if (commit()) { if (back !== null) select(act.r + 1, back); else move(1, 0, false); }
      } else if (e.key === 'Tab') {
        e.preventDefault();
        const first = tabAnchor ?? act.c;
        if (commit()) { move(0, e.shiftKey ? -1 : 1, false); tabAnchor = first; }
      }
      else if (e.key === 'Escape') { e.preventDefault(); cancel(); }
      return;
    }
    const ae = document.activeElement;
    if (['INPUT', 'SELECT', 'TEXTAREA'].includes(ae.tagName)) return;
    if (['BUTTON', 'A'].includes(ae.tagName) && (e.key === 'Enter' || e.key === ' ')) return;
    const nav = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Enter: [1, 0], Tab: [0, e.shiftKey ? -1 : 1] };
    if (nav[e.key]) {
      e.preventDefault();
      if (e.key === 'Enter' && tabAnchor !== null) { const back = tabAnchor; return select(act.r + 1, back); }
      const [dr, dc] = nav[e.key];
      const first = tabAnchor ?? act.c;
      move(dr, dc, e.shiftKey && (e.key.startsWith('Arrow')));
      if (e.key === 'Tab') tabAnchor = first;
    } else if (e.key === 'F2') {
      e.preventDefault();
      startEdit();
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      clearSel('values');
    } else if (e.key.length === 1) {
      e.preventDefault();
      startEdit(e.key);
    }
  });

  // Copier, couper, coller (format texte, décalage des formules)
  function selectionTsv() {
    const { r1, r2, c1, c2 } = norm();
    const lines = [];
    for (let r = r1; r <= r2; r++) {
      const row = [];
      for (let c = c1; c <= c2; c++) {
        const rv = rawOrNull(r, c);
        const v = isF(rv) ? engine().getCell(cur, r, c) : rv;
        row.push(F.display(v, styleOf(r, c)));
      }
      lines.push(row.join('\t'));
    }
    return lines.join('\n');
  }
  function copySel() {
    const { r1, r2, c1, c2 } = norm();
    const cells = [];
    for (let r = r1; r <= r2; r++) {
      const row = [];
      for (let c = c1; c <= c2; c++) row.push({ v: rawOrNull(r, c), st: styleOf(r, c) });
      cells.push(row);
    }
    const text = selectionTsv();
    clip = { r1, c1, h: r2 - r1 + 1, w: c2 - c1 + 1, cells, text, sheet: cur };
    return text;
  }
  // what : 'values' (contenu), 'formats' (mise en forme) ou 'all'
  function clearSel(what) {
    const { r1, r2, c1, c2 } = norm();
    checkpoint();
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const row = sh().data[r];
      if (what !== 'formats' && row && row[c] !== undefined) row[c] = null;
      if (what !== 'values') delete sh().styles[`${r},${c}`];
    }
    touch();
    api.markDirty();
    renderGrid();
  }
  document.addEventListener('copy', (e) => {
    if (S.view !== 'editor' || S.mode !== 'sheet' || editing) return;
    if (['INPUT', 'TEXTAREA'].includes(document.activeElement.tagName)) return;
    e.preventDefault();
    e.clipboardData.setData('text/plain', copySel());
  });
  document.addEventListener('cut', (e) => {
    if (S.view !== 'editor' || S.mode !== 'sheet' || editing) return;
    if (['INPUT', 'TEXTAREA'].includes(document.activeElement.tagName)) return;
    e.preventDefault();
    e.clipboardData.setData('text/plain', copySel());
    clearSel('values');
  });
  document.addEventListener('paste', (e) => {
    if (S.view !== 'editor' || S.mode !== 'sheet' || editing) return;
    if (['INPUT', 'TEXTAREA'].includes(document.activeElement.tagName)) return;
    e.preventDefault();
    const text = e.clipboardData.getData('text/plain');
    if (!text) return;
    checkpoint();
    const dr = act.r;
    const dc = act.c;
    if (clip && clip.text === text) {
      clip.cells.forEach((row, i) => row.forEach((item, j) => {
        const r = dr + i;
        const c = dc + j;
        while (sh().data.length <= r) sh().data.push([]);
        const rowArr = sh().data[r];
        while (rowArr.length <= c) rowArr.push(null);
        let v = item.v;
        if (isF(v)) v = { f: F.shiftFormula(v.f, dr - clip.r1, dc - clip.c1) };
        rowArr[c] = v;
        const k = `${r},${c}`;
        if (item.st && Object.keys(item.st).length) sh().styles[k] = { ...item.st };
        else delete sh().styles[k];
      }));
    } else {
      text.replace(/\r?\n$/, '').split(/\r?\n/).forEach((line, i) => {
        line.split('\t').forEach((cellText, j) => {
          const p = parseInput(cellText);
          if (p.err) return;
          const r = dr + i;
          const c = dc + j;
          while (sh().data.length <= r) sh().data.push([]);
          while (sh().data[r].length <= c) sh().data[r].push(null);
          sh().data[r][c] = p.v;
        });
      });
    }
    touch();
    api.markDirty();
    renderGrid();
  });

  /* ---------- Styles de la sélection ---------- */
  function forSel(fn) {
    const { r1, r2, c1, c2 } = norm();
    checkpoint();
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) fn(r, c);
    api.markDirty();
    renderGrid();
  }
  function toggleStyle(prop) {
    const on = !!styleOf(act.r, act.c)[prop];
    forSel((r, c) => setStyle(r, c, prop, on ? null : 1, true));
  }
  function setColor(prop, value) {
    forSel((r, c) => setStyle(r, c, prop, value, true));
  }
  function setAlign(al) {
    forSel((r, c) => setStyle(r, c, 'al', al, true));
  }
  function setNf(nf) {
    forSel((r, c) => setStyle(r, c, 'nf', nf === 'std' ? null : nf, true));
  }
  function decimals(delta) {
    const now = styleOf(act.r, act.c).nf || 'std';
    const next = delta > 0
      ? { std: 'num2', int: 'num2', num2: 'num2' }[now] || now
      : { num2: 'int', int: 'std', std: 'std' }[now] || now;
    setNf(next);
  }

  // Tri de la sélection (sur la colonne active)
  function sortSel(dir) {
    const { r1, r2, c1, c2 } = norm();
    if (r2 === r1) return toast('Sélectionne au moins deux lignes à trier.', 'err');
    checkpoint();
    const keyCol = act.c;
    const kv = (r) => {
      const v = valueOf(r, keyCol);
      if (v === null || v === '') return { rank: 2, v: 0 };
      if (typeof v === 'number') return { rank: 0, v };
      return { rank: 1, v: String(typeof v === 'object' && 'e' in v ? v.e : v).toLowerCase() };
    };
    const idx = [];
    for (let r = r1; r <= r2; r++) idx.push(r);
    idx.sort((a, b) => {
      const x = kv(a);
      const y = kv(b);
      if (x.rank !== y.rank) return x.rank === 2 ? 1 : y.rank === 2 ? -1 : x.rank - y.rank;
      const cmp = x.v < y.v ? -1 : x.v > y.v ? 1 : 0;
      return dir === 'desc' ? -cmp : cmp;
    });
    const snapshot = idx.map((r) => {
      const row = [];
      for (let c = c1; c <= c2; c++) row.push({ v: rawOrNull(r, c), st: styleOf(r, c) });
      return row;
    });
    snapshot.forEach((row, i) => row.forEach((item, j) => {
      const r = r1 + i;
      const c = c1 + j;
      while (sh().data.length <= r) sh().data.push([]);
      while (sh().data[r].length <= c) sh().data[r].push(null);
      sh().data[r][c] = item.v;
      if (Object.keys(item.st).length) sh().styles[`${r},${c}`] = item.st;
      else delete sh().styles[`${r},${c}`];
    }));
    touch();
    api.markDirty();
    renderGrid();
  }

  /* ---------- Insertion et suppression de lignes / colonnes ---------- */
  function shiftStructure(axis, at, count) {
    const target = sh().name;
    sheets.forEach((s) => {
      s.data.forEach((row) => {
        if (!row) return;
        row.forEach((v, c) => {
          if (isF(v)) row[c] = { ...v, f: F.shiftStructure(v.f, s.name, target, axis, at, count) };
        });
      });
    });
    const s = sh();
    const shiftKey = (key) => {
      const [r, c] = key.split(',').map(Number);
      const pos = axis === 'row' ? r : c;
      if (count > 0) return pos >= at ? (axis === 'row' ? `${r + count},${c}` : `${r},${c + count}`) : key;
      const del = -count;
      if (pos >= at && pos < at + del) return null;
      if (pos >= at + del) return axis === 'row' ? `${r - del},${c}` : `${r},${c - del}`;
      return key;
    };
    const ns = {};
    for (const [k, st] of Object.entries(s.styles)) { const nk = shiftKey(k); if (nk) ns[nk] = st; }
    s.styles = ns;
    if (axis === 'row') {
      if (count > 0) s.data.splice(at, 0, ...Array.from({ length: count }, () => []));
      else s.data.splice(at, -count);
    } else {
      const nw = {};
      const del = Math.max(0, -count);
      for (const [k, w] of Object.entries(s.widths)) {
        const c = +k;
        if (count > 0) nw[c >= at ? c + count : c] = w;
        else if (c < at) nw[c] = w;
        else if (c >= at + del) nw[c - del] = w;
      }
      s.widths = nw;
      s.data.forEach((row) => {
        if (!row) return;
        if (count > 0) row.splice(at, 0, ...Array.from({ length: count }, () => null));
        else row.splice(at, -count);
      });
    }
    touch();
  }
  function structure(axis, where) {
    const { r1, r2, c1, c2 } = norm();
    checkpoint();
    if (axis === 'row') {
      if (where === 'above') shiftStructure('row', r1, r2 - r1 + 1);
      else if (where === 'below') shiftStructure('row', r2 + 1, r2 - r1 + 1);
      else shiftStructure('row', r1, -(r2 - r1 + 1));
    } else if (where === 'left') shiftStructure('col', c1, c2 - c1 + 1);
    else if (where === 'right') shiftStructure('col', c2 + 1, c2 - c1 + 1);
    else shiftStructure('col', c1, -(c2 - c1 + 1));
    api.markDirty();
    renderGrid();
  }

  /* ---------- Feuilles ---------- */
  function tabs() {
    tabsEl.innerHTML = sheets.map((s, i) =>
      `<button type="button" class="tab ${i === cur ? 'on' : ''}" data-i="${i}" title="Double-clic pour renommer">${ico('sheet')}<span>${esc(s.name)}</span></button>`).join('')
      + '<button type="button" class="tab-add" data-add aria-label="Nouvelle feuille" data-tip="Nouvelle feuille">' + ico('plus') + '</button>';
  }
  function switchSheet(i) {
    if (editing) commit();
    cur = i;
    anchor = { r: 0, c: 0 };
    act = { r: 0, c: 0 };
    minRows = 60;
    minCols = 26;
    tabs();
    renderGrid();
  }
  tabsEl.addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    if (b.hasAttribute('data-add')) return addSheet();
    switchSheet(Number(b.dataset.i));
  });
  tabsEl.addEventListener('dblclick', (e) => {
    const b = e.target.closest('button[data-i]');
    if (b) renameSheet(Number(b.dataset.i));
  });
  function addSheet() {
    checkpoint();
    sheets.push(emptySheet(uniqueName(`Feuille ${sheets.length + 1}`)));
    touch();
    api.markDirty();
    switchSheet(sheets.length - 1);
  }
  function dupSheet() {
    checkpoint();
    const copy = JSON.parse(JSON.stringify(sh()));
    copy.name = uniqueName(`${sh().name} (copie)`);
    sheets.splice(cur + 1, 0, copy);
    touch();
    api.markDirty();
    switchSheet(cur + 1);
  }
  function renameSheet(i) {
    const dlg = $('#prompt-dlg');
    $('#prompt-title').textContent = 'Renommer la feuille';
    $('#prompt-label').textContent = 'Nom de la feuille';
    const input = $('#prompt-input');
    input.value = sheets[i].name;
    const form = $('#prompt-form');
    const onSubmit = (e) => {
      e.preventDefault();
      const name = input.value.replace(/[[\]:*?/\\]/g, '').trim().slice(0, 31);
      dlg.close();
      if (!name || sheets.some((s, k) => k !== i && s.name.toLowerCase() === name.toLowerCase())) {
        return toast('Ce nom est vide ou déjà utilisé.', 'err');
      }
      checkpoint();
      sheets[i].name = name;
      touch();
      api.markDirty();
      tabs();
      paint();
    };
    form.addEventListener('submit', onSubmit, { once: true });
    dlg.addEventListener('close', () => form.removeEventListener('submit', onSubmit), { once: true });
    dlg.showModal();
    input.select();
  }
  function delSheet() {
    if (sheets.length < 2) return toast('Un classeur doit garder au moins une feuille.', 'err');
    if (!confirm(`Supprimer la feuille « ${sh().name} » ?`)) return;
    checkpoint();
    sheets.splice(cur, 1);
    touch();
    api.markDirty();
    cur = Math.max(0, cur - 1);
    anchor = { r: 0, c: 0 };
    act = { r: 0, c: 0 };
    tabs();
    renderGrid();
  }

  /* ---------- Recherche et remplacement dans la feuille ---------- */
  function findReplace() {
    const dlg = $('#prompt-dlg');
    $('#prompt-title').textContent = 'Rechercher dans la feuille';
    $('#prompt-label').textContent = 'Texte à rechercher (Entrée = suivant)';
    const input = $('#prompt-input');
    input.value = '';
    const form = $('#prompt-form');
    let from = { r: act.r, c: act.c + 1 };
    const onSubmit = (e) => {
      e.preventDefault();
      const q = input.value.toLowerCase();
      dlg.close();
      if (!q) return;
      const total = rows * cols;
      for (let k = 0; k < total; k++) {
        const idx = (from.r * cols + from.c + k) % total;
        const r = Math.floor(idx / cols);
        const c = idx % cols;
        const v = valueOf(r, c);
        if (v !== null && F.display(v, styleOf(r, c)).toLowerCase().includes(q)) {
          select(r, c, false);
          return toast(`Trouvé en ${colName(c)}${r + 1}`);
        }
      }
      toast('Aucun résultat dans cette feuille.', 'err');
    };
    form.addEventListener('submit', onSubmit, { once: true });
    dlg.showModal();
    input.focus();
  }

  /* ---------- Fonctions : aide ---------- */
  const FX = [
    ['Calcul', ['SOMME(plage)', 'MOYENNE(plage)', 'MIN · MAX', 'NB(plage) · NBVAL(plage)', 'PRODUIT', 'MEDIANE', 'ARRONDI(x; n) · ARRONDI.SUP · ARRONDI.INF', 'ENT(x) · MOD(x; y) · PUISSANCE(x; y)', 'RACINE(x) · ABS(x) · PI()', 'SOMMEPROD(a; b)']],
    ['Logique', ['SI(test; si_vrai; si_faux)', 'SIERREUR(valeur; si_erreur)', 'ET(…) · OU(…) · NON(x)', 'VRAI() · FAUX()']],
    ['Texte', ['CONCATENER(…)', 'GAUCHE(texte; n) · DROITE(texte; n) · STXT(texte; début; n)', 'NBCAR(texte) · MAJUSCULE · MINUSCULE · NOMPROPRE', 'SUBSTITUE(texte; ancien; nouveau)', 'TEXTE(valeur; "0,00")', 'CNUM(texte) · REPT(texte; n)']],
    ['Recherche', ['RECHERCHEV(valeur; plage; n; FAUX)', 'EQUIV(valeur; plage; 0)', 'INDEX(plage; ligne; colonne)', 'LIGNES(plage) · COLONNES(plage)']],
    ['Conditions', ['NB.SI(plage; critère)', 'SOMME.SI(plage; critère; somme)', 'MOYENNE.SI(plage; critère; moyenne)']],
    ['Date', ['AUJOURDHUI() · MAINTENANT()', 'DATE(année; mois; jour)', 'ANNEE(date) · MOIS(date) · JOUR(date)']],
    ['Information', ['ESTNUM · ESTTEXTE · ESTVIDE · ESTERREUR · ESTNA', 'PAIR(x) · IMPAIR(x) · ESTPAIR · ESTIMPAIR']],
  ];
  $('#fx-list').innerHTML = FX.map(([t, items]) =>
    `<h3 class="fx-t">${t}</h3><ul class="fx-ul">${items.map((i) => `<li><code>${esc(i)}</code></li>`).join('')}</ul>`).join('');
  $('#s-fx-open').addEventListener('click', () => $('#fx-dlg').showModal());

  /* ---------- Ruban ---------- */
  const scmd = {
    bold: () => toggleStyle('b'),
    italic: () => toggleStyle('i'),
    underline: () => toggleStyle('u'),
    'al-l': () => setAlign('l'),
    'al-c': () => setAlign('c'),
    'al-r': () => setAlign('r'),
    'dec-': () => decimals(-1),
    'dec+': () => decimals(1),
    'sort-asc': () => sortSel('asc'),
    'sort-desc': () => sortSel('desc'),
    clear: () => clearSel('values'),
    clearfmt: () => clearSel('formats'),
    'row-above': () => structure('row', 'above'),
    'row-below': () => structure('row', 'below'),
    'row-del': () => structure('row', 'del'),
    'col-left': () => structure('col', 'left'),
    'col-right': () => structure('col', 'right'),
    'col-del': () => structure('col', 'del'),
    'sheet-add': addSheet,
    'sheet-dup': dupSheet,
    'sheet-ren': () => renameSheet(cur),
    'sheet-del': delSheet,
    autosum: autosum,
    recalc: () => { touch(); renderGrid(); toast('Feuille recalculée.'); },
    showf: () => {
      showf = !showf;
      $('[data-scmd="showf"]').setAttribute('aria-pressed', String(showf));
      renderGrid();
    },
    'freeze-r': () => { checkpoint(); sh().freeze.r = sh().freeze.r ? 0 : 1; renderGrid(); api.markDirty(); },
    'freeze-c': () => { checkpoint(); sh().freeze.c = sh().freeze.c ? 0 : 1; renderGrid(); api.markDirty(); },
    grid: () => {
      const on = !grid.classList.contains('nogrid');
      grid.classList.toggle('nogrid', on);
      $('[data-scmd="grid"]').setAttribute('aria-pressed', String(!on));
    },
  };
  $$('[data-scmd]').forEach((b) => b.addEventListener('click', () => {
    const fn = scmd[b.dataset.scmd];
    if (fn) fn();
  }));
  $('#s-find').addEventListener('click', findReplace);
  $('#s-full').addEventListener('click', () => {
    if (document.fullscreenElement) document.exitFullscreen();
    else document.documentElement.requestFullscreen?.();
  });
  $('#s-fc').addEventListener('input', (e) => { $('#s-fc-bar').style.background = e.target.value; });
  $('#s-fc').addEventListener('change', (e) => setColor('c', e.target.value));
  $('#s-bg').addEventListener('input', (e) => { $('#s-bg-bar').style.background = e.target.value; });
  $('#s-bg').addEventListener('change', (e) => setColor('bg', e.target.value));
  $('#s-nf').addEventListener('change', (e) => setNf(e.target.value));
  $('#s-fc-bar').style.background = 'var(--ink)';
  $('#s-bg-bar').style.background = '#fff176';

  // Somme automatique : additionne les nombres au-dessus (ou à gauche) de la cellule active
  function autosum() {
    const { r, c } = act;
    let top = r - 1;
    while (top >= 0 && typeof valueOf(top, c) === 'number') top--;
    if (r - 1 - top > 0) {
      return setCell(r, c, `=SUM(${colName(c)}${top + 2}:${colName(c)}${r})`) && renderGrid();
    }
    let left = c - 1;
    while (left >= 0 && typeof valueOf(r, left) === 'number') left--;
    if (c - 1 - left > 0) {
      return setCell(r, c, `=SUM(${colName(left + 1)}${r + 1}:${colName(c - 1)}${r + 1})`) && renderGrid();
    }
    toast('Aucun nombre à additionner au-dessus ou à gauche.', 'err');
  }

  /* ---------- Entrées et sorties : feuilles chargées, enregistrement ---------- */
  function normalizeSheet(s, i) {
    const data = (s.data || []).map((row) => (Array.isArray(row) ? row : []));
    return {
      name: uniqueName(String(s.name || `Feuille ${i + 1}`)),
      data,
      styles: s.styles || {},
      widths: s.widths || {},
      freeze: { r: Math.min(1, s.freeze?.r || 0), c: Math.min(1, s.freeze?.c || 0) },
    };
  }
  function load(list) {
    sheets = [];
    list.forEach((s, i) => sheets.push(normalizeSheet(s, i)));
    if (!sheets.length) sheets.push(emptySheet('Feuille 1'));
    cur = 0;
    anchor = { r: 0, c: 0 };
    act = { r: 0, c: 0 };
    undoStack = [];
    redoStack = [];
    touch();
    tabs();
    renderGrid();
  }
  function reset() {
    load([emptySheet('Feuille 1')]);
  }
  function payload() {
    const e = engine();
    return sheets.map((s, si) => ({
      name: s.name,
      data: s.data.map((row, r) => (row || []).map((v, c) => {
        if (!isF(v)) return v === undefined ? null : v;
        const cached = e.getCell(si, r, c);
        const plain = cached === null || cached === undefined ? null : F.isErr(cached) ? cached.e : cached;
        return { f: v.f, v: plain };
      })),
      styles: s.styles,
      widths: s.widths,
      freeze: s.freeze,
    }));
  }

  // Cellules de formules : valeur mise en cache calculée par le moteur
  api.sheet = { load, reset, payload };
  api.on('view', (v) => { if (v === 'editor' && S.mode === 'sheet') { renderGrid(); } });
  sheets.push(emptySheet('Feuille 1'));
  tabs();
});
