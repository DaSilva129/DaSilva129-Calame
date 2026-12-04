(() => {
  'use strict';

  const $ = (s) => document.querySelector(s);
  const page = $('#page');
  const grid = $('#grid');
  const fx = $('#fx');
  const refBox = $('#ref');
  const nameIn = $('#name');
  const fmt = $('#fmt');
  const theme = $('#theme');
  const msg = $('#msg');
  const info = $('#info');
  const DOC_FMT = [
    ['docx', 'Word (.docx)'], ['odt', 'OpenDocument (.odt)'], ['md', 'Markdown (.md)'],
    ['html', 'Page web (.html)'], ['txt', 'Texte (.txt)'],
  ];
  const SHEET_FMT = [['xlsx', 'Excel (.xlsx)'], ['ods', 'OpenDocument (.ods)'], ['csv', 'CSV (1re feuille)']];
  const S = { mode: 'doc', sheets: [], cur: 0, r: 0, c: 0, rows: 60, cols: 26, editing: false };

  const esc = (s) =>
    String(s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
  const status = (t) => { msg.textContent = t; };

  /* ---------- Thème ---------- */
  function setTheme(t) {
    document.documentElement.dataset.theme = t;
    theme.value = t;
    try { localStorage.setItem('dasilva129-calame-theme', t); } catch (_) { /* mémorisation indisponible */ }
  }
  theme.addEventListener('change', () => setTheme(theme.value));
  let saved = null;
  try { saved = localStorage.getItem('dasilva129-calame-theme'); } catch (_) { /* idem */ }
  setTheme(saved === 'dark' ? 'dark' : 'light');

  $('#zoom').addEventListener('input', (e) => {
    document.documentElement.style.setProperty('--zoom', e.target.value / 100);
    $('#zoomv').textContent = `${e.target.value} %`;
  });

  /* ---------- Document ---------- */
  const BAD = 'script,style,iframe,object,embed,link,meta,base,form,input,button,select,textarea,svg,math';

  // Nettoie le HTML importé : aucun script, aucun gestionnaire on*, aucun lien javascript:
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

  $('#ribbon').addEventListener('mousedown', (e) => {
    const b = e.target.closest('button[data-cmd]');
    if (!b) return;
    e.preventDefault(); // garde la sélection dans la page
    document.execCommand(b.dataset.cmd, false, null);
    updateInfo();
  });
  $('#block').addEventListener('change', (e) => document.execCommand('formatBlock', false, e.target.value));
  page.addEventListener('input', updateInfo);

  /* ---------- Tableur : modèle et affichage ---------- */
  const sh = () => S.sheets[S.cur];
  const colName = (n) => {
    let s = '';
    for (let k = n + 1; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(65 + ((k - 1) % 26)) + s;
    return s;
  };
  const get = (r, c) => {
    const row = sh().data[r];
    return row && row[c] !== undefined ? row[c] : null;
  };
  const show = (v) => (v === null || v === undefined ? '' : typeof v === 'object' ? (v.v ?? `=${v.f}`) : String(v));
  const raw = (v) => (v === null || v === undefined ? '' : typeof v === 'object' ? `=${v.f}` : String(v));
  const td = (r, c) => grid.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
  const refresh = (r, c) => { const t = td(r, c); if (t) t.textContent = show(get(r, c)); };

  // Saisie : "=..." = formule, nombre si possible, sinon texte
  function setValue(r, c, text) {
    const d = sh().data;
    while (d.length <= r) d.push([]);
    const row = d[r];
    while (row.length <= c) row.push(null);
    const t = text.trim();
    let v = text;
    if (text === '') v = null;
    else if (text.length > 1 && text[0] === '=') v = { f: text.slice(1) };
    else if (/^[-+]?(\d+(\.\d*)?|\.\d+)(e[-+]?\d+)?$/i.test(t)) v = Number(t);
    else if (t === 'TRUE' || t === 'FALSE') v = t === 'TRUE';
    row[c] = v;
  }

  function commitFx() {
    if (S.mode !== 'sheet' || fx.value === raw(get(S.r, S.c))) return;
    setValue(S.r, S.c, fx.value);
    refresh(S.r, S.c);
    updateInfo();
  }

  function fit() {
    const d = sh().data;
    S.rows = Math.max(60, d.length + 30);
    S.cols = Math.max(26, d.reduce((m, row) => Math.max(m, row.length), 0) + 5);
  }

  function renderGrid() {
    let h = '<thead><tr><th></th>';
    for (let c = 0; c < S.cols; c++) h += `<th>${colName(c)}</th>`;
    h += '</tr></thead><tbody>';
    for (let r = 0; r < S.rows; r++) {
      h += `<tr><th>${r + 1}</th>`;
      for (let c = 0; c < S.cols; c++) h += `<td data-r="${r}" data-c="${c}">${esc(show(get(r, c)))}</td>`;
      h += '</tr>';
    }
    grid.innerHTML = `${h}</tbody>`;
    paint();
  }

  function paint() {
    grid.querySelectorAll('td.sel').forEach((t) => t.classList.remove('sel'));
    const t = td(S.r, S.c);
    if (t) {
      t.classList.add('sel');
      t.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
    refBox.textContent = `${colName(S.c)}${S.r + 1}`;
    if (!S.editing) fx.value = raw(get(S.r, S.c));
  }

  function select(r, c) {
    if (S.editing) commit();
    S.r = r;
    S.c = c;
    paint();
  }

  function move(dr, dc) {
    const r = Math.max(0, S.r + dr);
    const c = Math.max(0, S.c + dc);
    if (r > S.rows - 3 || c > S.cols - 3) {
      S.rows = Math.max(S.rows, r + 30);
      S.cols = Math.max(S.cols, c + 5);
      renderGrid();
    }
    select(r, c);
  }

  function startEdit(seed) {
    const t = td(S.r, S.c);
    if (!t || S.editing) return;
    S.editing = true;
    t.contentEditable = 'true';
    t.textContent = seed !== undefined ? seed : raw(get(S.r, S.c));
    t.focus();
    const range = document.createRange();
    range.selectNodeContents(t);
    range.collapse(false);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
  }

  function commit() {
    if (!S.editing) return;
    const t = td(S.r, S.c);
    S.editing = false;
    setValue(S.r, S.c, t.textContent);
    t.contentEditable = 'false';
    refresh(S.r, S.c);
    paint();
    updateInfo();
  }

  function cancel() {
    if (!S.editing) return;
    S.editing = false;
    const t = td(S.r, S.c);
    t.contentEditable = 'false';
    refresh(S.r, S.c);
    paint();
  }

  grid.addEventListener('mousedown', (e) => {
    const t = e.target.closest('td');
    if (!t || (S.editing && t === td(S.r, S.c))) return;
    commitFx();
    select(Number(t.dataset.r), Number(t.dataset.c));
  });
  grid.addEventListener('dblclick', (e) => {
    if (e.target.closest('td')) startEdit();
  });
  grid.addEventListener('focusout', (e) => {
    if (S.editing && e.target.isContentEditable) commit();
  });

  fx.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === 'Tab') {
      e.preventDefault();
      commitFx();
      move(e.key === 'Enter' ? 1 : 0, e.key === 'Tab' ? 1 : 0);
      fx.blur();
    } else if (e.key === 'Escape') {
      fx.value = raw(get(S.r, S.c));
      fx.blur();
    }
  });
  fx.addEventListener('blur', () => commitFx());

  // Raccourcis globaux : Ctrl+S, puis navigation clavier du tableur
  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      save();
      return;
    }
    if (S.mode !== 'sheet' || e.ctrlKey || e.metaKey || e.altKey) return;
    if (S.editing) {
      if (e.key === 'Enter') { e.preventDefault(); commit(); move(1, 0); }
      else if (e.key === 'Tab') { e.preventDefault(); commit(); move(0, e.shiftKey ? -1 : 1); }
      else if (e.key === 'Escape') { e.preventDefault(); cancel(); }
      return;
    }
    if (['INPUT', 'SELECT', 'TEXTAREA'].includes(document.activeElement.tagName)) return;
    const nav = {
      ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1],
      Enter: [1, 0], Tab: [0, e.shiftKey ? -1 : 1],
    };
    if (nav[e.key]) {
      e.preventDefault();
      move(...nav[e.key]);
    } else if (e.key === 'F2') {
      e.preventDefault();
      startEdit();
    } else if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault();
      setValue(S.r, S.c, '');
      refresh(S.r, S.c);
      paint();
      updateInfo();
    } else if (e.key.length === 1) {
      e.preventDefault();
      startEdit(e.key);
    }
  });

  /* ---------- Onglets de feuilles ---------- */
  function tabs() {
    $('#tabs').innerHTML =
      S.sheets.map((s, i) => `<button data-i="${i}" class="${i === S.cur ? 'on' : ''}">${esc(s.name)}</button>`).join('') +
      '<button data-add title="Nouvelle feuille">+</button>';
  }
  $('#tabs').addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    commit();
    if (b.hasAttribute('data-add')) {
      S.sheets.push({ name: `Feuille ${S.sheets.length + 1}`, data: [] });
      S.cur = S.sheets.length - 1;
    } else {
      S.cur = Number(b.dataset.i);
    }
    tabs();
    fit();
    renderGrid();
    select(0, 0);
    updateInfo();
  });

  /* ---------- Modes, formats, barre d'état ---------- */
  function setMode(m) {
    S.mode = m;
    const doc = m === 'doc';
    $('#doc-view').hidden = !doc;
    $('#ribbon').hidden = !doc;
    $('#sheet-view').hidden = doc;
    $('#fxbar').hidden = doc;
    $('#tabs').hidden = doc;
    fmt.innerHTML = (doc ? DOC_FMT : SHEET_FMT).map(([v, l]) => `<option value="${v}">${l}</option>`).join('');
    updateInfo();
  }

  function setFormat(ext) {
    if ([...fmt.options].some((o) => o.value === ext)) fmt.value = ext;
  }

  function updateInfo() {
    if (S.mode === 'doc') {
      const text = page.innerText.trim();
      const words = text ? text.split(/\s+/).length : 0;
      const pages = Math.max(1, Math.ceil(page.offsetHeight / 1123)); // hauteur d'une page A4 en px
      info.textContent = `${words} mots · ${text.length} car. · ${pages} page${pages > 1 ? 's' : ''}`;
    } else if (sh()) {
      const n = sh().data.reduce((k, row) => k + row.filter((v) => v !== null && v !== '').length, 0);
      info.textContent = `${sh().name} · ${n} cellule${n > 1 ? 's' : ''} remplie${n > 1 ? 's' : ''}`;
    }
  }

  /* ---------- Nouveau, ouverture, enregistrement ---------- */
  function openSheets(sheets) {
    S.sheets = sheets;
    S.cur = 0;
    setMode('sheet');
    tabs();
    fit();
    renderGrid();
    select(0, 0);
  }

  function newDoc() {
    page.innerHTML = '<p><br></p>';
    nameIn.value = 'Sans titre';
    setMode('doc');
    setFormat('docx');
  }

  function newSheet() {
    nameIn.value = 'Sans titre';
    openSheets([{ name: 'Feuille 1', data: [] }]);
    setFormat('xlsx');
  }

  async function openFile(e) {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    status(`Ouverture de ${f.name}…`);
    try {
      const r = await fetch('/api/open', {
        method: 'POST',
        headers: { 'X-Filename': encodeURIComponent(f.name) },
        body: f,
      });
      const d = await r.json().catch(() => ({ error: 'Réponse invalide du serveur.' }));
      if (!r.ok) throw new Error(d.error || 'erreur');
      nameIn.value = d.name;
      if (d.kind === 'doc') {
        setMode('doc');
        page.innerHTML = sanitize(d.html) || '<p><br></p>';
      } else {
        openSheets(d.sheets);
      }
      setFormat(d.ext);
      updateInfo();
      status(`Ouvert : ${f.name}`);
    } catch (err) {
      status(`Erreur : ${err.message}`);
    }
  }

  async function save() {
    commit();
    commitFx();
    const base = nameIn.value.trim().replace(/[\\/:*?"<>|]/g, '') || 'document';
    const format = fmt.value;
    const doc = S.mode === 'doc';
    status('Enregistrement…');
    try {
      const r = await fetch(doc ? '/api/save/doc' : '/api/save/sheet', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(
          doc ? { html: page.innerHTML, format, name: base } : { sheets: S.sheets, format, name: base },
        ),
      });
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || 'échec');
      const url = URL.createObjectURL(await r.blob());
      const a = Object.assign(document.createElement('a'), { href: url, download: `${base}.${format}` });
      document.body.append(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      status(`Enregistré : ${base}.${format}`);
    } catch (err) {
      status(`Erreur : ${err.message}`);
    }
  }

  $('#new-doc').addEventListener('click', newDoc);
  $('#new-sheet').addEventListener('click', newSheet);
  $('#open').addEventListener('click', () => $('#file').click());
  $('#file').addEventListener('change', openFile);
  $('#save').addEventListener('click', save);

  newDoc();
  status('Prêt · Ctrl+S pour enregistrer');
})();
