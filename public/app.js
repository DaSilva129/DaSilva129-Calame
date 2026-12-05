/* Calame · by DaSilva129 — logique du client
 * Chargé dans <head> : le thème est appliqué tout de suite (pas de flash),
 * le reste de l'application démarre une fois la page prête. */
(() => {
  'use strict';

  /* ---------- Thème appliqué immédiatement ---------- */
  const THEME_KEY = 'dasilva129-calame-theme';
  const root = document.documentElement;
  let savedTheme = null;
  try { savedTheme = localStorage.getItem(THEME_KEY); } catch (_) { /* mémorisation indisponible */ }
  root.dataset.theme = savedTheme === 'light' ? 'light' : 'dark';

  function boot() {
    const $ = (s, el = document) => el.querySelector(s);
    const $$ = (s, el = document) => [...el.querySelectorAll(s)];

    const page = $('#page');
    const grid = $('#grid');
    const fx = $('#fx');
    const refBox = $('#ref');
    const nameIn = $('#name');
    const fmt = $('#fmt');
    const msg = $('#msg');
    const msgT = $('#msg-t');
    const info = $('#info');
    const zoom = $('#zoom');
    const tabsEl = $('#tabs');
    const newBtn = $('#new-btn');
    const newPop = $('#new-pop');

    const DOC_FMT = [
      ['docx', 'Word (.docx)'], ['odt', 'OpenDocument (.odt)'], ['md', 'Markdown (.md)'],
      ['html', 'Page web (.html)'], ['txt', 'Texte (.txt)'],
    ];
    const SHEET_FMT = [['xlsx', 'Excel (.xlsx)'], ['ods', 'OpenDocument (.ods)'], ['csv', 'CSV (1re feuille)']];
    const OPEN_EXT = new Set(['docx', 'odt', 'md', 'html', 'txt', 'xlsx', 'xls', 'ods', 'csv']);
    const S = {
      mode: 'doc', view: 'home', started: false, dirty: false, saving: false,
      sheets: [], cur: 0, r: 0, c: 0, rows: 60, cols: 26, editing: false,
    };

    const esc = (s) =>
      String(s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
    const ico = (id, cls = '') => `<svg class="i ${cls}" aria-hidden="true"><use href="#i-${id}"/></svg>`;

    /* ---------- Messages : barre d'état + notifications ---------- */
    msg.setAttribute('role', 'status');
    function status(text, kind = 'info') {
      msg.dataset.kind = kind;
      msgT.textContent = text;
    }

    function toast(text, kind = 'ok') {
      const el = document.createElement('div');
      el.className = `toast ${kind}`;
      el.setAttribute('role', kind === 'err' ? 'alert' : 'status');
      el.innerHTML = `${ico(kind === 'err' ? 'alert' : 'check')}<span></span>`;
      el.querySelector('span').textContent = text;
      $('#toasts').append(el);
      setTimeout(() => {
        el.classList.add('out');
        setTimeout(() => el.remove(), 320);
      }, kind === 'err' ? 5200 : 3200);
    }

    const errText = (err) => (err instanceof TypeError ? 'serveur injoignable.' : err.message || 'erreur');

    /* ---------- Thème ---------- */
    function applyTheme(t, persist) {
      root.dataset.theme = t;
      const dark = t === 'dark';
      const btn = $('#theme');
      btn.dataset.tip = dark ? 'Passer au thème clair' : 'Passer au thème sombre';
      btn.setAttribute('aria-label', btn.dataset.tip);
      $('meta[name="theme-color"]').setAttribute('content', dark ? '#05060c' : '#eef1f9');
      if (persist) {
        try { localStorage.setItem(THEME_KEY, t); } catch (_) { /* mémorisation indisponible */ }
      }
    }
    applyTheme(root.dataset.theme, false);
    $('#theme').addEventListener('click', () => applyTheme(root.dataset.theme === 'dark' ? 'light' : 'dark', true));

    /* ---------- Zoom ---------- */
    // Certains navigateurs appliquent le zoom CSS aux mesures (offsetHeight) : on le détecte une fois.
    const probe = document.createElement('div');
    probe.style.cssText = 'position:absolute;visibility:hidden;zoom:2;height:100px;width:10px';
    document.body.append(probe);
    const zoomAffectsLayout = probe.offsetHeight === 200;
    probe.remove();

    function setZoom(v) {
      const z = Math.min(200, Math.max(50, Math.round(Number(v) / 10) * 10));
      zoom.value = z;
      root.style.setProperty('--zoom', z / 100);
      $('#zoomv').textContent = `${z} %`;
      updateInfo();
    }
    zoom.addEventListener('input', (e) => setZoom(e.target.value));
    $('#zoom-out').addEventListener('click', () => setZoom(Number(zoom.value) - 10));
    $('#zoom-in').addEventListener('click', () => setZoom(Number(zoom.value) + 10));

    /* ---------- Titre, état « modifié », pastille de format ---------- */
    function updateTitle() {
      document.title =
        S.view === 'editor'
          ? `${S.dirty ? '• ' : ''}${nameIn.value.trim() || 'Sans titre'} · Calame`
          : 'Calame · DaSilva129';
    }

    function setDirty(d) {
      if (S.dirty === d) return;
      S.dirty = d;
      $('#dirty').hidden = !d;
      updateTitle();
    }

    function updateTile() {
      const t = $('#ftile');
      t.dataset.ext = fmt.value;
      t.textContent = fmt.value.toUpperCase();
    }

    window.addEventListener('beforeunload', (e) => {
      if (S.dirty) { e.preventDefault(); e.returnValue = ''; }
    });

    function confirmDiscard() {
      if (!S.dirty) return Promise.resolve(true);
      const dlg = $('#confirm');
      return new Promise((resolve) => {
        dlg.returnValue = '';
        dlg.addEventListener('close', () => resolve(dlg.returnValue === 'ok'), { once: true });
        dlg.showModal();
      });
    }

    /* ---------- Vues : accueil / éditeur ---------- */
    function renderResume() {
      const r = $('#resume');
      r.hidden = !S.started;
      if (!S.started) return;
      $('#resume-name').textContent = `${nameIn.value.trim() || 'Sans titre'}${S.dirty ? '  ·  non enregistré' : ''}`;
      const t = $('#resume-tile');
      t.dataset.ext = fmt.value;
      t.textContent = fmt.value.toUpperCase();
    }

    function setView(v) {
      S.view = v;
      document.body.dataset.view = v;
      closeMenu();
      if (v === 'home') {
        renderResume();
        $('#home').scrollTop = 0;
        status('Prêt');
      } else if (S.mode === 'doc') {
        page.focus({ preventScroll: true });
      }
      updateTitle();
      updateInfo();
    }

    function finishOpen(text, kind = 'info') {
      S.started = true;
      setDirty(false);
      setView('editor');
      status(text, kind);
    }

    /* ---------- Menu « Nouveau » ---------- */
    function closeMenu() {
      if (newPop.hidden) return;
      newPop.hidden = true;
      newBtn.setAttribute('aria-expanded', 'false');
    }
    newBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      const open = newPop.hidden;
      newPop.hidden = !open;
      newBtn.setAttribute('aria-expanded', String(open));
    });

    /* ---------- Document ---------- */
    const BAD = 'script,style,iframe,object,embed,link,meta,base,form,input,button,select,textarea,svg,math';
    const CMD_STATE = [
      'bold', 'italic', 'underline', 'strikeThrough', 'superscript', 'subscript',
      'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList',
    ];
    let lastRange = null;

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

    function rememberRange() {
      const s = window.getSelection();
      if (s.rangeCount && page.contains(s.anchorNode)) lastRange = s.getRangeAt(0).cloneRange();
    }

    function restoreRange() {
      page.focus({ preventScroll: true });
      if (lastRange) {
        const s = window.getSelection();
        s.removeAllRanges();
        s.addRange(lastRange);
      }
    }

    function focusPage() {
      if (document.activeElement !== page) restoreRange();
    }

    function afterEdit() {
      setDirty(true);
      updateInfo();
      syncToolbar();
    }

    // Reflète l'état de la sélection (gras actif, titre courant…) dans le ruban
    function syncToolbar() {
      if (S.mode !== 'doc' || S.view !== 'editor') return;
      const sel = window.getSelection();
      if (!sel.rangeCount || !page.contains(sel.anchorNode)) return;
      $$('#ribbon [data-cmd]').forEach((b) => {
        if (!CMD_STATE.includes(b.dataset.cmd)) return;
        let on = false;
        try { on = document.queryCommandState(b.dataset.cmd); } catch (_) { /* commande non gérée */ }
        b.classList.toggle('on', on);
        b.setAttribute('aria-pressed', String(on));
      });
      const el = sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement;
      const h = el && el.closest('h1,h2,h3');
      $('#block').value = h && page.contains(h) ? h.tagName.toLowerCase() : 'p';
    }

    let tbFrame = 0;
    document.addEventListener('selectionchange', () => {
      if (tbFrame) return;
      tbFrame = requestAnimationFrame(() => {
        tbFrame = 0;
        rememberRange();
        syncToolbar();
      });
    });

    const anchorAt = () => {
      if (!lastRange) return null;
      const n = lastRange.commonAncestorContainer;
      const el = n.nodeType === 1 ? n : n.parentElement;
      const a = el && el.closest('a');
      return a && page.contains(a) ? a : null;
    };

    const actions = {
      print: () => window.print(),
      table() {
        focusPage();
        const th = '<th><br></th>';
        const td = '<td><br></td>';
        document.execCommand(
          'insertHTML', false,
          `<table><thead><tr>${th.repeat(3)}</tr></thead><tbody>${`<tr>${td.repeat(3)}</tr>`.repeat(2)}</tbody></table><p><br></p>`,
        );
        afterEdit();
      },
      link() {
        rememberRange();
        const a = anchorAt();
        $('#link-url').value = a ? a.getAttribute('href') || '' : '';
        $('#link-remove').hidden = !a;
        $('#link-dlg').showModal();
        $('#link-url').select();
      },
    };

    function runRibbon(b) {
      if (b.dataset.cmd) {
        focusPage();
        document.execCommand(b.dataset.cmd, false, '');
        afterEdit();
      } else if (b.dataset.act && actions[b.dataset.act]) {
        actions[b.dataset.act]();
      }
    }
    const ribbon = $('#ribbon');
    ribbon.addEventListener('mousedown', (e) => {
      const b = e.target.closest('button');
      if (!b) return;
      e.preventDefault(); // garde la sélection dans la page
      runRibbon(b);
    });
    ribbon.addEventListener('click', (e) => {
      const b = e.target.closest('button');
      if (b && e.detail === 0) runRibbon(b); // activation au clavier (Entrée / Espace)
    });
    $('#block').addEventListener('change', (e) => {
      focusPage();
      document.execCommand('formatBlock', false, `<${e.target.value}>`);
      afterEdit();
    });

    page.addEventListener('input', () => {
      setDirty(true);
      updateInfo();
    });

    /* Fenêtre « lien » */
    $('#link-form').addEventListener('submit', (e) => {
      e.preventDefault();
      let url = $('#link-url').value.trim();
      $('#link-dlg').close();
      if (!url) return;
      if (/^(javascript|vbscript|data):/i.test(url)) {
        toast('Adresse refusée.', 'err');
        return;
      }
      if (!/^([a-z][a-z0-9+.-]*:|#|\/)/i.test(url)) {
        url = (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(url) ? 'mailto:' : 'https://') + url;
      }
      const a = anchorAt();
      if (a) {
        a.setAttribute('href', url);
        afterEdit();
        return;
      }
      restoreRange();
      if (window.getSelection().isCollapsed) {
        document.execCommand('insertHTML', false, `<a href="${esc(url)}">${esc(url)}</a>`);
      } else {
        document.execCommand('createLink', false, url);
      }
      afterEdit();
    });
    $('#link-remove').addEventListener('click', () => {
      $('#link-dlg').close();
      const a = anchorAt();
      if (a) {
        a.replaceWith(...a.childNodes);
        afterEdit();
      }
    });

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
    const txt = (x) => (typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x));
    const show = (v) => (v === null || v === undefined ? '' : typeof v === 'object' ? (v.v == null ? `=${v.f}` : txt(v.v)) : txt(v));
    const raw = (v) => (v === null || v === undefined ? '' : typeof v === 'object' ? `=${v.f}` : txt(v));
    const isNum = (v) => typeof v === 'number' || (v !== null && typeof v === 'object' && typeof v.v === 'number');
    const td = (r, c) => grid.querySelector(`td[data-r="${r}"][data-c="${c}"]`);
    const refresh = (r, c) => {
      const t = td(r, c);
      if (!t) return;
      t.textContent = show(get(r, c));
      t.classList.toggle('num', isNum(get(r, c)));
    };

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
      if (JSON.stringify(row[c]) !== JSON.stringify(v)) setDirty(true);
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
        for (let c = 0; c < S.cols; c++) {
          const v = get(r, c);
          h += `<td data-r="${r}" data-c="${c}"${isNum(v) ? ' class="num"' : ''}>${esc(show(v))}</td>`;
        }
        h += '</tr>';
      }
      grid.innerHTML = `${h}</tbody>`;
      paint();
    }

    function paint() {
      grid.querySelectorAll('.sel, .hl').forEach((n) => n.classList.remove('sel', 'hl'));
      const t = td(S.r, S.c);
      if (t) {
        t.classList.add('sel');
        t.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
      // met en évidence l'en-tête de la colonne et de la ligne actives
      const ch = grid.tHead && grid.tHead.rows[0] && grid.tHead.rows[0].cells[S.c + 1];
      const rr = grid.tBodies[0] && grid.tBodies[0].rows[S.r];
      if (ch) ch.classList.add('hl');
      if (rr) rr.cells[0].classList.add('hl');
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
      // on n'écrase pas la cellule (ni sa formule calculée) si le texte n'a pas changé
      if (t.textContent !== raw(get(S.r, S.c))) setValue(S.r, S.c, t.textContent);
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
        if (S.view === 'editor') save();
        return;
      }
      if (e.key === 'Escape' && !newPop.hidden) {
        closeMenu();
        newBtn.focus();
        return;
      }
      if (S.view !== 'editor' || S.mode !== 'sheet' || e.ctrlKey || e.metaKey || e.altKey) return;
      if ($('dialog[open]')) return;
      if (S.editing) {
        if (e.key === 'Enter') { e.preventDefault(); commit(); move(1, 0); }
        else if (e.key === 'Tab') { e.preventDefault(); commit(); move(0, e.shiftKey ? -1 : 1); }
        else if (e.key === 'Escape') { e.preventDefault(); cancel(); }
        return;
      }
      const ae = document.activeElement;
      if (['INPUT', 'SELECT', 'TEXTAREA'].includes(ae.tagName)) return;
      if (['BUTTON', 'A'].includes(ae.tagName) && (e.key === 'Enter' || e.key === ' ')) return;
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
      tabsEl.innerHTML =
        S.sheets
          .map((s, i) => `<button type="button" class="tab ${i === S.cur ? 'on' : ''}" data-i="${i}">${ico('sheet')}<span>${esc(s.name)}</span></button>`)
          .join('') +
        `<button type="button" class="tab-add" data-add data-tip="Nouvelle feuille" aria-label="Nouvelle feuille">${ico('plus')}</button>`;
    }
    tabsEl.addEventListener('click', (e) => {
      const b = e.target.closest('button');
      if (!b) return;
      commit();
      if (b.hasAttribute('data-add')) {
        S.sheets.push({ name: `Feuille ${S.sheets.length + 1}`, data: [] });
        S.cur = S.sheets.length - 1;
        setDirty(true);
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
      document.body.dataset.mode = m;
      const doc = m === 'doc';
      $('#doc-view').hidden = !doc;
      $('#ribbon').hidden = !doc;
      $('#sheet-view').hidden = doc;
      $('#fxbar').hidden = doc;
      $('#tabs').hidden = doc;
      fmt.innerHTML = (doc ? DOC_FMT : SHEET_FMT).map(([v, l]) => `<option value="${v}">${l}</option>`).join('');
      updateTile();
      updateInfo();
    }

    function setFormat(ext) {
      if ([...fmt.options].some((o) => o.value === ext)) fmt.value = ext;
      updateTile();
    }
    fmt.addEventListener('change', updateTile);
    nameIn.addEventListener('input', updateTitle);

    function updateInfo() {
      if (S.mode === 'doc') {
        const text = page.innerText.trim();
        const words = text ? text.split(/\s+/).length : 0;
        const z = zoomAffectsLayout ? Number(zoom.value) / 100 : 1;
        const pages = Math.max(1, Math.ceil(page.offsetHeight / (1123 * z))); // hauteur d'une page A4 en px
        page.toggleAttribute(
          'data-empty',
          !text && !page.querySelector('img,table,hr,li,pre,blockquote') && page.children.length <= 1,
        );
        info.innerHTML =
          `<span class="stat">${ico('align-left')}${words} mot${words > 1 ? 's' : ''}</span>` +
          `<span class="stat">${ico('hash')}${text.length} car.</span>` +
          `<span class="stat">${ico('file')}${pages} page${pages > 1 ? 's' : ''}</span>`;
      } else if (sh()) {
        const n = sh().data.reduce((k, row) => k + row.filter((v) => v !== null && v !== '').length, 0);
        info.innerHTML =
          `<span class="stat">${ico('sheet')}${esc(sh().name)}</span>` +
          `<span class="stat">${ico('hash')}${n} cellule${n > 1 ? 's' : ''} remplie${n > 1 ? 's' : ''}</span>`;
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

    async function newDoc() {
      closeMenu();
      if (!(await confirmDiscard())) return;
      page.innerHTML = '<p><br></p>';
      nameIn.value = 'Sans titre';
      setMode('doc');
      setFormat('docx');
      finishOpen('Nouveau document · Ctrl+S pour enregistrer');
    }

    async function newSheet() {
      closeMenu();
      if (!(await confirmDiscard())) return;
      nameIn.value = 'Sans titre';
      openSheets([{ name: 'Feuille 1', data: [] }]);
      setFormat('xlsx');
      finishOpen('Nouveau tableur · Ctrl+S pour enregistrer');
    }

    async function openFile(f) {
      if (!f) return;
      const m = /\.([a-z0-9]+)$/i.exec(f.name);
      const ext = m ? m[1].toLowerCase() : '';
      if (!OPEN_EXT.has(ext)) {
        status(`Format non pris en charge : ${f.name}`, 'err');
        toast(`Format non pris en charge${ext ? ` (.${ext})` : ''}.`, 'err');
        return;
      }
      if (!(await confirmDiscard())) return;
      status(`Ouverture de ${f.name}…`, 'busy');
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
        finishOpen(`Ouvert : ${f.name}`, 'ok');
        toast(`Ouvert : ${f.name}`);
      } catch (err) {
        status(`Erreur : ${errText(err)}`, 'err');
        toast(`Ouverture impossible : ${errText(err)}`, 'err');
      }
    }

    async function save() {
      if (S.saving) return;
      commit();
      commitFx();
      const base = nameIn.value.trim().replace(/[\\/:*?"<>|]/g, '') || 'document';
      const format = fmt.value;
      const doc = S.mode === 'doc';
      S.saving = true;
      $('#save').disabled = true;
      status('Enregistrement…', 'busy');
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
        setDirty(false);
        status(`Enregistré : ${base}.${format}`, 'ok');
        toast(`Enregistré : ${base}.${format}`);
      } catch (err) {
        status(`Erreur : ${errText(err)}`, 'err');
        toast(`Enregistrement impossible : ${errText(err)}`, 'err');
      } finally {
        S.saving = false;
        $('#save').disabled = false;
      }
    }

    /* ---------- Glisser-déposer d'un fichier n'importe où ---------- */
    const dropEl = $('#drop');
    let dragDepth = 0;
    const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');
    window.addEventListener('dragenter', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      dragDepth++;
      dropEl.hidden = false;
    });
    window.addEventListener('dragover', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = 'copy';
    });
    window.addEventListener('dragleave', (e) => {
      if (!hasFiles(e)) return;
      dragDepth = Math.max(0, dragDepth - 1);
      if (!dragDepth) dropEl.hidden = true;
    });
    window.addEventListener('drop', (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      dragDepth = 0;
      dropEl.hidden = true;
      openFile(e.dataTransfer.files[0]);
    });

    /* ---------- Branchements ---------- */
    $('#brand').addEventListener('click', () => {
      commit();
      commitFx();
      setView('home');
    });
    $('#new-doc').addEventListener('click', newDoc);
    $('#new-sheet').addEventListener('click', newSheet);
    $('#card-doc').addEventListener('click', newDoc);
    $('#card-sheet').addEventListener('click', newSheet);
    $('#card-open').addEventListener('click', () => $('#file').click());
    $('#open').addEventListener('click', () => $('#file').click());
    $('#resume').addEventListener('click', () => setView('editor'));
    $('#save').addEventListener('click', save);
    $('#file').addEventListener('change', (e) => {
      const f = e.target.files[0];
      e.target.value = '';
      openFile(f);
    });
    $('#about-btn').addEventListener('click', () => $('#about').showModal());

    // Fermeture des fenêtres : bouton ×, « Annuler » ou clic sur le fond
    $$('dialog.dlg').forEach((d) => d.addEventListener('click', (e) => { if (e.target === d) d.close(); }));
    document.addEventListener('click', (e) => {
      const c = e.target.closest('[data-close]');
      if (c) c.closest('dialog').close();
      if (!e.target.closest('#new-menu')) closeMenu();
      // un clic souris ne laisse pas le focus sur un bouton (Entrée reste réservée à la grille)
      if (e.detail > 0) {
        const b = e.target.closest('button');
        if (b && !b.closest('#ribbon')) b.blur();
      }
    });

    // L'animation de frappe de l'accueil ne se joue qu'une fois
    $('.typed .txt').addEventListener('animationend', (e) => e.target.classList.add('done'));

    /* ---------- Démarrage ---------- */
    page.innerHTML = '<p><br></p>';
    setMode('doc');
    setFormat('docx');
    setZoom(100);
    setView('home');
    status('Prêt');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
