/* Calame · by DaSilva129 — coque de l'application.
 * Chargé dans <head> : le thème et la couleur d'accent sont appliqués avant le premier affichage.
 * Les modules (formula, docx, word, sheet, reader, slides, tools, settings) s'enregistrent avec Calame.use(api => …). */
(() => {
  'use strict';

  /* ---------- Préférences : mémorisées dans ce navigateur ---------- */
  const PREF_KEY = 'calame-prefs';
  const LEGACY_THEME_KEY = 'dasilva129-calame-theme';
  const DEFAULTS = {
    theme: 'system',          // white | black | system
    accent: 'blue',           // blue | violet | green | orange | rose | mono
    reduceMotion: false,
    confirmClose: true,       // demander avant de fermer un fichier modifié
    docFormat: 'docx',        // format proposé pour un nouveau document
    sheetFormat: 'xlsx',      // format proposé pour un nouveau tableur
    pdfLayout: 'scroll',      // scroll | single | double
    pdfLook: 'original',      // original | sepia | night
    pdfBright: 100,
    pdfContrast: 100,
    pdfRemember: true,        // reprendre à la dernière page
    speechRate: 1,            // vitesse de la lecture vocale
    slideNotes: false,        // notes du présentateur affichées
  };
  const ACCENTS = { blue: '#2f5bff', violet: '#7b4dff', green: '#14a058', orange: '#f06a1a', rose: '#e0407a', mono: null };

  const root = document.documentElement;
  const mq = window.matchMedia ? window.matchMedia('(prefers-color-scheme: dark)') : null;
  let prefs = { ...DEFAULTS };
  try {
    const saved = JSON.parse(localStorage.getItem(PREF_KEY) || 'null');
    if (saved && typeof saved === 'object') {
      prefs = { ...DEFAULTS, ...saved };
    } else {
      // Migration : l'ancien choix « clair / sombre » devient « blanc / noir »
      const old = localStorage.getItem(LEGACY_THEME_KEY);
      if (old === 'light' || old === 'dark') prefs.theme = old === 'light' ? 'white' : 'black';
    }
  } catch (_) { /* stockage indisponible : valeurs par défaut */ }

  const resolveTheme = (t) => (t === 'system' ? (mq && mq.matches ? 'black' : 'white') : t === 'black' ? 'black' : 'white');

  function applyAppearance() {
    root.dataset.theme = resolveTheme(prefs.theme);
    root.dataset.accent = ACCENTS[prefs.accent] === undefined ? 'blue' : prefs.accent;
    if (ACCENTS[prefs.accent]) root.style.setProperty('--accent', ACCENTS[prefs.accent]);
    else root.style.removeProperty('--accent');
    root.classList.toggle('reduce-motion', !!prefs.reduceMotion);
    const meta = document.querySelector('meta[name="theme-color"]');
    if (meta) meta.setAttribute('content', root.dataset.theme === 'black' ? '#000000' : '#ffffff');
  }
  applyAppearance();
  if (mq && mq.addEventListener) mq.addEventListener('change', () => { if (prefs.theme === 'system') applyAppearance(); });

  const Calame = (window.Calame = {
    inits: [],
    use(fn) { this.inits.push(fn); },
  });

  function boot() {
    const $ = (s, el = document) => el.querySelector(s);
    const $$ = (s, el = document) => [...el.querySelectorAll(s)];
    const esc = (s) => String(s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
    const ico = (id, cls = '') => `<svg class="i ${cls}" aria-hidden="true"><use href="#i-${id}"/></svg>`;

    const msg = $('#msg');
    const msgT = $('#msg-t');
    const info = $('#info');
    const nameIn = $('#name');
    const fmt = $('#fmt');
    const zoom = $('#zoom');
    const newBtn = $('#new-btn');
    const newPop = $('#new-pop');
    const page = $('#page');

    const DOC_FMT = [['docx', 'Word (.docx)'], ['odt', 'OpenDocument (.odt)'], ['md', 'Markdown (.md)'], ['html', 'Page web (.html)'], ['txt', 'Texte (.txt)']];
    const SHEET_FMT = [['xlsx', 'Excel (.xlsx)'], ['ods', 'OpenDocument (.ods)'], ['csv', 'CSV (1re feuille)'], ['tsv', 'TSV (tabulations)'], ['json', 'JSON (données)']];
    const OPEN_EXT = new Set(['docx', 'odt', 'md', 'html', 'txt', 'xlsx', 'xls', 'ods', 'csv', 'tsv', 'pdf', 'pptx']);

    const S = {
      mode: 'doc', view: 'home', lastView: 'editor', started: false, dirty: false, saving: false,
      docTitle: 'Sans titre', tab: { doc: 'home', sheet: 'home' },
    };
    const listeners = {};
    const histories = {};
    const scripts = {};
    const modules = {};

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
        setTimeout(() => el.remove(), 300);
      }, kind === 'err' ? 5200 : 3000);
    }

    const errText = (err) => (err instanceof TypeError ? 'serveur injoignable.' : (err && err.message) || 'erreur');

    /* ---------- Bus d'événements entre modules ---------- */
    const on = (ev, fn) => { (listeners[ev] ||= []).push(fn); };
    const emit = (ev, data) => (listeners[ev] || []).forEach((fn) => fn(data));

    /* ---------- Préférences (API partagée par les modules) ---------- */
    function savePrefs() {
      try { localStorage.setItem(PREF_KEY, JSON.stringify(prefs)); } catch (_) { /* stockage indisponible */ }
    }
    const prefsApi = {
      get: (k) => prefs[k],
      all: () => ({ ...prefs }),
      defaults: () => ({ ...DEFAULTS }),
      set(k, v) {
        if (prefs[k] === v) return;
        prefs[k] = v;
        savePrefs();
        if (['theme', 'accent', 'reduceMotion'].includes(k)) applyAppearance();
        emit('pref', { key: k, value: v });
      },
      reset() {
        prefs = { ...DEFAULTS };
        savePrefs();
        applyAppearance();
        emit('pref', { key: '*', value: null });
      },
    };

    /* ---------- Zoom (partagé par le document et le tableur) ---------- */
    function setZoom(v) {
      const z = Math.min(200, Math.max(50, Math.round(Number(v) / 10) * 10));
      zoom.value = z;
      root.style.setProperty('--zoom', z / 100);
      $('#zoomv').textContent = `${z} %`;
      emit('zoom', z / 100);
    }
    zoom.addEventListener('input', (e) => setZoom(e.target.value));
    $('#zoom-out').addEventListener('click', () => setZoom(Number(zoom.value) - 10));
    $('#zoom-in').addEventListener('click', () => setZoom(Number(zoom.value) + 10));

    /* ---------- Titre, état « modifié », pastille de format ---------- */
    function updateTitle() {
      document.title = S.view === 'home' ? 'Calame · DaSilva129' : `${S.dirty ? '• ' : ''}${S.docTitle} · Calame`;
    }

    function setDirty(d) {
      if (S.dirty === d) return;
      S.dirty = d;
      $('#dirty').hidden = !d;
      updateTitle();
    }

    function setDocName(name) {
      nameIn.value = name;
      S.docTitle = String(name || 'Sans titre').trim() || 'Sans titre';
      updateTitle();
      renderResume();
    }

    function setFormat(ext) {
      if ([...fmt.options].some((o) => o.value === ext)) fmt.value = ext;
      updateTile();
    }

    function updateTile() {
      const t = $('#ftile');
      t.dataset.ext = fmt.value;
      t.textContent = fmt.value.toUpperCase();
    }

    fmt.addEventListener('change', updateTile);
    nameIn.addEventListener('input', () => setDocName(nameIn.value));

    window.addEventListener('beforeunload', (e) => {
      if (S.dirty) { e.preventDefault(); e.returnValue = ''; }
    });

    // Demande avant d'abandonner un document modifié. Quand l'utilisateur accepte l'abandon,
    // le document n'est plus considéré comme modifié : sinon la demande réapparaîtrait à chaque action.
    function confirmDiscard() {
      if (!S.dirty) return Promise.resolve(true);
      if (!prefs.confirmClose) {
        setDirty(false);
        return Promise.resolve(true);
      }
      const dlg = $('#confirm');
      return new Promise((resolve) => {
        dlg.returnValue = '';
        dlg.addEventListener('close', () => {
          const ok = dlg.returnValue === 'ok';
          if (ok) setDirty(false);
          resolve(ok);
        }, { once: true });
        dlg.showModal();
      });
    }

    /* ---------- Vues : accueil / éditeur / lecteur PDF / lecteur PowerPoint ---------- */
    function renderResume() {
      const r = $('#resume');
      r.hidden = !S.started;
      if (!S.started) return;
      $('#resume-name').textContent = `${S.docTitle}${S.dirty ? '  ·  non enregistré' : ''}`;
      const t = $('#resume-tile');
      t.dataset.ext = fmt.value;
      t.textContent = fmt.value.toUpperCase();
    }

    function setView(v) {
      if (v !== 'home') S.lastView = v;
      S.view = v;
      document.body.dataset.view = v;
      closeMenu();
      if (v === 'home') {
        renderResume();
        $('#home').scrollTop = 0;
        status('Prêt');
      } else if (v === 'editor' && S.mode === 'doc') {
        page.focus({ preventScroll: true });
      }
      updateTitle();
      emit('view', v);
    }

    function setMode(m) {
      S.mode = m;
      document.body.dataset.mode = m;
      $('#doc-view').hidden = m !== 'doc';
      $('#sheet-view').hidden = m !== 'sheet';
      $('#fxbar').hidden = m !== 'sheet';
      $('#tabs').hidden = m !== 'sheet';
      const list = m === 'doc' ? DOC_FMT : SHEET_FMT;
      fmt.innerHTML = list.map(([v, l]) => `<option value="${v}">${l}</option>`).join('');
      updateTile();
      refreshRibbon();
      emit('mode', m);
    }

    function finishOpen(text, kind = 'info') {
      S.started = true;
      setDirty(false);
      setView('editor');
      status(text, kind);
    }

    /* ---------- Ruban : onglets par mode ---------- */
    function refreshRibbon() {
      const tab = S.tab[S.mode];
      $$('.rtab').forEach((b) => {
        const mine = b.dataset.m === S.mode;
        b.hidden = !mine;
        const on = mine && b.dataset.tab === tab;
        b.classList.toggle('on', on);
        b.setAttribute('aria-selected', String(on));
      });
      $$('.rp').forEach((p) => { p.hidden = !(p.dataset.m === S.mode && p.dataset.tab === tab); });
    }
    $$('.rtab').forEach((b) => b.addEventListener('click', () => {
      S.tab[b.dataset.m] = b.dataset.tab;
      refreshRibbon();
    }));

    // Les boutons du ruban ne volent pas la sélection du document (sauf listes et couleurs)
    const ribbon = $('#ribbon');
    ribbon.addEventListener('mousedown', (e) => {
      if (e.target.closest('button.tb, button.btn, button.rtab')) e.preventDefault();
    });

    /* ---------- Historique (annuler / rétablir) : chaque module s'enregistre ---------- */
    const api = {
      $, $$, esc, ico, S, status, toast, errText, on, emit, setDirty, updateTitle, setDocName, setFormat, setMode,
      setView, finishOpen, confirmDiscard, setInfo: (html) => { info.innerHTML = html; },
      setZoomValue: setZoom, getZoom: () => Number(zoom.value) / 100,
      prefs: prefsApi,
      registerHistory(mode, h) { histories[mode] = h; },
      undo() { histories[S.mode]?.undo(); },
      redo() { histories[S.mode]?.redo(); },
      setFormatOptions(list) { fmt.innerHTML = list.map(([v, l]) => `<option value="${v}">${l}</option>`).join(''); updateTile(); },
      markDirty: () => setDirty(true),
      download,
      postBlob,
      refreshRibbon,
      // Chargement à la demande des bibliothèques du dossier vendor (une seule fois)
      loadScript(url) {
        return (scripts[url] ||= new Promise((ok, ko) => {
          const el = document.createElement('script');
          el.src = url;
          el.onload = () => ok();
          el.onerror = () => { delete scripts[url]; ko(new Error('bibliothèque introuvable')); };
          document.head.append(el);
        }));
      },
      importModule(url) { return (modules[url] ||= import(url)); },
    };
    $$('[data-act="undo"]').forEach((b) => b.addEventListener('click', () => api.undo()));
    $$('[data-act="redo"]').forEach((b) => b.addEventListener('click', () => api.redo()));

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

    /* ---------- Téléchargement et envoi au serveur ---------- */
    function download(blob, name) {
      const url = URL.createObjectURL(blob);
      const a = Object.assign(document.createElement('a'), { href: url, download: name });
      document.body.append(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 5000);
    }

    async function postBlob(url, body) {
      const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || 'échec');
      return r.blob();
    }

    /* ---------- Nouveau, ouverture, enregistrement ---------- */
    const pick = (list, ext, fallback) => (list.some(([v]) => v === ext) ? ext : fallback);

    async function newDoc() {
      closeMenu();
      if (!(await confirmDiscard())) return;
      setMode('doc');
      api.word.reset();
      setFormat(pick(DOC_FMT, prefs.docFormat, 'docx'));
      setDocName('Sans titre');
      setDirty(false);
      finishOpen('Nouveau document · Ctrl+S pour enregistrer');
    }

    async function newSheet() {
      closeMenu();
      if (!(await confirmDiscard())) return;
      setMode('sheet');
      api.sheet.reset();
      setFormat(pick(SHEET_FMT, prefs.sheetFormat, 'xlsx'));
      setDocName('Sans titre');
      setDirty(false);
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
      if (ext === 'pdf') {
        api.reader.open(f);
        return;
      }
      if (ext === 'pptx') {
        api.slides.open(f);
        return;
      }
      status(`Ouverture de ${f.name}…`, 'busy');
      try {
        const r = await fetch('/api/open', {
          method: 'POST',
          headers: { 'X-Filename': encodeURIComponent(f.name) },
          body: f,
        });
        const d = await r.json().catch(() => ({ error: 'Réponse invalide du serveur.' }));
        if (!r.ok) throw new Error(d.error || 'erreur');
        if (d.kind === 'doc') {
          setMode('doc');
          api.word.load(d.html);
          setFormat(d.ext);
        } else {
          setMode('sheet');
          api.sheet.load(d.sheets);
          setFormat(d.ext === 'xls' ? 'xlsx' : d.ext);
        }
        setDocName(d.name);
        setDirty(false);
        finishOpen(`Ouvert : ${f.name}`, 'ok');
        toast(`Ouvert : ${f.name}`);
      } catch (err) {
        status(`Erreur : ${errText(err)}`, 'err');
        toast(`Ouverture impossible : ${errText(err)}`, 'err');
      }
    }

    async function save() {
      if (S.view === 'pdf') return api.reader.save();
      if (S.view === 'slides') return toast('Le lecteur PowerPoint affiche le fichier sans le modifier.', 'err');
      if (S.view !== 'editor' || S.saving) return;
      S.saving = true;
      $('#save').disabled = true;
      status('Enregistrement…', 'busy');
      const base = nameIn.value.trim().replace(/[\\/:*?"<>|]/g, '') || 'document';
      const format = fmt.value;
      try {
        let blob;
        if (S.mode === 'doc') {
          blob = format === 'docx'
            ? await api.word.toDocx(base)
            : await postBlob('/api/save/doc', { html: api.word.html(), format, name: base });
        } else {
          blob = await postBlob('/api/save/sheet', { sheets: api.sheet.payload(), format, name: base });
        }
        download(blob, `${base}.${format}`);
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
    $('#brand').addEventListener('click', async () => {
      if (!(await confirmDiscard())) return;
      setView('home');
    });
    $('#new-doc').addEventListener('click', newDoc);
    $('#new-sheet').addEventListener('click', newSheet);
    $('#card-doc').addEventListener('click', newDoc);
    $('#card-sheet').addEventListener('click', newSheet);
    $('#card-pdf').addEventListener('click', () => $('#file').click());
    $('#card-pptx').addEventListener('click', () => $('#file').click());
    $('#card-open').addEventListener('click', () => $('#file').click());
    $('#card-tools').addEventListener('click', () => api.tools && api.tools.open());
    $('#tools-btn').addEventListener('click', () => api.tools && api.tools.open());
    $('#open').addEventListener('click', () => $('#file').click());
    $('#resume').addEventListener('click', () => {
      const v = S.lastView;
      if (v === 'pdf' && api.reader.hasDoc()) setView('pdf');
      else if (v === 'slides' && api.slides.hasDoc()) setView('slides');
      else setView('editor');
    });
    $('#save').addEventListener('click', save);
    $('#file').addEventListener('change', (e) => {
      const f = e.target.files[0];
      e.target.value = '';
      openFile(f);
    });
    $('#about-btn').addEventListener('click', () => $('#about').showModal());
    $('#prefs-btn').addEventListener('click', () => api.openPrefs && api.openPrefs());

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

    // Raccourci global : Ctrl+S (document, tableur ou PDF) et fermeture du menu
    document.addEventListener('keydown', (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        if (S.view === 'editor' || S.view === 'pdf' || S.view === 'slides') save();
        return;
      }
      if (e.key === 'Escape' && !newPop.hidden) {
        closeMenu();
        newBtn.focus();
      }
    });

    // Ouvrir un fichier avec le sélecteur : l'accept couvre tous les formats
    api.setFormatOptions(DOC_FMT);

    /* ---------- Démarrage : chaque module s'initialise ---------- */
    Calame.api = api;
    Calame.inits.forEach((fn) => {
      try { fn(api); } catch (err) { console.error('Module Calame :', err); }
    });
    api.setFormatOptions(DOC_FMT);
    setMode('doc');
    setFormat('docx');
    setZoom(100);
    setView('home');
    status('Prêt');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
