/* Calame · convertisseur et outils PDF.
 * Le type du fichier est détecté : seules les opérations possibles sont proposées.
 * Les documents, tableurs et opérations PDF passent par le serveur ; les images et les pages PDF
 * sont converties dans le navigateur (rien n'est envoyé). */
Calame.use((api) => {
  'use strict';
  const { $, ico } = api;
  const CAT = {
    doc: ['docx', 'odt', 'md', 'html', 'txt', 'pptx'],
    pdf: ['pdf'],
    sheet: ['xlsx', 'xls', 'ods', 'csv', 'tsv'],
    image: ['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'],
  };
  const CAT_LABEL = { doc: 'Document', pdf: 'PDF', sheet: 'Tableur', image: 'Image' };
  const OPS = {
    doc: [['conv:docx', 'Word (.docx)'], ['conv:odt', 'OpenDocument (.odt)'], ['conv:md', 'Markdown (.md)'], ['conv:html', 'Page web (.html)'], ['conv:txt', 'Texte (.txt)'], ['conv:pdf', 'PDF (texte, mise en page simple)']],
    pdf: [['open', 'Ouvrir dans le lecteur PDF (annoter, modifier)'], ['conv:docx', 'Word (.docx), texte extrait'], ['conv:md', 'Markdown (.md), texte extrait'], ['conv:html', 'Page web (.html), texte extrait'], ['conv:txt', 'Texte (.txt)'], ['img:png', 'Pages en PNG (archive .zip)'], ['img:jpg', 'Pages en JPG (archive .zip)'], ['pdfop:merge', 'Fusionner plusieurs PDF'], ['pdfop:extract', 'Extraire des pages'], ['pdfop:delete', 'Supprimer des pages'], ['pdfop:rotate', 'Pivoter des pages'], ['pdfop:watermark', 'Ajouter un filigrane'], ['pdfop:numbers', 'Numéroter les pages'], ['pdfop:optimize', 'Réduire la taille du fichier'], ['pdfop:meta', 'Modifier les propriétés du PDF']],
    sheet: [['conv:xlsx', 'Excel (.xlsx)'], ['conv:ods', 'OpenDocument (.ods)'], ['conv:csv', 'CSV (virgules)'], ['conv:tsv', 'TSV (tabulations)'], ['conv:json', 'JSON'], ['conv:html', 'Tableau HTML'], ['conv:md', 'Tableau Markdown'], ['conv:docx', 'Tableau Word (.docx)'], ['conv:pdf', 'PDF (texte)']],
    image: [['img2:png', 'PNG'], ['img2:jpg', 'JPG'], ['img2:webp', 'WEBP'], ['img2:pdf', 'PDF (une page par image)']],
  };
  // Un PowerPoint s'ouvre dans son lecteur, et se convertit comme un document
  const opsFor = (ext) => (ext === 'pptx' ? [['open', 'Ouvrir dans le lecteur PowerPoint'], ...OPS.doc] : null);
  const PDF_FIELDS = {
    extract: '<label class="field"><span>Pages à garder (ex. 1-3, 5, 8-)</span><input id="tl-pages" autocomplete="off"></label>',
    delete: '<label class="field"><span>Pages à supprimer (ex. 2, 4-6)</span><input id="tl-pages" autocomplete="off"></label>',
    rotate: '<label class="field"><span>Pages (vide = toutes)</span><input id="tl-pages" autocomplete="off" placeholder="Toutes les pages"></label><label class="field"><span>Rotation</span><select id="tl-angle"><option value="90">90° vers la droite</option><option value="180">180°</option><option value="270">90° vers la gauche</option></select></label>',
    watermark: '<label class="field"><span>Texte du filigrane</span><input id="tl-text" value="CONFIDENTIEL" maxlength="60" autocomplete="off"></label>',
    meta: '<label class="field"><span>Titre</span><input id="tl-title" maxlength="200" autocomplete="off"></label><label class="field"><span>Auteur</span><input id="tl-author" maxlength="200" autocomplete="off"></label><label class="field"><span>Sujet</span><input id="tl-subject" maxlength="200" autocomplete="off"></label>',
  };

  let files = [];
  let cat = null;

  const dlg = document.createElement('dialog');
  dlg.id = 'tools-dlg';
  dlg.className = 'dlg';
  dlg.innerHTML = `
    <div class="dlg-body">
      <button type="button" class="icon-btn dlg-x" data-close aria-label="Fermer">${ico('x')}</button>
      <h2 class="with-ic">${ico('tool')}Convertisseur et outils PDF</h2>
      <p>Choisis un fichier : les opérations proposées dépendent de son type. Les documents et tableurs sont convertis sur ton serveur, les images et pages PDF directement dans ton navigateur. Rien n’est conservé.</p>
      <label class="field"><span>Fichier(s)</span><input id="tl-file" type="file"></label>
      <p class="tl-hint" id="tl-kind"></p>
      <label class="field"><span>Opération</span><select id="tl-op" disabled><option>Choisis d’abord un fichier</option></select></label>
      <div id="tl-opts"></div>
      <p class="tl-msg" id="tl-msg" role="status"></p>
      <div class="dlg-actions">
        <button type="button" class="btn" data-close>Fermer</button>
        <button type="button" class="btn primary" id="tl-run" disabled>Lancer</button>
      </div>
    </div>`;
  document.body.append(dlg);

  const q = (s) => dlg.querySelector(s);
  const fileIn = q('#tl-file');
  const opSel = q('#tl-op');
  const opts = q('#tl-opts');
  const msg = q('#tl-msg');
  const runBtn = q('#tl-run');
  const kindEl = q('#tl-kind');

  function say(text, kind = '') {
    msg.textContent = text;
    msg.className = `tl-msg ${kind}`;
  }

  const extOf = (name) => (/\.([a-z0-9]+)$/i.exec(name) || [, ''])[1].toLowerCase();
  const categoryOf = (ext) => Object.keys(CAT).find((k) => CAT[k].includes(ext)) || null;

  function onFiles() {
    files = [...fileIn.files];
    say('');
    if (!files.length) { cat = null; opSel.disabled = true; runBtn.disabled = true; kindEl.textContent = ''; return; }
    const ext = extOf(files[0].name);
    cat = categoryOf(ext);
    if (!cat) {
      kindEl.textContent = `Format non pris en charge (.${ext || '?'}).`;
      opSel.disabled = true;
      runBtn.disabled = true;
      return;
    }
    const multi = cat === 'image' || cat === 'pdf';
    fileIn.multiple = multi;
    if (!multi && files.length > 1) files = [files[0]];
    kindEl.textContent = `Détecté : ${CAT_LABEL[cat]} (.${ext})${files.length > 1 ? ` · ${files.length} fichiers` : ''}`;
    opSel.innerHTML = (opsFor(ext) || OPS[cat]).map(([v, l]) => `<option value="${v}">${l}</option>`).join('');
    opSel.disabled = false;
    runBtn.disabled = false;
    renderOpts();
  }

  function renderOpts() {
    const v = opSel.value;
    const pdfop = v.startsWith('pdfop:') ? v.slice(6) : null;
    opts.innerHTML = pdfop && PDF_FIELDS[pdfop] ? PDF_FIELDS[pdfop] : '';
    if (pdfop === 'merge') say('Sélectionne au moins deux PDF (Ctrl ou Maj + clic).', '');
    if (v === 'img2:pdf' && files.length === 1) say('Astuce : sélectionne plusieurs images pour un seul PDF.', '');
  }

  fileIn.addEventListener('change', onFiles);
  opSel.addEventListener('change', renderOpts);

  const readB64 = (f) => new Promise((ok, ko) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).split(',')[1]);
    r.onerror = () => ko(new Error('lecture du fichier impossible'));
    r.readAsDataURL(f);
  });

  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = Object.assign(document.createElement('a'), { href: url, download: name });
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  async function postJson(url, body) {
    const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || 'échec du traitement');
    return r.blob();
  }

  const stem = (name) => name.replace(/\.[^.]+$/, '');

  /* ---------- Conversions dans le navigateur ---------- */
  async function convertImage(file, type) {
    const bmp = await createImageBitmap(file);
    const cv = Object.assign(document.createElement('canvas'), { width: bmp.width, height: bmp.height });
    const ctx = cv.getContext('2d');
    if (type === 'image/jpeg') { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height); }
    ctx.drawImage(bmp, 0, 0);
    bmp.close?.();
    return new Promise((ok, ko) => cv.toBlob((b) => (b ? ok(b) : ko(new Error('conversion image impossible'))), type, 0.92));
  }

  async function imagesToPdf(list) {
    await api.loadScript('/vendor/pdf-lib.min.js');
    const L = window.PDFLib;
    const out = await L.PDFDocument.create();
    const A4 = [595.28, 841.89];
    const M = 40;
    for (const f of list) {
      const png = new Uint8Array(await (await convertImage(f, 'image/png')).arrayBuffer());
      const img = await out.embedPng(png);
      const page = out.addPage(A4);
      const k = Math.min((A4[0] - 2 * M) / img.width, (A4[1] - 2 * M) / img.height);
      const w = img.width * k;
      const h = img.height * k;
      page.drawImage(img, { x: (A4[0] - w) / 2, y: (A4[1] - h) / 2, width: w, height: h });
    }
    return out.save();
  }

  async function pdfPagesAsImages(file, type, ext) {
    const lib = await api.reader.loadPdfjs();
    const bytes = new Uint8Array(await file.arrayBuffer());
    const doc = await lib.getDocument({ data: bytes, cMapUrl: '/vendor/pdfjs/cmaps/', cMapPacked: true, standardFontDataUrl: '/vendor/pdfjs/standard_fonts/', isEvalSupported: false }).promise;
    const outs = [];
    try {
      for (let i = 1; i <= doc.numPages; i++) {
        say(`Rendu de la page ${i} / ${doc.numPages}…`, 'busy');
        const page = await doc.getPage(i);
        const vp = page.getViewport({ scale: 2 });
        const cv = Object.assign(document.createElement('canvas'), { width: Math.round(vp.width), height: Math.round(vp.height) });
        const ctx = cv.getContext('2d');
        ctx.fillStyle = '#fff';
        ctx.fillRect(0, 0, cv.width, cv.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        const blob = await new Promise((ok) => cv.toBlob(ok, type, 0.92));
        outs.push({ name: `${stem(file.name)}-page${String(i).padStart(3, '0')}.${ext}`, blob });
      }
    } finally {
      await doc.destroy();
    }
    return outs;
  }

  async function zipOf(entries) {
    await api.loadScript('/vendor/jszip.min.js');
    const zip = new window.JSZip();
    entries.forEach((e) => zip.file(e.name, e.blob));
    return zip.generateAsync({ type: 'blob' });
  }

  /* ---------- Exécution ---------- */
  async function run() {
    if (!files.length || !cat) return;
    const v = opSel.value;
    const base = stem(files[0].name);
    runBtn.disabled = true;
    say('Traitement en cours…', 'busy');
    try {
      if (v === 'open') {
        if (!(await api.confirmDiscard())) return say('');
        dlg.close();
        return extOf(files[0].name) === 'pptx' ? api.slides.open(files[0]) : api.reader.open(files[0]);
      }
      if (v.startsWith('img2:')) {
        const kind = v.slice(5);
        if (kind === 'pdf') {
          download(new Blob([await imagesToPdf(files)], { type: 'application/pdf' }), `${files.length > 1 ? 'images' : base}.pdf`);
        } else {
          const type = kind === 'jpg' ? 'image/jpeg' : kind === 'webp' ? 'image/webp' : 'image/png';
          const blob = await convertImage(files[0], type);
          download(blob, `${base}.${kind}`);
        }
        return say('Terminé, le fichier est téléchargé.', 'ok');
      }
      if (v.startsWith('img:')) {
        const kind = v.slice(4);
        const pages = await pdfPagesAsImages(files[0], kind === 'jpg' ? 'image/jpeg' : 'image/png', kind);
        if (pages.length === 1) download(pages[0].blob, `${base}.${kind}`);
        else download(await zipOf(pages.map((p) => ({ name: p.name, blob: p.blob }))), `${base}-${kind}.zip`);
        return say('Terminé, le fichier est téléchargé.', 'ok');
      }
      if (v.startsWith('pdfop:')) {
        const op = v.slice(6);
        const list = await Promise.all((op === 'merge' ? files : files.slice(0, 1)).map(async (f) => ({ name: f.name, data: await readB64(f) })));
        if (op === 'merge' && list.length < 2) throw new Error('choisis au moins deux PDF.');
        const body = {
          op, files: list, name: `${base}-${op}`,
          pages: q('#tl-pages')?.value || '',
          angle: q('#tl-angle')?.value,
          text: q('#tl-text')?.value || '',
          meta: op === 'meta' ? { title: q('#tl-title').value, author: q('#tl-author').value, subject: q('#tl-subject').value } : undefined,
        };
        download(await postJson('/api/tools/pdf', body), `${base}-${op}.pdf`);
        return say('Terminé, le fichier est téléchargé.', 'ok');
      }
      // Conversions de documents et tableurs : serveur
      const to = v.slice(5);
      const data = await readB64(files[0]);
      download(await postJson('/api/tools/convert', { name: files[0].name, data, to }), `${base}.${to}`);
      say('Terminé, le fichier est téléchargé.', 'ok');
    } catch (err) {
      say(`Erreur : ${api.errText(err)}`, 'err');
    } finally {
      runBtn.disabled = !files.length || !cat;
    }
  }
  runBtn.addEventListener('click', run);
  dlg.addEventListener('click', (e) => { if (e.target === dlg) dlg.close(); });

  function open() {
    fileIn.value = '';
    files = [];
    cat = null;
    opSel.innerHTML = '<option>Choisis d’abord un fichier</option>';
    opSel.disabled = true;
    runBtn.disabled = true;
    kindEl.textContent = '';
    opts.innerHTML = '';
    say('');
    dlg.showModal();
  }

  api.tools = { open };
});
