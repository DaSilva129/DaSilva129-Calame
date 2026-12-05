/* Calame · outils PDF, PowerPoint et conversions (chargé après pro.js).
 * Les traitements se font sur le serveur (lib/tools.js) ; l'aperçu PDF reste dans le navigateur. */
(() => {
  'use strict';

  document.head.append(Object.assign(document.createElement('link'), { rel: 'stylesheet', href: 'tools.css?v=1' }));

  const $ = (s) => document.querySelector(s);
  const ico = (id, cls = '') => `<svg class="i ${cls}" aria-hidden="true"><use href="#i-${id}"/></svg>`;
  $('.sprite').insertAdjacentHTML('beforeend',
    '<symbol id="i-tool" viewBox="0 0 24 24"><path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/></symbol>');

  const READ = '.pdf,.pptx,.docx,.odt,.md,.txt,.html';
  const TOOLS = {
    preview: { group: 'Lire', label: 'Aperçu PDF dans le navigateur', accept: '.pdf', many: false, fields: [] },
    open: { group: 'Lire', label: 'Ouvrir PDF ou PowerPoint dans l’éditeur', accept: READ, many: false, fields: [] },
    convert: { group: 'Convertir', label: 'Convertir vers un autre format', accept: READ, many: false, fields: ['to'] },
    merge: { group: 'PDF', label: 'Fusionner des PDF', accept: '.pdf', many: true, fields: [] },
    extract: { group: 'PDF', label: 'Extraire des pages', accept: '.pdf', many: false, fields: ['pages'] },
    rotate: { group: 'PDF', label: 'Pivoter les pages', accept: '.pdf', many: false, fields: ['angle', 'pagesOpt'] },
    watermark: { group: 'PDF', label: 'Ajouter un filigrane', accept: '.pdf', many: false, fields: ['text'] },
    numbers: { group: 'PDF', label: 'Numéroter les pages', accept: '.pdf', many: false, fields: [] },
    images: { group: 'PDF', label: 'Images vers PDF (JPG, PNG)', accept: '.jpg,.jpeg,.png', many: true, fields: [] },
  };
  const SUFFIX = { merge: 'fusion', extract: 'extrait', rotate: 'pivote', watermark: 'filigrane', numbers: 'numerote', images: 'images' };
  const FORMATS = [
    ['docx', 'Word (.docx)'], ['odt', 'OpenDocument (.odt)'], ['md', 'Markdown (.md)'],
    ['txt', 'Texte (.txt)'], ['html', 'Page web (.html)'], ['pdf', 'PDF (texte, mise en page simple)'],
  ];
  const FIELD = {
    to: `<label class="field"><span>Format de sortie</span><select id="tl-to">${FORMATS.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></label>`,
    pages: '<label class="field"><span>Pages à extraire (ex. 1-3, 5, 8-)</span><input id="tl-pages" autocomplete="off"></label>',
    pagesOpt: '<label class="field"><span>Pages (vide = toutes)</span><input id="tl-pages" autocomplete="off" placeholder="Toutes les pages"></label>',
    angle: '<label class="field"><span>Rotation</span><select id="tl-angle"><option value="90">90° vers la droite</option><option value="180">180°</option><option value="270">90° vers la gauche</option></select></label>',
    text: '<label class="field"><span>Texte du filigrane</span><input id="tl-text" value="CONFIDENTIEL" maxlength="60" autocomplete="off"></label>',
  };

  const groups = {};
  for (const [k, t] of Object.entries(TOOLS)) (groups[t.group] ||= []).push(`<option value="${k}">${t.label}</option>`);
  const options = Object.entries(groups).map(([g, o]) => `<optgroup label="${g}">${o.join('')}</optgroup>`).join('');

  const dlg = document.createElement('dialog');
  dlg.id = 'tools-dlg';
  dlg.className = 'dlg';
  dlg.innerHTML = `
    <div class="dlg-body">
      <button type="button" class="icon-btn dlg-x" data-close aria-label="Fermer">${ico('x')}</button>
      <h2 class="with-ic">${ico('tool')}Outils PDF et conversions</h2>
      <p>Lis, convertis et transforme tes fichiers. Le traitement se fait sur ton serveur et rien n’est conservé.</p>
      <label class="field"><span>Outil</span><select id="tl-tool">${options}</select></label>
      <label class="field"><span>Fichier(s)</span><input id="tl-file" type="file"></label>
      <div id="tl-opts"></div>
      <p class="tl-msg" id="tl-msg" role="status"></p>
      <div class="dlg-actions">
        <button type="button" class="btn" data-close>Fermer</button>
        <button type="button" class="btn primary" id="tl-run">Lancer</button>
      </div>
    </div>`;
  document.body.append(dlg);

  const q = (s) => dlg.querySelector(s);
  const toolSel = q('#tl-tool');
  const fileIn = q('#tl-file');
  const opts = q('#tl-opts');
  const msg = q('#tl-msg');
  const runBtn = q('#tl-run');

  function say(text, kind = '') {
    msg.textContent = text;
    msg.className = `tl-msg ${kind}`;
  }

  function renderTool() {
    const t = TOOLS[toolSel.value];
    fileIn.accept = t.accept;
    fileIn.multiple = t.many;
    fileIn.value = '';
    opts.innerHTML = t.fields.map((f) => FIELD[f]).join('');
    say('');
  }

  const readB64 = (f) => new Promise((ok, ko) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).split(',')[1]);
    r.onerror = () => ko(new Error('lecture du fichier impossible'));
    r.readAsDataURL(f);
  });

  async function call(url, body) {
    const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || 'échec du traitement');
    return r.blob();
  }

  function download(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = Object.assign(document.createElement('a'), { href: url, download: name });
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  // Le fichier converti est ouvert dans l'éditeur par le sélecteur de fichiers existant (app.js)
  function openInEditor(file) {
    const input = $('#file');
    const dt = new DataTransfer();
    dt.items.add(file);
    input.files = dt.files;
    input.dispatchEvent(new Event('change'));
  }

  async function start() {
    const key = toolSel.value;
    const t = TOOLS[key];
    const files = [...fileIn.files];
    if (!files.length) return say('Choisis un fichier.', 'err');

    if (key === 'preview') {
      // Aperçu local : le navigateur affiche le PDF avec son propre lecteur
      const url = URL.createObjectURL(files[0]);
      window.open(url, '_blank', 'noopener');
      setTimeout(() => URL.revokeObjectURL(url), 60000);
      return;
    }

    const base = files[0].name.replace(/\.[^.]+$/, '');
    runBtn.disabled = true;
    say('Traitement en cours…', 'busy');
    try {
      const list = await Promise.all((t.many ? files : files.slice(0, 1)).map(async (f) => ({ name: f.name, data: await readB64(f) })));

      if (key === 'open') {
        const blob = await call('/api/tools/convert', { name: files[0].name, data: list[0].data, to: 'html' });
        dlg.close();
        openInEditor(new File([blob], `${base}.html`, { type: 'text/html' }));
        return;
      }
      if (key === 'convert') {
        const to = q('#tl-to').value;
        download(await call('/api/tools/convert', { name: files[0].name, data: list[0].data, to }), `${base}.${to}`);
      } else {
        if (key === 'merge' && list.length < 2) throw new Error('choisis au moins deux PDF.');
        const body = {
          op: key,
          files: list,
          pages: q('#tl-pages')?.value || '',
          angle: q('#tl-angle')?.value,
          text: q('#tl-text')?.value || '',
        };
        download(await call('/api/tools/pdf', body), `${base}-${SUFFIX[key]}.pdf`);
      }
      say('Terminé, le fichier est téléchargé.', 'ok');
    } catch (err) {
      say(`Erreur : ${err.message}`, 'err');
    } finally {
      runBtn.disabled = false;
    }
  }

  const openTools = () => {
    renderTool();
    dlg.showModal();
  };

  toolSel.addEventListener('change', renderTool);
  runBtn.addEventListener('click', start);
  dlg.addEventListener('click', (e) => { if (e.target === dlg) dlg.close(); });

  $('#open').insertAdjacentHTML('beforebegin',
    `<button type="button" class="btn" id="tools-btn" aria-label="Outils PDF et conversions" data-tip="Outils PDF et conversions">${ico('tool')}<span class="lbl">Outils</span></button>`);
  $('#tools-btn').addEventListener('click', openTools);

  $('.cards').insertAdjacentHTML('beforeend',
    `<button type="button" class="card" id="card-tools"><span class="card-ic tools">${ico('tool', 'lg')}</span><span class="card-t">Outils PDF</span><span class="card-s">Ouvre et convertis tes PDF et PowerPoint, fusionne, extrais, pivote ou filigrane tes pages.</span>${ico('arrow', 'card-go')}</button>`);
  $('#card-tools').addEventListener('click', openTools);

  renderTool();
})();
