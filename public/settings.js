/* Calame · fenêtre des préférences : apparence, réglages par défaut des documents et des lecteurs.
 * Chaque réglage est appliqué tout de suite et mémorisé dans ce navigateur (voir app.js). */
Calame.use((api) => {
  'use strict';
  const { $, $$ } = api;
  const dlg = $('#prefs');

  // Coche le bon bouton d'un groupe exclusif (thème, accent, mise en page, fond)
  const markGroup = (sel, value, attr = 'aria-checked') => {
    $$(`${sel} [role="radio"]`).forEach((b) => b.setAttribute(attr, String(b.dataset.v === String(value))));
  };

  function sync() {
    const p = api.prefs.all();
    markGroup('#pf-theme', p.theme);
    markGroup('#pf-accent', p.accent);
    markGroup('#pf-layout', p.pdfLayout);
    markGroup('#pf-look', p.pdfLook);
    $('#pf-motion').checked = !!p.reduceMotion;
    $('#pf-confirm').checked = !!p.confirmClose;
    $('#pf-remember').checked = !!p.pdfRemember;
    $('#pf-notes').checked = !!p.slideNotes;
    $('#pf-doc-fmt').value = p.docFormat;
    $('#pf-sheet-fmt').value = p.sheetFormat;
    $('#pf-rate').value = String(p.speechRate);
  }

  // Groupes à choix unique : chaque bouton met à jour un réglage
  const bindGroup = (sel, key, cast = (v) => v) => {
    $$(`${sel} [role="radio"]`).forEach((b) => b.addEventListener('click', () => {
      api.prefs.set(key, cast(b.dataset.v));
      sync();
    }));
  };
  bindGroup('#pf-theme', 'theme');
  bindGroup('#pf-accent', 'accent');
  bindGroup('#pf-layout', 'pdfLayout');
  bindGroup('#pf-look', 'pdfLook');

  // Interrupteurs
  const bindSwitch = (id, key) => $(id).addEventListener('change', (e) => {
    api.prefs.set(key, e.target.checked);
    sync();
  });
  bindSwitch('#pf-motion', 'reduceMotion');
  bindSwitch('#pf-confirm', 'confirmClose');
  bindSwitch('#pf-remember', 'pdfRemember');
  bindSwitch('#pf-notes', 'slideNotes');

  // Listes
  $('#pf-doc-fmt').addEventListener('change', (e) => api.prefs.set('docFormat', e.target.value));
  $('#pf-sheet-fmt').addEventListener('change', (e) => api.prefs.set('sheetFormat', e.target.value));
  $('#pf-rate').addEventListener('change', (e) => api.prefs.set('speechRate', Number(e.target.value)));

  $('#pf-reset').addEventListener('click', () => {
    if (!confirm('Revenir aux réglages d’origine ? Les préférences enregistrées seront effacées.')) return;
    api.prefs.reset();
    sync();
    api.toast('Préférences réinitialisées.');
  });

  // Les préférences peuvent changer ailleurs (ex. mise en page du lecteur) : on rafraîchit la fenêtre si elle est ouverte
  api.on('pref', () => { if (dlg.open) sync(); });

  api.openPrefs = () => {
    sync();
    dlg.showModal();
  };
});
