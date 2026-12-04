/* dialog.js – jednorázový výběr složky (File System Access API). Další načítání řeší panel. PILOT v0.3. */
(() => {
  const $ = id => document.getElementById(id);
  const zprava = (t, typ) => { const z = $('zprava'); z.hidden = !t; z.textContent = t || ''; z.className = 'zprava ' + (typ || ''); };
  const rodic = m => { try { Office.context.ui.messageParent(m); } catch (e) { console.log('messageParent:', m); } };
  async function vyber() {
    try {
      const h = await showDirectoryPicker({ id: 'podpisy-dek', mode: 'read' });
      zprava('Kontroluji složku…');
      const ds = await PD.nactiDataset(PD.slozkaReader(h), null, 'technici.xlsx');   // ověření, že je složka v pořádku
      await PD.kvSet('handle', h); await PD.kvSet('dataset', ds);
      zprava(`Hotovo – načteno ${ds.technici.length} řádků.` + (ds.varovani.length ? ` Upozornění: ${ds.varovani.length} (zobrazí se v panelu).` : ''), 'ok');
      setTimeout(() => rodic('hotovo'), 800);
    } catch (e) { if (e.name !== 'AbortError') zprava('Nepodařilo se: ' + e.message, 'chyba'); }
  }
  function init() {
    PD.pouzijTema();
    $('b-zavrit').onclick = () => rodic('zavreno');
    if (!window.showDirectoryPicker) { zprava('Toto okno nepodporuje výběr složky. ', 'chyba'); $('b-vybrat').disabled = true; return; }
    $('b-vybrat').onclick = vyber;
  }
  Office.onReady(() => init());
})();
