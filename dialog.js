/* dialog.js – výběr / načtení složky (File System Access API). v0.4.2
   Načtená data se do panelu posílají ZPRÁVAMI (messageParent po částech), protože v Wordu na webu panel (iframe)
   a dialog (samostatné okno) nemusí sdílet úložiště prohlížeče. Složka se čte jen zde, nic se neposílá na web. */
(() => {
  const $ = id => document.getElementById(id);
  const zprava = (t, typ) => { const z = $('zprava'); z.hidden = !t; z.textContent = t || ''; z.className = 'zprava ' + (typ || ''); };
  const rodic = m => { try { Office.context.ui.messageParent(typeof m === 'string' ? m : JSON.stringify(m)); } catch (e) { console.log('messageParent:', m); } };
  let handle = null;

  async function nacti(h) {
    zprava('Čtu složku…');
    const ds = await PD.nactiDataset(PD.slozkaReader(h), null, 'podpisy_technici.xlsx', (i, n) => zprava(`Načítám podpisy ${i}/${n}…`));
    try { await PD.kvSet('handle', h); await PD.kvSet('dataset', ds); } catch (e) { /* úložiště dialogu je jen bonus */ }
    const txt = JSON.stringify(ds), CHUNK = 20000, n = Math.ceil(txt.length / CHUNK);
    zprava(`Předávám data panelu (${Math.round(txt.length / 1024)} kB)…`);
    for (let i = 0; i < n; i++) rodic({ t: 'dil', i, n, d: txt.slice(i * CHUNK, (i + 1) * CHUNK) });
    rodic({ t: 'konec', n });
    zprava(`Hotovo – načteno ${ds.technici.length} řádků.` + (ds.varovani.length ? ` Upozornění: ${ds.varovani.length}.` : ''), 'ok');
  }
  async function vyber() {
    try { handle = await showDirectoryPicker({ id: 'podpisy-dek', mode: 'read' }); await nacti(handle); }
    catch (e) { if (e.name !== 'AbortError') zprava('Nepodařilo se: ' + e.message, 'chyba'); }
  }
  async function pouzit() {
    try {
      const p = await handle.requestPermission({ mode: 'read' });
      if (p !== 'granted') { zprava('Přístup nebyl povolen.', 'chyba'); return; }
      await nacti(handle);
    } catch (e) { zprava('Nepodařilo se: ' + e.message, 'chyba'); }
  }
  // Prohlížeč neprozradí celou cestu ke složce, jen její název. Celou cestu proto bereme z listu „Nastaveni“
  // (klíč CestaSlozky) z naposledy načtených dat; když tam není, zobrazí se aspoň název složky.
  async function cesta(h) {
    try { const ds = await PD.kvGet('dataset'); const c = ds && ds.nastaveni && ds.nastaveni[PD.norm('CestaSlozky')]; if (c) return c; } catch (e) { /* jen zobrazení */ }
    return h.name;
  }
  async function init() {
    PD.pouzijTema();
    $('b-zavrit').onclick = () => rodic({ t: 'zavreno' });
    if (!window.showDirectoryPicker) { zprava('Toto okno nepodporuje výběr složky (File System Access API).', 'chyba'); $('b-vybrat').disabled = true; return; }
    $('b-vybrat').onclick = vyber;
    try { handle = await PD.kvGet('handle'); } catch (e) { handle = null; }
    if (handle) { $('b-pouzit').hidden = false; $('b-pouzit').onclick = pouzit; $('info').textContent = 'Zapamatovaná složka: ' + await cesta(handle); }
  }
  Office.onReady(() => init());
})();
