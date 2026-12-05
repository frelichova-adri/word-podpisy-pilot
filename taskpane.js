/* taskpane.js – panel „Podpisy“ v0.3: data z Excelu + skenů ve složce, načtení při každém spuštění panelu. PILOT. */
(() => {
  const $ = id => document.getElementById(id);
  const LS = { get: (k, d) => { try { return localStorage.getItem(k) ?? d; } catch (e) { return d; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) { } } };
  const SOUBOR_XLSX = 'technici.xlsx';   // preferovaný název; jinak se vezme jediný .xlsx ve složce
  let ds = null, vybrany = null, dialog = null;

  const hlaska = (t, chyba) => { const h = $('hlaska'); h.textContent = t || ''; h.className = chyba ? 'chyba' : 'ok'; };
  const stav = t => { $('stav').textContent = t; };
  const varovani = v => { $('varovani').innerHTML = (v || []).map(x => `<li>${PD.esc(x)}</li>`).join(''); };
  const kdy = ts => new Date(ts).toLocaleString('cs-CZ');

  async function zeSlozky(h, prev) { return PD.nactiDataset(PD.slozkaReader(h), prev, SOUBOR_XLSX); }

  async function nactiData(zGestem) {
    varovani([]); stav('Načítám data…');
    let novy = null;
    const cache = await PD.kvGet('dataset').catch(() => null);
    const h = await PD.kvGet('handle').catch(() => null);
    $('nacist').textContent = 'Načíst ze složky…';
    try {
      if (!h) {
        ds = cache || null;
        stav(cache ? `Zobrazena poslední kopie z ${kdy(cache.ts)}. Aktuální data: „Načíst ze složky…“.` : 'Data ještě nejsou načtená – klikněte na „Načíst ze složky…“.');
      } else {
        let p = 'prompt'; try { p = await h.queryPermission({ mode: 'read' }); } catch (e) { }
        if (p !== 'granted' && zGestem) { try { p = await h.requestPermission({ mode: 'read' }); } catch (e) { } }
        if (p === 'granted') {
          try { novy = await zeSlozky(h, cache && cache.zdroj === 'slozka' ? cache : null); await PD.kvSet('dataset', novy); stav(`Zdroj: složka „${h.name}“ · načteno ${kdy(novy.ts)}`); }
          catch (e) { ds = cache; stav('Složku se nepodařilo přečíst (' + e.message + ').' + (cache ? ` Používám poslední kopii z ${kdy(cache.ts)}.` : '')); }
        } else {
          ds = cache;
          stav('Prohlížeč chce znovu potvrdit přístup ke složce – klikněte na „Načíst ze složky…“.' + (cache ? ` Zatím je zobrazena poslední kopie z ${kdy(cache.ts)}.` : ''));
        }
      }
    } catch (e) { stav('Data se nepodařilo načíst: ' + e.message); }
    if (novy) { ds = novy; varovani(novy.varovani); } else if (ds) varovani(ds.varovani);
    if (vybrany && ds) vybrany = (ds.technici.find(t => t.klic === vybrany.klic)) || null;
    vykresliSeznam(); if (vybrany) vyber(vybrany); else $('nahled-box').hidden = true;
  }

  // tlačítko: nejdřív zkusit přímo (stav z panelu), jinak dialog
  async function nacistTlacitko() {
    const h = await PD.kvGet('handle').catch(() => null);
    if (h) { try { if ((await h.requestPermission({ mode: 'read' })) === 'granted') return nactiData(true); } catch (e) { } }
    otevriDialog();
  }

  function vykresliSeznam() {
    const ul = $('seznam'); ul.innerHTML = '';
    if (!ds) { ul.innerHTML = '<li class="nic">Žádná data</li>'; return; }
    const q = PD.kliceZJmena($('hledat').value || '').toLowerCase(), qText = ($('hledat').value || '').toLowerCase();
    const seznam = ds.technici.filter(t => t.aktivni)
      .filter(t => !qText || t.jmeno.toLowerCase().includes(qText) || (q && t.klic.toLowerCase().includes(q)))
      .sort((a, b) => a.klic.localeCompare(b.klic, 'cs'));
    if (!seznam.length) { ul.innerHTML = '<li class="nic">Nic nenalezeno</li>'; return; }
    for (const t of seznam) {
      const li = document.createElement('li'); li.tabIndex = 0; li.setAttribute('role', 'option');
      li.innerHTML = `<span>${PD.esc(t.jmeno)}</span><small>${PD.esc(t.klic)}</small>`;
      if (vybrany && vybrany.klic === t.klic) li.classList.add('vybrano');
      li.onclick = () => vyber(t); li.onkeydown = e => { if (e.key === 'Enter') vyber(t); };
      ul.appendChild(li);
    }
  }

  function vyber(t) {
    vybrany = t; hlaska(''); vykresliSeznam();
    $('nahled').innerHTML = PD.nahledHtml(ds, t); $('nahled-box').hidden = false;
  }

  async function vloz() {
    if (!vybrany) return;
    const btn = $('vlozit'); btn.disabled = true; hlaska('Vkládám…');
    try {
      const ooxml = await PD.sestavOoxml(ds, vybrany);
      await Word.run(async ctx => { ctx.document.getSelection().insertOoxml(ooxml, 'Replace'); await ctx.sync(); });
      hlaska('Podpis vložen: ' + vybrany.jmeno);
    } catch (e) { hlaska('Vložení se nepodařilo: ' + (e.message || e), true); console.error(e); }
    finally { btn.disabled = false; }
  }

  function otevriDialog() {
    const url = new URL('dialog.html', location.href).href;
    Office.context.ui.displayDialogAsync(url, { height: 40, width: 35, displayInIframe: false }, res => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) { hlaska('Dialog se nepodařilo otevřít: ' + res.error.message, true); return; }
      dialog = res.value; let casti = [];
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, async a => {
        let m; try { m = JSON.parse(a.message); } catch (e) { return; }
        if (m.t === 'dil') casti[m.i] = m.d;
        else if (m.t === 'zavreno') { try { dialog.close(); } catch (e) { } }
        else if (m.t === 'konec') {
          try { dialog.close(); } catch (e) { }
          try {
            if (casti.length !== m.n || casti.some(x => x === undefined)) throw new Error('data z dialogu dorazila neúplná');
            const novy = JSON.parse(casti.join('')); await PD.kvSet('dataset', novy); ds = novy;
            stav(`Zdroj: složka „${novy.zdroj === 'slozka' ? 'vybraná v dialogu' : ''}“ · načteno ${kdy(novy.ts)}`); varovani(novy.varovani);
            vykresliSeznam();
          } catch (e) { stav('Převzetí dat z dialogu selhalo: ' + e.message); }
        }
      });
    });
  }

  function init() {
    PD.pouzijTema();
    try { Office.context.officeTheme && Office.context.document.addHandlerAsync && 0; } catch (e) { }
    $('hledat').oninput = vykresliSeznam;
    $('vlozit').onclick = vloz;
    $('nacist').onclick = nacistTlacitko;
    nactiData(false);
  }
  Office.onReady(() => init());
  window.__pd = { nactiData };
})();
