/* taskpane.js – panel „Atelier DEK – Podpisy“ v0.4. Data z xlsx + skeny + vzor podpisu ve složce na síti. */
(() => {
  const $ = id => document.getElementById(id);
  const LS = { get: (k, d) => { try { return localStorage.getItem(k) ?? d; } catch (e) { return d; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) { } } };
  const SOUBOR_XLSX = 'podpisy_technici.xlsx';
  const KONTROLA_MS = 5 * 60 * 1000, STARE_MS = 24 * 3600 * 1000;
  let ds = null, vybrany = null, dialog = null, oblibene = [], aktivni = -1, kontrolaBezi = false, posledniKontrola = 0;

  const hlaska = (t, chyba) => { const h = $('hlaska'); h.textContent = t || ''; h.className = chyba ? 'chyba' : 'ok'; };
  const kdy = ts => new Date(ts).toLocaleString('cs-CZ');
  const bezD = s => PD.norm ? String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase() : String(s).toLowerCase();
  const mesto = t => `${(t.predlozka || 'V').toLowerCase()} ${t.mesto || ''}`.trim();

  /* ---------- oblíbené (lokálně v panelu, podle klíče) ---------- */
  const nactiOblibene = () => { try { oblibene = JSON.parse(LS.get('pd_oblibene', '[]')) || []; } catch (e) { oblibene = []; } };
  const ulozOblibene = () => LS.set('pd_oblibene', JSON.stringify(oblibene));
  function prepniOblibeny(klic) {
    oblibene = oblibene.includes(klic) ? oblibene.filter(k => k !== klic) : [...oblibene, klic];
    ulozOblibene(); vykresliOblibene(); if (!$('seznam').hidden) vykresliSeznam();
  }
  const technik = klic => ds && ds.technici.find(t => t.klic === klic && t.aktivni);

  function vykresliOblibene() {
    const ul = $('oblibene'); ul.innerHTML = '';
    const lide = oblibene.map(technik).filter(Boolean);
    $('oblibene-prazdne').hidden = lide.length > 0;
    for (const t of lide) {
      const li = document.createElement('li'); li.tabIndex = 0;
      if (vybrany && vybrany.klic === t.klic) li.classList.add('vybrano');
      li.innerHTML = `<span class="jm">${PD.esc(t.jmeno)}</span><small>${PD.esc(mesto(t))}</small><button class="hv on" title="Odebrat z oblíbených" aria-label="Odebrat z oblíbených">★</button>`;
      li.onclick = e => { if (e.target.closest('.hv')) return; vyber(t); };
      li.onkeydown = e => { if (e.key === 'Enter') vyber(t); };
      li.querySelector('.hv').onclick = () => prepniOblibeny(t.klic);
      ul.appendChild(li);
    }
  }

  /* ---------- rozbalovací výběr ---------- */
  function filtrovane() {
    const q = bezD($('hledat').value.trim());
    const slova = q.split(/\s+/).filter(Boolean);
    return ds ? ds.technici.filter(t => t.aktivni)
      .filter(t => !slova.length || slova.every(w => bezD(t.jmeno + ' ' + t.klic + ' ' + t.mesto).includes(w)))
      .sort((a, b) => (a.prijmeni || a.klic).localeCompare(b.prijmeni || b.klic, 'cs') || a.jmeno.localeCompare(b.jmeno, 'cs')) : [];
  }
  function vykresliSeznam() {
    const ul = $('seznam'); ul.innerHTML = ''; aktivni = -1;
    if (!ds) { ul.innerHTML = '<li class="nic">Data ještě nejsou načtená</li>'; return; }
    const lide = filtrovane();
    if (!lide.length) { ul.innerHTML = '<li class="nic">Nic nenalezeno</li>'; return; }
    for (const t of lide) {
      const li = document.createElement('li'); li.setAttribute('role', 'option'); li.dataset.klic = t.klic;
      const fav = oblibene.includes(t.klic);
      li.innerHTML = `<button class="hv${fav ? ' on' : ''}" tabindex="-1" title="${fav ? 'Odebrat z oblíbených' : 'Přidat do oblíbených'}" aria-label="${fav ? 'Odebrat z oblíbených' : 'Přidat do oblíbených'}">${fav ? '★' : '☆'}</button>` +
        `<span class="jm">${PD.esc(t.jmeno)}</span><small>${PD.esc(mesto(t))}</small>`;
      li.onmousedown = e => e.preventDefault();               // input neztratí fokus
      li.onclick = e => { if (e.target.closest('.hv')) { prepniOblibeny(t.klic); return; } vyber(t); zavri(); };
      ul.appendChild(li);
    }
  }
  const otevri = () => { if (!$('seznam').hidden) return; $('seznam').hidden = false; $('hledat').setAttribute('aria-expanded', 'true'); vykresliSeznam(); };
  const zavri = () => { $('seznam').hidden = true; $('hledat').setAttribute('aria-expanded', 'false'); };
  function pohyb(d) {
    const li = [...$('seznam').querySelectorAll('li[data-klic]')]; if (!li.length) return;
    aktivni = (aktivni + d + li.length) % li.length;
    li.forEach((x, i) => x.classList.toggle('akt', i === aktivni)); li[aktivni].scrollIntoView({ block: 'nearest' });
  }

  function vyber(t) {
    vybrany = t; hlaska('');
    $('hledat').value = t.jmeno; vykresliOblibene();
    $('nahled').innerHTML = PD.nahledHtml(ds, t); $('nahled-box').hidden = false;
  }

  async function vloz() {
    if (!vybrany) return;
    const btn = $('vlozit'); btn.disabled = true; hlaska('Vkládám…');
    try {
      const { ooxml, neznama } = await PD.sestavOoxml(ds, vybrany);
      await Word.run(async ctx => { ctx.document.getSelection().insertOoxml(ooxml, 'Replace'); await ctx.sync(); });
      hlaska('Podpis vložen: ' + vybrany.jmeno + (neznama.length ? ` (ve vzoru jsou neznámé zástupné texty: ${neznama.join(', ')})` : ''), !!neznama.length);
    } catch (e) { hlaska('Vložení se nepodařilo: ' + (e.message || e), true); console.error(e); }
    finally { btn.disabled = false; }
  }

  /* ---------- zobrazení dat ---------- */
  function ukazData(d) {
    ds = d;
    const v = d.varovani || [];
    $('varovani-box').hidden = !v.length; $('varovani-souhrn').textContent = `Upozornění k datům (${v.length})`;
    $('varovani').innerHTML = v.map(x => `<li>${PD.esc(x)}</li>`).join('');
    const k = d.nastaveni || {};
    const email = k[PD.norm('KontaktEmail')], jm = k[PD.norm('KontaktJmeno')];
    const kb = $('kontakt');
    if (email || jm) {
      kb.hidden = false;
      kb.innerHTML = `Nesrovnalosti v údajích nebo požadavek na změnu podpisu: ${jm ? PD.esc(jm) + ', ' : ''}${email ? `<a href="mailto:${PD.esc(email)}">${PD.esc(email)}</a>` : ''}`;
    } else kb.hidden = true;
    $('aktualizace').hidden = true;
    if (vybrany) vybrany = technik(vybrany.klic) || null;
    vykresliOblibene(); vykresliSeznam();
    if (vybrany) vyber(vybrany); else $('nahled-box').hidden = true;
    stareHint();
  }
  function stareHint() {
    if (!ds) return;
    const stare = Date.now() - new Date(ds.ts).getTime() > STARE_MS;
    if (stare && !/starší než/.test($('stav').textContent)) $('stav').textContent += ' Data jsou starší než 24 hodin – doporučujeme aktualizovat.';
  }
  const stav = t => { $('stav').textContent = t; };

  async function zeSlozky(h, prev) { return PD.nactiDataset(PD.slozkaReader(h), prev, SOUBOR_XLSX); }

  async function nactiData(zGestem) {
    stav('Načítám data…');
    let novy = null;
    const cache = await PD.kvGet('dataset').catch(() => null);
    const h = await PD.kvGet('handle').catch(() => null);
    try {
      if (!h) {
        stav(cache ? `Zobrazena poslední načtená data z ${kdy(cache.ts)}. Pro aktuální data použijte „Načíst / aktualizovat data“.` : 'Data ještě nejsou načtená – klikněte na „Načíst / aktualizovat data“.');
      } else {
        let p = 'prompt'; try { p = await h.queryPermission({ mode: 'read' }); } catch (e) { }
        if (p !== 'granted' && zGestem) { try { p = await h.requestPermission({ mode: 'read' }); } catch (e) { } }
        if (p === 'granted') {
          try { novy = await zeSlozky(h, cache && cache.zdroj === 'slozka' ? cache : null); await PD.kvSet('dataset', novy); stav(`Aktualizováno ${kdy(novy.ts)} · techniků: ${novy.technici.filter(t => t.aktivni).length}`); posledniKontrola = Date.now(); }
          catch (e) { stav('Složku se nepodařilo přečíst (' + e.message + ').' + (cache ? ` Používám poslední data z ${kdy(cache.ts)}.` : '')); }
        } else stav('Pro aktualizaci je potřeba potvrdit přístup ke složce – klikněte na „Načíst / aktualizovat data“.' + (cache ? ` Zatím jsou zobrazena data z ${kdy(cache.ts)}.` : ''));
      }
    } catch (e) { stav('Data se nepodařilo načíst: ' + e.message); }
    const d = novy || cache; if (d) ukazData(d); else { vykresliSeznam(); vykresliOblibene(); }
  }

  /* ---------- upozornění na změnu dat na síti ---------- */
  async function zkontrolujZmenu(vynutit) {
    if (kontrolaBezi || !ds || !ds.sig) return;
    if (!vynutit && Date.now() - posledniKontrola < 60000) return;
    kontrolaBezi = true;
    try {
      const h = await PD.kvGet('handle').catch(() => null); if (!h) return;
      if ((await h.queryPermission({ mode: 'read' })) !== 'granted') return;
      const sig = await PD.podpisSlozky(PD.slozkaReader(h), ds.soubor, ds.vzorNazev);
      posledniKontrola = Date.now();
      if (sig !== ds.sig) $('aktualizace').hidden = false;
    } catch (e) { /* složka nedostupná – žádné upozornění */ } finally { kontrolaBezi = false; }
  }

  async function nacistTlacitko() {
    const h = await PD.kvGet('handle').catch(() => null);
    if (h) { try { if ((await h.requestPermission({ mode: 'read' })) === 'granted') return nactiData(true); } catch (e) { } }
    otevriDialog();
  }

  function otevriDialog() {
    const url = new URL('dialog.html', location.href).href;
    Office.context.ui.displayDialogAsync(url, { height: 24, width: 34, displayInIframe: false }, res => {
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
            const novy = JSON.parse(casti.join('')); await PD.kvSet('dataset', novy);
            stav(`Aktualizováno ${kdy(novy.ts)} · techniků: ${novy.technici.filter(t => t.aktivni).length}`); ukazData(novy);
          } catch (e) { stav('Převzetí dat z dialogu selhalo: ' + e.message); }
        }
      });
    });
  }

  function init() {
    PD.pouzijTema(); nactiOblibene();
    const inp = $('hledat');
    inp.oninput = () => { otevri(); vykresliSeznam(); };
    inp.onfocus = () => inp.select();
    inp.onclick = otevri;
    inp.onkeydown = e => {
      if (e.key === 'ArrowDown') { e.preventDefault(); otevri(); pohyb(1); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); otevri(); pohyb(-1); }
      else if (e.key === 'Enter') { const li = $('seznam').querySelectorAll('li[data-klic]'); const i = aktivni >= 0 ? aktivni : (li.length === 1 ? 0 : -1); if (i >= 0) { e.preventDefault(); vyber(technik(li[i].dataset.klic)); zavri(); } }
      else if (e.key === 'Escape') zavri();
    };
    $('sipka').onclick = () => { if ($('seznam').hidden) { $('hledat').value = ''; otevri(); $('hledat').focus(); } else zavri(); };
    document.addEventListener('mousedown', e => { if (!e.target.closest('#combo')) { zavri(); if (vybrany) inp.value = vybrany.jmeno; } });
    $('vlozit').onclick = vloz;
    $('nacist').onclick = nacistTlacitko;
    $('aktualizace-btn').onclick = () => nactiData(true);
    window.addEventListener('focus', () => zkontrolujZmenu(false));
    document.addEventListener('visibilitychange', () => { if (!document.hidden) zkontrolujZmenu(false); });
    setInterval(() => zkontrolujZmenu(false), KONTROLA_MS);
    nactiData(false).then(() => zkontrolujZmenu(true));
  }
  Office.onReady(() => init());
  window.__pd = { nactiData, zkontrolujZmenu };
})();
