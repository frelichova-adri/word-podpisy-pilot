/* dialog.js – synchronizace dat ze složky (L:) a správa podpisů. PILOT.
   Režimy: ?m=sync (jen čtení, pro všechny) a ?m=admin (čtení + zápis, pro správce).
   Dialog se používá proto, že výběr složky (File System Access API) bývá v panelu blokovaný. */
(() => {
  const $ = id => document.getElementById(id);
  const rezim = new URLSearchParams(location.search).get('m') === 'admin' ? 'admin' : 'sync';
  const mod = rezim === 'admin' ? 'readwrite' : 'read';
  let handle = null, ds = null, idx = -1, zmenene = new Set(), nesmazat = false, upraveno = false;

  const zprava = (t, typ) => { const z = $('zprava'); z.hidden = !t; z.textContent = t || ''; z.className = 'zprava ' + (typ || ''); };
  const poslatRodici = m => { try { Office.context.ui.messageParent(m); } catch (e) { console.log('messageParent:', m); } };
  const stav = () => { $('zmeny').textContent = upraveno ? 'Neuložené změny!' : ''; };

  /* ---------- připojení složky ---------- */
  async function zacni() {
    $('nadpis').textContent = rezim === 'admin' ? 'Správa podpisů' : 'Aktualizace podpisů ze složky';
    $('b-zavrit').onclick = () => poslatRodici('zavreno');
    $('b-vybrat').onclick = vyberSlozku;
    $('b-povolit').onclick = povolPristup;
    $('b-vytvorit').onclick = vytvorZWebu;
    if (!window.showDirectoryPicker) { zprava('Tento prohlížeč/okno nepodporuje výběr složky (File System Access API). Použijte zdroj „Web“.', 'chyba'); return; }
    try { handle = await PD.kvGet('handle'); } catch (e) { handle = null; }
    if (handle) {
      $('slozka-info').textContent = 'Zapamatovaná složka: ' + handle.name;
      const p = await handle.queryPermission({ mode: mod });
      if (p === 'granted') return nactiSlozku();
      $('b-povolit').hidden = false;
    } else {
      $('slozka-info').textContent = 'Vyberte složku, ve které leží podpisy.json a podsložka obrazky (např. L:\\…\\Podpisy).';
    }
  }
  async function vyberSlozku() {
    try {
      handle = await showDirectoryPicker({ id: 'podpisy-dek', mode: mod });
      await PD.kvSet('handle', handle);
      $('b-povolit').hidden = true;
      $('slozka-info').textContent = 'Složka: ' + handle.name;
      await nactiSlozku();
    } catch (e) { if (e.name !== 'AbortError') zprava('Výběr složky se nepodařil: ' + e.message, 'chyba'); }
  }
  async function povolPristup() {
    try {
      const p = await handle.requestPermission({ mode: mod });
      if (p === 'granted') { $('b-povolit').hidden = true; await nactiSlozku(); } else zprava('Přístup nebyl povolen.', 'chyba');
    } catch (e) { zprava('Povolení se nepodařilo: ' + e.message, 'chyba'); }
  }
  async function nactiSlozku() {
    zprava('Načítám data ze složky…');
    try {
      ds = await PD.nactiZeSlozky(handle);
    } catch (e) {
      if (e.name === 'NotFoundError') {
        if (rezim === 'admin') { zprava('', ''); $('vytvorit').hidden = false; return; }
        zprava('Ve složce chybí podpisy.json. Obraťte se na správce podpisů.', 'chyba'); return;
      }
      zprava('Čtení složky selhalo: ' + e.message, 'chyba'); return;
    }
    await PD.kvSet('dataset', ds);
    zprava(`Hotovo – načteno ${ds.json.technici.length} techniků (verze dat ${ds.json.verze ?? '?'}).`, 'ok');
    if (rezim === 'sync') { setTimeout(() => poslatRodici('hotovo'), 900); return; }
    ukazEditor();
  }
  async function vytvorZWebu() {
    try {
      const base = new URL('.', location.href).href;
      const w = await PD.nactiZWebu(base);
      const cesty = new Set([w.json.logo, ...w.json.technici.map(t => t.podpis)].filter(Boolean));
      for (const c of cesty) { const u = await PD.obrazek(w, c); if (u) { w.images[c] = u; zmenene.add(c); } }
      ds = { json: w.json, images: w.images, zdroj: 'slozka', ts: new Date().toISOString() };
      $('vytvorit').hidden = true; upraveno = true;
      zprava('Testovací data načtena z webu. Klikněte na „Uložit vše do složky“.', 'ok');
      ukazEditor();
    } catch (e) { zprava('Nepodařilo se načíst data z webu: ' + e.message, 'chyba'); }
  }

  /* ---------- editor ---------- */
  function ukazEditor() {
    $('editor').hidden = false;
    $('g-firma').value = ds.json.firma || '';
    ukazLogo(); vykresliTab(); stav();
    $('g-firma').oninput = () => { ds.json.firma = $('g-firma').value; upraveno = true; stav(); };
    $('g-logo').onchange = async e => { const f = e.target.files[0]; if (!f) return; const c = ds.json.logo || 'obrazky/logo.png'; ds.json.logo = c; ds.images[c] = await zmensi(f); zmenene.add(c); upraveno = true; ukazLogo(); stav(); };
    $('f-podpis').onchange = async e => { const f = e.target.files[0]; if (!f) return; $('f-podpis-nahled').src = await zmensi(f); $('f-podpis-nahled').dataset.nove = '1'; };
    $('f-jmeno').oninput = () => { if (idx < 0 && !$('f-klic').dataset.rucne) $('f-klic').value = PD.kliceZJmena($('f-jmeno').value); };
    $('f-klic').oninput = () => { $('f-klic').dataset.rucne = '1'; };
    $('b-novy').onclick = () => vyber(-1);
    $('b-pouzit').onclick = pouzij;
    $('b-smazat').onclick = smaz;
    $('b-ulozit').onclick = ulozVse;
    vyber(-1);
  }
  const ukazLogo = () => { $('g-logo-nahled').src = ds.images[ds.json.logo] || ''; };
  function vykresliTab() {
    const t = $('tab');
    t.innerHTML = '<tr><th>Jméno</th><th>Klíč</th><th>Město</th><th>Aktivní</th><th>Podpis</th></tr>';
    ds.json.technici.forEach((x, i) => {
      const tr = document.createElement('tr');
      if (i === idx) tr.className = 'vybrano';
      tr.innerHTML = `<td>${PD.esc(x.jmeno)}</td><td>${PD.esc(x.klic)}</td><td>${PD.esc((x.predlozka || 'V') + ' ' + (x.mesto || ''))}</td><td>${x.aktivni === false ? 'ne' : 'ano'}</td><td>${ds.images[x.podpis] ? '<img class="mini" src="' + ds.images[x.podpis] + '" alt="">' : '<i>chybí</i>'}</td>`;
      tr.onclick = () => vyber(i);
      t.appendChild(tr);
    });
  }
  function vyber(i) {
    idx = i; nesmazat = false; $('b-smazat').textContent = 'Smazat technika';
    const x = i >= 0 ? ds.json.technici[i] : { jmeno: '', klic: '', email: '', telefon: '', predlozka: 'V', mesto: '', aktivni: true, podpis: '' };
    $('f-jmeno').value = x.jmeno; $('f-klic').value = x.klic; $('f-klic').dataset.rucne = i >= 0 ? '1' : '';
    $('f-email').value = x.email; $('f-tel').value = x.telefon; $('f-pred').value = x.predlozka || 'V'; $('f-mesto').value = x.mesto || '';
    $('f-akt').checked = x.aktivni !== false; $('f-podpis').value = '';
    $('f-podpis-nahled').src = ds.images[x.podpis] || ''; delete $('f-podpis-nahled').dataset.nove;
    $('b-pouzit').textContent = i >= 0 ? 'Použít změny u technika' : 'Přidat technika';
    $('b-smazat').hidden = i < 0;
    vykresliTab();
  }
  function pouzij() {
    const x = { jmeno: $('f-jmeno').value.trim(), klic: $('f-klic').value.trim().toUpperCase(), email: $('f-email').value.trim(), telefon: $('f-tel').value.trim(),
      predlozka: $('f-pred').value.trim() || 'V', mesto: $('f-mesto').value.trim(), aktivni: $('f-akt').checked };
    if (!x.jmeno) return zprava('Vyplňte jméno.', 'chyba');
    if (!/^[A-Z0-9]+$/.test(x.klic)) return zprava('Klíč smí obsahovat jen velká písmena A–Z a číslice (bez háčků a mezer).', 'chyba');
    if (!x.email.includes('@')) return zprava('E-mail nevypadá správně.', 'chyba');
    if (ds.json.technici.some((t, i) => t.klic === x.klic && i !== idx)) return zprava('Klíč ' + x.klic + ' už existuje.', 'chyba');
    const stary = idx >= 0 ? ds.json.technici[idx] : null;
    x.podpis = stary ? stary.podpis : `obrazky/${x.klic}.png`;
    const nahled = $('f-podpis-nahled');
    if (stary && stary.klic !== x.klic && ds.images[stary.podpis] && !nahled.dataset.nove) {   // přejmenování klíče → přesun obrázku
      x.podpis = `obrazky/${x.klic}.png`; ds.images[x.podpis] = ds.images[stary.podpis]; zmenene.add(x.podpis);
    }
    if (nahled.dataset.nove) { ds.images[x.podpis] = nahled.src; zmenene.add(x.podpis); }
    if (idx >= 0) ds.json.technici[idx] = x; else { ds.json.technici.push(x); idx = ds.json.technici.length - 1; }
    upraveno = true; stav(); zprava('Změny jsou v paměti. Nezapomeňte „Uložit vše do složky“.', 'ok');
    vyber(idx);
  }
  function smaz() {
    if (idx < 0) return;
    if (!nesmazat) { nesmazat = true; $('b-smazat').textContent = 'Opravdu smazat? Klikněte znovu'; return; }
    ds.json.technici.splice(idx, 1); upraveno = true; stav(); vyber(-1);
    zprava('Technik odstraněn (soubor s podpisem ve složce zůstává).', 'ok');
  }

  /* zmenšení nahraného obrázku (max. 900 px na šířku) a převod na PNG */
  async function zmensi(file) {
    const u = await PD.blobToDataURL(file);
    const i = new Image(); await new Promise(r => { i.onload = r; i.src = u; });
    const k = Math.min(1, 900 / i.naturalWidth);
    const c = document.createElement('canvas'); c.width = Math.round(i.naturalWidth * k); c.height = Math.round(i.naturalHeight * k);
    c.getContext('2d').drawImage(i, 0, 0, c.width, c.height);
    return c.toDataURL('image/png');
  }

  /* ---------- uložení do složky ---------- */
  async function ulozVse() {
    try {
      if ((await handle.queryPermission({ mode: 'readwrite' })) !== 'granted' && (await handle.requestPermission({ mode: 'readwrite' })) !== 'granted')
        return zprava('Bez práva zápisu do složky nelze uložit (složka může být jen pro čtení).', 'chyba');
      zprava('Ukládám…');
      const ts = new Date(); const p = n => String(n).padStart(2, '0');
      const znacka = `${ts.getFullYear()}${p(ts.getMonth() + 1)}${p(ts.getDate())}-${p(ts.getHours())}${p(ts.getMinutes())}${p(ts.getSeconds())}`;
      try { const stary = await (await PD.souborPodleCesty(handle, 'podpisy.json')).text(); await PD.zapisSoubor(handle, `zaloha/podpisy-${znacka}.json`, stary); } catch (e) { /* nový soubor, není co zálohovat */ }
      for (const c of zmenene) { if (ds.images[c]) await PD.zapisSoubor(handle, c, await PD.dataURLToBlob(ds.images[c])); }
      ds.json.verze = (ds.json.verze || 0) + 1;
      ds.json.upraveno = `${ts.getFullYear()}-${p(ts.getMonth() + 1)}-${p(ts.getDate())}`;
      await PD.zapisSoubor(handle, 'podpisy.json', JSON.stringify(ds.json, null, 2));
      zmenene = new Set(); upraveno = false; stav();
      ds.ts = ts.toISOString(); await PD.kvSet('dataset', ds);
      zprava(`Uloženo (verze dat ${ds.json.verze}). Záloha: zaloha/podpisy-${znacka}.json`, 'ok');
      poslatRodici('hotovo');
    } catch (e) { zprava('Uložení se nepodařilo: ' + e.message, 'chyba'); }
  }

  Office.onReady(() => zacni());
  setTimeout(() => { if (!window.__started) { /* mimo Office (např. test v prohlížeči) */ } }, 0);
})();
