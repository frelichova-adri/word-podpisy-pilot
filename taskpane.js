/* taskpane.js – panel „Podpisy“ (výběr technika + vložení do dokumentu). PILOT. */
(() => {
  const $ = id => document.getElementById(id);
  const LS = { get: (k, d) => { try { return localStorage.getItem(k) ?? d; } catch (e) { return d; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch (e) { } } };
  let ds = null;          // aktuální dataset {json, images, zdroj, ts}
  let vybrany = null;     // vybraný technik
  let dialog = null;

  function hlaska(t, chyba) { const h = $('hlaska'); h.textContent = t || ''; h.className = chyba ? 'chyba' : 'ok'; }

  async function nactiData() {
    $('stav').textContent = 'Načítám data…';
    ds = null;
    const zdroj = LS.get('pd_zdroj', 'web');
    document.querySelector(`input[name=zdroj][value=${zdroj}]`).checked = true;
    try {
      if (zdroj === 'slozka') {
        ds = await PD.kvGet('dataset');
        if (!ds) { $('stav').textContent = 'Kopie ze složky ještě není načtená – klikněte na „Aktualizovat ze složky…“.'; vykresliSeznam(); return; }
      } else {
        const base = new URL('.', location.href).href;
        ds = await PD.nactiZWebu(base);
      }
      const t = new Date(ds.ts).toLocaleString('cs-CZ');
      $('stav').textContent = `Zdroj: ${zdroj === 'slozka' ? 'složka (kopie z ' + t + ')' : 'web'} · verze dat ${ds.json.verze ?? '?'} · upraveno ${ds.json.upraveno ?? '?'}`;
    } catch (e) {
      $('stav').textContent = 'Data se nepodařilo načíst: ' + e.message;
    }
    vykresliSeznam();
  }

  function vykresliSeznam() {
    const ul = $('seznam'); ul.innerHTML = '';
    if (!ds) return;
    const q = PD.kliceZJmena($('hledat').value || '').toLowerCase();
    const qText = ($('hledat').value || '').toLowerCase();
    const seznam = (ds.json.technici || []).filter(t => t.aktivni !== false)
      .filter(t => !qText || t.jmeno.toLowerCase().includes(qText) || (q && t.klic.toLowerCase().includes(q)))
      .sort((a, b) => a.klic.localeCompare(b.klic, 'cs'));   // řazení podle příjmení (klíč)
    if (!seznam.length) { ul.innerHTML = '<li class="nic">Nic nenalezeno</li>'; return; }
    for (const t of seznam) {
      const li = document.createElement('li');
      li.tabIndex = 0; li.setAttribute('role', 'option');
      li.innerHTML = `<span>${PD.esc(t.jmeno)}</span><small>${PD.esc(t.klic)}</small>`;
      if (vybrany && vybrany.klic === t.klic) li.classList.add('vybrano');
      li.onclick = () => vyber(t);
      li.onkeydown = e => { if (e.key === 'Enter') vyber(t); };
      ul.appendChild(li);
    }
  }

  async function vyber(t) {
    vybrany = t; hlaska('');
    vykresliSeznam();
    $('nahled').innerHTML = await PD.nahledHtml(ds, t);
    $('nahled-box').hidden = false;
  }

  async function vloz() {
    if (!vybrany) return;
    const btn = $('vlozit'); btn.disabled = true; hlaska('Vkládám…');
    try {
      const ooxml = await PD.sestavOoxml(ds, vybrany, $('datum').value);
      await Word.run(async ctx => {
        ctx.document.getSelection().insertOoxml(ooxml, 'Replace');
        await ctx.sync();
      });
      hlaska('Podpis vložen: ' + vybrany.jmeno);
    } catch (e) {
      hlaska('Vložení se nepodařilo: ' + (e.message || e), true);
      console.error(e);
    } finally { btn.disabled = false; }
  }

  function otevriDialog(rezim) {
    const url = new URL('dialog.html?m=' + rezim, location.href).href;
    Office.context.ui.displayDialogAsync(url, { height: rezim === 'admin' ? 85 : 40, width: rezim === 'admin' ? 60 : 35, displayInIframe: false }, res => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) { hlaska('Dialog se nepodařilo otevřít: ' + res.error.message, true); return; }
      dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, a => {
        try { dialog.close(); } catch (e) { }
        if (a.message === 'hotovo') { LS.set('pd_zdroj', 'slozka'); }
        nactiData();
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => nactiData());
    });
  }

  function init() {
    $('datum').value = LS.get('pd_datum', 'date');
    $('datum').onchange = () => LS.set('pd_datum', $('datum').value);
    $('hledat').oninput = vykresliSeznam;
    $('vlozit').onclick = vloz;
    document.querySelectorAll('input[name=zdroj]').forEach(r => r.onchange = () => { LS.set('pd_zdroj', r.value); vybrany = null; $('nahled-box').hidden = true; nactiData(); });
    $('aktualizovat').onclick = () => otevriDialog('sync');
    $('sprava').onclick = () => otevriDialog('admin');
    const sp = LS.get('pd_sprava', '0') === '1';
    $('chk-sprava').checked = sp; $('sprava').hidden = !sp;
    $('chk-sprava').onchange = e => { LS.set('pd_sprava', e.target.checked ? '1' : '0'); $('sprava').hidden = !e.target.checked; };
    nactiData();
  }

  Office.onReady(() => init());
})();
