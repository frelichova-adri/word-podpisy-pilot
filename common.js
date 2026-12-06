/* common.js – sdílené funkce pro panel (taskpane.js) i dialog (dialog.js)
   PILOT v0.2 – data z Excelu (.xlsx) a skenů podpisů ve složce (web nebo síťová složka). */
const PD = (() => {
  const VERZE = '0.4.3';

  /* ---------- pomocné ---------- */
  const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const pad = n => String(n).padStart(2, '0');
  const dnes = () => { const d = new Date(); return `${pad(d.getDate())}. ${pad(d.getMonth() + 1)}. ${d.getFullYear()}`; };
  const bezDiakritiky = s => String(s ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '');
  const norm = s => bezDiakritiky(s).toUpperCase().replace(/[^A-Z0-9]/g, '');
  const kliceZJmena = s => {            // klíč = příjmení (poslední slovo) bez titulů, velkými, bez diakritiky
    const slova = bezDiakritiky(s).replace(/\b(Ing|Bc|Mgr|MgA|Ph\.?D|DiS|arch|MBA|CSc|Dr|doc|prof)\b\.?/gi, ' ')
      .split(/[\s,]+/).map(x => x.replace(/[^A-Za-z]/g, '')).filter(Boolean);
    return (slova.length ? slova[slova.length - 1] : '').toUpperCase();
  };

  /* ---------- IndexedDB (poslední kopie dat + zapamatovaná složka) ---------- */
  const db = () => new Promise((res, rej) => {
    const r = indexedDB.open('podpisy-dek-pilot', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
  const kvGet = async k => { const d = await db(); return new Promise((res, rej) => { const q = d.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); };
  const kvSet = async (k, v) => { const d = await db(); return new Promise((res, rej) => { const t = d.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); };

  /* ---------- obrázky ---------- */
  const blobToDataURL = b => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(r.error); r.readAsDataURL(b); });
  const imgSize = u => new Promise(res => { const i = new Image(); i.onload = () => res({ w: i.naturalWidth, h: i.naturalHeight }); i.onerror = () => res(null); i.src = u; });
  const fit = (sz, maxW, maxH) => { const k = Math.min(maxW / sz.w, maxH / sz.h); return { cx: Math.round(sz.w * k), cy: Math.round(sz.h * k) }; };

  /* ---------- čtečka .xlsx bez knihoven (zip + XML) ---------- */
  async function inflateRaw(u8) {
    const s = new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  function zipPolozky(buf) {
    const u8 = new Uint8Array(buf), dv = new DataView(buf);
    let e = u8.length - 22;
    while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('Soubor není platný sešit Excelu (.xlsx).');
    const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const out = {};
    for (let i = 0; i < n; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const metoda = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nl = dv.getUint16(p + 28, true),
        el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
      const nazev = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nl));
      out[nazev] = async () => {
        const lnl = dv.getUint16(off + 26, true), lel = dv.getUint16(off + 28, true), z = off + 30 + lnl + lel;
        const d = u8.subarray(z, z + csize);
        return metoda === 0 ? d : inflateRaw(d);
      };
      p += 46 + nl + el + cl;
    }
    return out;
  }
  async function xlsxRadky(buf, nazevListu) {
    const z = zipPolozky(buf);
    const txt = async n => { if (!z[n]) throw new Error('V sešitu chybí část ' + n); return new TextDecoder().decode(await z[n]()); };
    const dom = s => new DOMParser().parseFromString(s, 'application/xml');
    const wb = dom(await txt('xl/workbook.xml'));
    const listy = [...wb.getElementsByTagName('sheet')];
    let list = nazevListu ? listy.find(l => norm(l.getAttribute('name')) === norm(nazevListu)) : listy[0];
    if (!list && nazevListu) return null;
    if (!list) throw new Error('Sešit neobsahuje žádný list.');
    const rid = list.getAttribute('r:id') || list.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    const rels = dom(await txt('xl/_rels/workbook.xml.rels'));
    const rel = [...rels.getElementsByTagName('Relationship')].find(r => r.getAttribute('Id') === rid);
    let cil = rel.getAttribute('Target'); cil = cil.startsWith('/') ? cil.slice(1) : 'xl/' + cil;
    const sdileny = [];
    if (z['xl/sharedStrings.xml']) {
      const ss = dom(await txt('xl/sharedStrings.xml'));
      for (const si of ss.getElementsByTagName('si')) {
        let t = '';
        for (const ch of si.children) {
          if (ch.tagName === 't') t += ch.textContent;
          else if (ch.tagName === 'r') for (const tt of ch.children) if (tt.tagName === 't') t += tt.textContent;
        }
        sdileny.push(t);
      }
    }
    const sh = dom(await txt(cil));
    const sloupec = ref => { let n = 0; for (const c of ref.replace(/[0-9]/g, '')) n = n * 26 + c.charCodeAt(0) - 64; return n - 1; };
    const radky = [];
    for (const r of sh.getElementsByTagName('row')) {
      const ra = [];
      for (const c of r.getElementsByTagName('c')) {
        const t = c.getAttribute('t'); let v = '';
        if (t === 'inlineStr') v = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
        else { const ve = c.getElementsByTagName('v')[0]; v = ve ? ve.textContent : ''; if (t === 's') v = sdileny[+v] ?? ''; }
        ra[sloupec(c.getAttribute('r'))] = String(v);
      }
      if (ra.some(x => x && String(x).trim())) radky.push(Array.from(ra, x => x ?? ''));
    }
    return radky;
  }

  /* ---------- čtečky zdrojů: web a síťová složka ---------- */
  function webReader(base) {
    return {
      typ: 'web',
      async soubor(rel) {
        const r = await fetch(new URL(rel, base).href + '?t=' + Date.now(), { cache: 'no-store' });
        if (!r.ok) { const e = new Error(`${rel}: HTTP ${r.status}`); e.code = 'NENI'; throw e; }
        const b = await r.blob(); b.lastModified = 0; return b;
      },
      async seznam() { return null; }
    };
  }
  async function podslozka(h, cesta) { let d = h; for (const x of cesta.split('/').filter(Boolean)) d = await d.getDirectoryHandle(x); return d; }
  function slozkaReader(h) {
    return {
      typ: 'slozka', jmeno: h.name,
      async soubor(rel) {
        const p = rel.split('/'); const d = await podslozka(h, p.slice(0, -1).join('/'));
        return (await d.getFileHandle(p[p.length - 1])).getFile();
      },
      async seznam(dir) {
        const out = []; try { const d = await podslozka(h, dir || ''); for await (const [n, x] of d.entries()) if (x.kind === 'file') out.push(n); } catch (e) { return []; }
        return out;
      }
    };
  }

  /* ---------- sestavení datasetu z tabulky a obrázků ---------- */
  const ALIASY = { AKTIVNI: 'aktivni', POUZIT: 'aktivni', KLIC: 'klic', AUTOMATICKYTEXT: 'klic', PREDLOZKA: 'predlozka', MESTO: 'mesto',
    FIRMA: 'firma', JMENO: 'jmeno', JMENA: 'jmeno', PRIJMENI: 'prijmeni', TITULPRED: 'titulpred', TITULZA: 'titulza',
    EMAIL: 'email', TELEFON: 'telefon', PODPIS: 'podpis', LOGO: 'logo', RAZITKO: 'logo' };
  const NE = new Set(['NE', 'N', '0', 'FALSE', 'X', 'NEAKTIVNI']);
  const cestaObr = x => String(x || '').trim().replace(/\\/g, '/');

  async function seznamSouboru(reader, dir) { return reader.typ === 'slozka' ? reader.seznam(dir) : null; }

  /* podpis stavu složky (xlsx + šablona + skeny): změna = nová data na síti */
  async function podpisSlozky(reader, xlsx, vzor) {
    const casti = [];
    const f = async n => { try { const x = await reader.soubor(n); casti.push(`${n}|${x.lastModified}|${x.size}`); } catch (e) { casti.push(n + '|chybi'); } };
    await f(xlsx); if (vzor) await f(vzor);
    const dir = await reader.seznam('obrazky');
    for (const n of dir.sort()) await f('obrazky/' + n);
    return casti.join(';');
  }

  async function nactiDataset(reader, prev, preferovanySoubor, progress) {
    const varovani = [];
    let xlsx = preferovanySoubor, vzorNazev = null;
    if (reader.typ === 'slozka') {
      const vse = await reader.seznam('');
      const x = vse.filter(n => /\.xlsx$/i.test(n) && !n.startsWith('~$'));
      if (!x.length) throw new Error('Ve složce není žádný soubor .xlsx s údaji techniků.');
      if (x.length === 1) xlsx = x[0];
      else {
        const dle = x.find(n => n.toLowerCase() === String(preferovanySoubor).toLowerCase());
        if (dle) xlsx = dle; else {
          const casy = []; for (const n of x) casy.push([n, (await reader.soubor(n)).lastModified]);
          xlsx = casy.sort((a, b) => b[1] - a[1])[0][0];
        }
        varovani.push(`Ve složce je víc souborů .xlsx, používám „${xlsx}“.`);
      }
      const d = vse.filter(n => /\.docx$/i.test(n) && !n.startsWith('~$'));
      if (d.length) { vzorNazev = d.find(n => /vzor/i.test(n)) || d[0]; if (d.length > 1) varovani.push(`Ve složce je víc souborů .docx, jako vzor podpisu používám „${vzorNazev}“.`); }
    }
    const buf = await (await reader.soubor(xlsx)).arrayBuffer();
    const radky = await xlsxRadky(buf);
    if (radky.length < 2) throw new Error('Tabulka je prázdná (chybí řádek se záhlavím nebo data).');
    const sl = {}; radky[0].forEach((h, i) => { const a = ALIASY[norm(h)]; if (a && !(a in sl)) sl[a] = i; });
    const novyFormat = 'prijmeni' in sl;
    const povinne = novyFormat ? ['jmeno', 'prijmeni', 'email', 'telefon'] : ['jmeno', 'email', 'telefon'];
    for (const p of povinne) if (!(p in sl)) throw new Error(`V tabulce chybí sloupec „${p.toUpperCase()}“.`);
    const hodn = (r, k) => (k in sl ? String(r[sl[k]] ?? '').trim() : '');

    // list „Nastaveni“ (volitelný): kontaktní osoba apod.
    const nastaveni = {};
    try {
      const nr = await xlsxRadky(buf, 'Nastaveni');
      if (nr) for (const r of nr.slice(1)) if (r[0]) nastaveni[norm(r[0])] = String(r[1] ?? '').trim();
    } catch (e) { /* bez nastavení */ }

    const nazvyObr = reader.typ === 'slozka' ? new Map((await reader.seznam('obrazky')).map(n => [n.toLowerCase(), n])) : null;
    const najdi = async (zaklad, vyslovne) => {
      if (vyslovne) { const n = cestaObr(vyslovne); const rel = n.includes('/') ? n : 'obrazky/' + n;
        if (nazvyObr) { const sk = nazvyObr.get(rel.replace(/^obrazky\//i, '').toLowerCase()); return sk ? 'obrazky/' + sk : null; } return rel; }
      for (const pri of ['png', 'jpg', 'jpeg']) {
        if (nazvyObr) { const sk = nazvyObr.get((zaklad + '.' + pri).toLowerCase()); if (sk) return 'obrazky/' + sk; }
        else { try { await reader.soubor(`obrazky/${zaklad}.${pri}`); return `obrazky/${zaklad}.${pri}`; } catch (e) { /* další přípona */ } }
      }
      return null;
    };
    const images = {}; const stare = (prev && prev.images) || {};
    const nactiObr = async cesta => {
      if (!cesta || cesta in images) return;
      try {
        const f = await reader.soubor(cesta); const s0 = stare[cesta];
        if (reader.typ === 'slozka' && s0 && s0.lm === f.lastModified && s0.size === f.size) { images[cesta] = s0; return; }
        images[cesta] = { url: await blobToDataURL(f), lm: f.lastModified, size: f.size };
      } catch (e) { images[cesta] = null; }
    };

    const technici = []; const klice = new Set();
    for (let i = 1; i < radky.length; i++) {
      const r = radky[i];
      const krestni = hodn(r, 'jmeno'), prijmeni = hodn(r, 'prijmeni');
      if (!krestni && !prijmeni && !hodn(r, 'klic')) continue;
      const aktivni = !NE.has(norm(hodn(r, 'aktivni')));
      let tp = hodn(r, 'titulpred'), tz = hodn(r, 'titulza');
      tp = tp ? tp + ' ' : '';
      tz = tz ? ', ' + tz.replace(/^[,\s]+/, '') : '';
      const jmeno = novyFormat ? `${tp}${krestni} ${prijmeni}${tz}`.replace(/\s+/g, ' ').trim() : krestni;
      let klic = norm(hodn(r, 'klic')) || kliceZJmena(novyFormat ? prijmeni : krestni);
      let predlozka = hodn(r, 'predlozka'), mesto = hodn(r, 'mesto');
      if (!predlozka) { const m = /^(Ve?)\s+(.+)$/i.exec(mesto); if (m) { predlozka = m[1]; mesto = m[2]; } else predlozka = 'V'; }
      const t = { klic, jmeno, titulpred: tp, krestni: novyFormat ? krestni : '', prijmeni: novyFormat ? prijmeni : '', titulza: tz,
        email: hodn(r, 'email'), telefon: hodn(r, 'telefon'), predlozka, mesto, firma: hodn(r, 'firma'), aktivni, radek: i + 1,
        podpisNazev: hodn(r, 'podpis'), logoNazev: hodn(r, 'logo') };
      if (aktivni) {
        if (!jmeno) varovani.push(`Řádek ${t.radek}: chybí jméno.`);
        if (!t.email.includes('@')) varovani.push(`${klic}: e-mail nevypadá správně.`);
        if (!t.telefon) varovani.push(`${klic}: chybí telefon.`);
        if (!mesto) varovani.push(`${klic}: chybí město.`);
        if (klice.has(klic)) varovani.push(`Klíč ${klic} je v tabulce víckrát (řádek ${t.radek}).`);
      }
      klice.add(klic); technici.push(t);
    }
    let n = 0; const aktivni = technici.filter(t => t.aktivni);
    for (const t of aktivni) {
      if (progress) progress(++n, aktivni.length);
      t.podpis = await najdi(t.klic, t.podpisNazev);
      if (!t.podpis) varovani.push(`${t.klic}: chybí sken podpisu (${t.podpisNazev ? cestaObr(t.podpisNazev) : 'obrazky/' + t.klic + '.png'}).`);
      t.logo = await najdi('razitko', t.logoNazev) || await najdi('logo', '');
      if (!t.logo) varovani.push(`${t.klic}: chybí razítko/logo.`);
      await nactiObr(t.podpis); await nactiObr(t.logo);
      if (t.podpis && !images[t.podpis]) varovani.push(`${t.klic}: sken podpisu se nepodařilo načíst.`);
    }
    let vzorB64 = null;
    if (vzorNazev) { try { vzorB64 = await blobToDataURL(await reader.soubor(vzorNazev)); vzorB64 = vzorB64.split(',')[1]; } catch (e) { varovani.push(`Vzor podpisu „${vzorNazev}“ se nepodařilo načíst, použije se vestavěný.`); } }
    const sig = reader.typ === 'slozka' ? await podpisSlozky(reader, xlsx, vzorNazev) : '';
    return { zdroj: reader.typ, soubor: xlsx, vzorNazev, vzorB64, ts: new Date().toISOString(), sig, nastaveni, technici, images, varovani };
  }

  /* ---------- sestavení podpisu (OOXML) ---------- */
  const PPR = '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:contextualSpacing/><w:jc w:val="left"/></w:pPr>';
  const RPR = b => `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>${b ? '<w:b/><w:bCs/>' : ''}<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="cs-CZ"/></w:rPr>`;
  const run = (t, b) => `<w:r>${RPR(b)}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
  const para = inner => `<w:p>${PPR}${inner}</w:p>`;
  const pole = (instr, vysledek) =>
    `<w:r>${RPR()}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${RPR()}<w:instrText xml:space="preserve"> ${esc(instr)} </w:instrText></w:r>` +
    `<w:r>${RPR()}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${RPR()}<w:t>${esc(vysledek)}</w:t></w:r>` +
    `<w:r>${RPR()}<w:fldChar w:fldCharType="end"/></w:r>`;
  const kresba = (rid, id, cx, cy, nazev) =>
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${id}" name="${esc(nazev)}" descr="${esc(nazev)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(nazev)}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const obr = (ds, cesta) => (cesta && ds.images[cesta]) ? ds.images[cesta].url : null;
  const pripona = u => (/^data:image\/(png|jpe?g)/i.exec(u) || [0, 'png'])[1].toLowerCase().replace('jpeg', 'jpg');

  /* Datum v podpisu je pole DATE (aktuální datum). */
  async function sestavOoxmlVestaveny(ds, t) {
    const logoU = obr(ds, t.logo), podpisU = obr(ds, t.podpis);
    const parts = [], rels = [];
    const rnd = () => 1000 + Math.floor(Math.random() * 900000);
    let bunka1 = para(''), bunka2 = para('');
    for (const [u, rid, jm, max, nazev, setBunka] of [
      [logoU, 'rIdPdLogo', 'pdlogo', [2044800, 754466], 'Logo', v => bunka1 = v],
      [podpisU, 'rIdPdPodpis', 'pdpodpis', [3000000, 792000], 'Podpis', v => bunka2 = v]]) {
      if (!u) continue;
      const sz = await imgSize(u); if (!sz) continue;
      const { cx, cy } = fit(sz, max[0], max[1]); const ext = pripona(u);
      rels.push([rid, `media/${jm}.${ext}`]); parts.push([`/word/media/${jm}.${ext}`, u]);
      setBunka(para(kresba(rid, rnd(), cx, cy, nazev)));
    }
    const misto = `${t.predlozka || 'V'} ${t.mesto || ''} dne `;
    const datumXml = pole('DATE \\@ "dd. MM. yyyy"', dnes());
    const tc = (w, vAlign, extra, inner) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/>${extra}<w:vAlign w:val="${vAlign}"/></w:tcPr>${inner}</w:tc>`;
    const bottom = '<w:tcBorders><w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders><w:tcMar><w:bottom w:w="140" w:type="dxa"/></w:tcMar>';
    const top = '<w:tcMar><w:top w:w="85" w:type="dxa"/></w:tcMar>';
    const tbl =
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblInd w:w="0" w:type="dxa"/>' +
      '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="113" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="5097"/><w:gridCol w:w="5097"/></w:tblGrid>' +
      `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tc(2500, 'bottom', bottom, bunka1)}${tc(2500, 'bottom', bottom, bunka2)}</w:tr>` +
      `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tc(2500, 'top', top, para(run(misto) + datumXml))}` +
      `${tc(2500, 'top', top, para(run(t.firma || '', true)) + para(run(t.jmeno)) + para(run(t.email)) + para(run(t.telefon)))}</w:tr></w:tbl>`;
    const body = tbl + para('');
    const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    let x = '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">';
    x += `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>`;
    x += `<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      rels.map(r => `<Relationship Id="${r[0]}" Type="${REL}/image" Target="${r[1]}"/>`).join('') + '</Relationships></pkg:xmlData></pkg:part>';
    x += `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document ${NS}><w:body>${body}</w:body></w:document></pkg:xmlData></pkg:part>`;
    for (const [name, url] of parts) {
      const m = /^data:([^;]+);base64,(.*)$/.exec(url);
      if (m) x += `<pkg:part pkg:name="${name}" pkg:contentType="${m[1]}" pkg:compression="store"><pkg:binaryData>${m[2]}</pkg:binaryData></pkg:part>`;
    }
    return x + '</pkg:package>';
  }

  /* ---------- podpis podle vzoru (.docx ze složky) ---------- */
  const b64ToU8 = b => Uint8Array.from(atob(b), c => c.charCodeAt(0));
  const u8ToB64 = u => { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const NSR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NSA = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const NSWP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const dataUrlU8 = u => b64ToU8(u.split(',')[1]);
  const mimeExt = u => (/^data:image\/(png|jpe?g|gif)/i.exec(u) || [0, 'png'])[1].toLowerCase().replace('jpeg', 'jpg');
  const mimeType = e => ({ png: 'image/png', jpg: 'image/jpeg', gif: 'image/gif' }[e] || 'image/png');

  async function sestavOoxmlZeVzoru(ds, t) {
    const z = zipPolozky(dataUrlU8('data:;base64,' + ds.vzorB64).buffer);
    if (!z['word/document.xml']) throw new Error('Vzor podpisu není platný dokument Word (chybí word/document.xml).');
    const xml = new TextDecoder().decode(await z['word/document.xml']());
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('Vzor podpisu se nepodařilo přečíst.');
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    for (const sp of [...body.childNodes].filter(n => n.localName === 'sectPr')) body.removeChild(sp);
    if (!body.getElementsByTagNameNS(W, 'tbl').length) throw new Error('Vzor podpisu neobsahuje tabulku.');
    for (const pe of [...doc.getElementsByTagNameNS(W, 'proofErr')]) pe.parentNode.removeChild(pe);

    // 1) zástupné texty [Predlozka] [Město] … (mohou být rozdělené do více běhů w:r)
    const hod = { PREDLOZKA: t.predlozka || 'V', MESTO: t.mesto || '', FIRMA: t.firma || '', TITULPRED: t.titulpred || '', JMENO: t.krestni || t.jmeno || '',
      JMENA: t.krestni || t.jmeno || '', PRIJMENI: t.prijmeni || '', TITULZA: t.titulza || '', EMAIL: t.email || '', TELEFON: t.telefon || '' };
    const neznama = new Set();
    const prostyBeh = r => [...r.childNodes].every(n => n.localName === 'rPr' || n.localName === 't');
    for (const p of [...doc.getElementsByTagNameNS(W, 'p')]) {
      const behy = [...p.childNodes].filter(n => n.localName === 'r');
      let skupina = [];
      const zpracuj = () => {
        if (!skupina.length) return;
        const text = skupina.map(r => [...r.getElementsByTagNameNS(W, 't')].map(x => x.textContent).join('')).join('');
        if (text.includes('[')) {
          const novy = text.replace(/\[([^\]]+)\]/g, (m, k) => { const kk = norm(k); if (kk in hod) return hod[kk]; neznama.add(m); return m; });
          const prvni = skupina[0]; const ts = prvni.getElementsByTagNameNS(W, 't');
          let tEl = ts[0]; if (!tEl) { tEl = doc.createElementNS(W, 'w:t'); prvni.appendChild(tEl); }
          for (let i = 1; i < ts.length; i++) ts[i].parentNode.removeChild(ts[i]);
          tEl.textContent = novy; tEl.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
          for (const r of skupina.slice(1)) r.parentNode.removeChild(r);
        }
        skupina = [];
      };
      for (const r of behy) { if (prostyBeh(r)) skupina.push(r); else zpracuj(); }
      zpracuj();
    }

    // 2) obrázky: 1. kresba = razítko/logo, 2. kresba = podpis (rozměry a umístění zůstávají podle vzoru)
    const kresby = [...doc.getElementsByTagNameNS(W, 'drawing')];
    const zdroje = [t.logo, t.podpis]; const rels = [], parts = [];
    for (let i = 0; i < kresby.length; i++) {
      const d = kresby[i], cesta = zdroje[i], u = cesta && ds.images[cesta] ? ds.images[cesta].url : null;
      const beh = d.parentNode;
      const blip = d.getElementsByTagNameNS(NSA, 'blip')[0];
      const sz = u ? await imgSize(u) : null;
      if (!blip || !sz) { if (beh && beh.parentNode) beh.parentNode.removeChild(beh); continue; }
      const rid = `rIdPd${i + 1}`, ext = mimeExt(u);
      blip.setAttributeNS(NSR, 'r:embed', rid);
      for (const e of [...blip.childNodes].filter(n => n.localName === 'extLst')) blip.removeChild(e);     // efekty vzoru (hdphoto) se neberou
      const ex = d.getElementsByTagNameNS(NSWP, 'extent')[0];
      const box = { w: +ex.getAttribute('cx'), h: +ex.getAttribute('cy') };
      const { cx, cy } = fit(sz, box.w, box.h);
      ex.setAttribute('cx', cx); ex.setAttribute('cy', cy);
      for (const a of d.getElementsByTagNameNS(NSA, 'ext')) if (a.hasAttribute('cx')) { a.setAttribute('cx', cx); a.setAttribute('cy', cy); }
      const dp = d.getElementsByTagNameNS(NSWP, 'docPr')[0]; if (dp) dp.setAttribute('id', 1000 + Math.floor(Math.random() * 900000));
      rels.push([rid, `media/pd${i + 1}.${ext}`]); parts.push([`/word/media/pd${i + 1}.${ext}`, u]);
    }
    // 3) čistota: bez rsid / paraId (aby se při vkládání neduplikovaly)
    for (const el of [...doc.getElementsByTagName('*')]) for (const at of [...el.attributes]) if (/rsid|paraId|textId/i.test(at.name)) el.removeAttribute(at.name);

    const root = new XMLSerializer().serializeToString(doc.documentElement);
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    let x = '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">';
    x += `<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>`;
    x += `<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      rels.map(r => `<Relationship Id="${r[0]}" Type="${REL}/image" Target="${r[1]}"/>`).join('') + '</Relationships></pkg:xmlData></pkg:part>';
    x += `<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>${root}</pkg:xmlData></pkg:part>`;
    for (const [name, url] of parts) {
      const m = /^data:([^;]+);base64,(.*)$/.exec(url);
      if (m) x += `<pkg:part pkg:name="${name}" pkg:contentType="${mimeType(mimeExt(url))}" pkg:compression="store"><pkg:binaryData>${m[2]}</pkg:binaryData></pkg:part>`;
    }
    return { ooxml: x + '</pkg:package>', neznama: [...neznama] };
  }

  async function sestavOoxml(ds, t) {
    if (ds.vzorB64) return sestavOoxmlZeVzoru(ds, t);
    return { ooxml: await sestavOoxmlVestaveny(ds, t), neznama: [] };
  }

  /* ---------- náhled v panelu (HTML) ---------- */
  function nahledHtml(ds, t) {
    const img = (u, alt, cls) => u ? `<img class="${cls}" src="${u}" alt="${esc(alt)}">` : `<span class="chybi">[chybí: ${esc(alt)}]</span>`;
    return `<table class="nahled"><tr><td class="d">${img(obr(ds, t.logo), 'logo', 'logo')}</td><td class="d">${img(obr(ds, t.podpis), 'podpis', 'podpis')}</td></tr>` +
      `<tr><td>${esc(t.predlozka || 'V')} ${esc(t.mesto || '')} dne ${dnes()}</td>` +
      `<td><b>${esc(t.firma || '')}</b><br>${esc(t.jmeno)}<br>${esc(t.email)}<br>${esc(t.telefon)}</td></tr></table>`;
  }

  /* ---------- barvy podle motivu Wordu (světlý / tmavý režim) ---------- */
  function pouzijTema() {
    const root = document.documentElement; let tmavy = window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches;
    try {
      const t = window.Office && Office.context && Office.context.officeTheme;
      if (t && t.bodyBackgroundColor) {
        root.style.setProperty('--bg', t.bodyBackgroundColor);
        if (t.bodyForegroundColor) root.style.setProperty('--fg', t.bodyForegroundColor);
        if (t.controlBackgroundColor) root.style.setProperty('--ctl-bg', t.controlBackgroundColor);
        if (t.controlForegroundColor) root.style.setProperty('--ctl-fg', t.controlForegroundColor);
        const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(t.bodyBackgroundColor);
        tmavy = typeof t.isDarkTheme === 'boolean' ? t.isDarkTheme : (m ? (0.299 * parseInt(m[1], 16) + 0.587 * parseInt(m[2], 16) + 0.114 * parseInt(m[3], 16)) < 128 : tmavy);
      }
    } catch (e) { /* bez motivu → podle systému */ }
    root.dataset.tema = tmavy ? 'tmavy' : 'svetly';
  }

  return { VERZE, esc, dnes, kliceZJmena, kvGet, kvSet, webReader, slozkaReader, nactiDataset, sestavOoxml, nahledHtml, pouzijTema, xlsxRadky, podpisSlozky, norm };
})();
