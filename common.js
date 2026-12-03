/* common.js – sdílené funkce pro panel (taskpane.js) i dialog (dialog.js)
   PILOT – testovací data. */
const PD = (() => {
  const VERZE = '0.1.0';

  /* ---------- pomocné ---------- */
  const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const pad = n => String(n).padStart(2, '0');
  const dnes = () => { const d = new Date(); return `${pad(d.getDate())}. ${pad(d.getMonth() + 1)}. ${d.getFullYear()}`; };
  const bezDiakritiky = s => s.normalize('NFD').replace(/[̀-ͯ]/g, '');
  // klíč = příjmení (poslední slovo) bez titulů, velkými, bez diakritiky
  const kliceZJmena = s => {
    const slova = bezDiakritiky(s).replace(/\b(Ing|Bc|Mgr|MgA|Ph\.?D|DiS|arch|MBA|CSc|Dr|doc|prof)\b\.?/gi, ' ')
      .split(/[\s,]+/).map(x => x.replace(/[^A-Za-z]/g, '')).filter(Boolean);
    return (slova.length ? slova[slova.length - 1] : '').toUpperCase();
  };

  /* ---------- IndexedDB (cache dat + uchycení složky) ---------- */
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
  const dataURLToBlob = async u => (await fetch(u)).blob();
  const imgSize = u => new Promise(res => { const i = new Image(); i.onload = () => res({ w: i.naturalWidth, h: i.naturalHeight }); i.onerror = () => res(null); i.src = u; });
  const fit = (sz, maxW, maxH) => { const k = Math.min(maxW / sz.w, maxH / sz.h); return { cx: Math.round(sz.w * k), cy: Math.round(sz.h * k) }; };

  /* ---------- načtení dat z webu ---------- */
  async function nactiZWebu(base) {
    const r = await fetch(new URL('data/podpisy.json', base).href + '?t=' + Date.now(), { cache: 'no-store' });
    if (!r.ok) throw new Error('podpisy.json: HTTP ' + r.status);
    const json = await r.json();
    return { json, images: {}, zdroj: 'web', base: new URL('data/', base).href, ts: new Date().toISOString() };
  }
  async function obrazek(ds, path) {
    if (!path) return null;
    if (ds.images && ds.images[path]) return ds.images[path];
    if (ds.zdroj === 'web') {
      try {
        const r = await fetch(new URL(path, ds.base).href);
        if (!r.ok) return null;
        const u = await blobToDataURL(await r.blob());
        ds.images[path] = u; return u;
      } catch (e) { return null; }
    }
    return null;
  }

  /* ---------- složka (File System Access API) ---------- */
  async function souborPodleCesty(h, path) {
    const p = path.split('/'); let d = h;
    for (const x of p.slice(0, -1)) d = await d.getDirectoryHandle(x);
    return (await d.getFileHandle(p[p.length - 1])).getFile();
  }
  async function zapisSoubor(h, path, data) {
    const p = path.split('/'); let d = h;
    for (const x of p.slice(0, -1)) d = await d.getDirectoryHandle(x, { create: true });
    const fh = await d.getFileHandle(p[p.length - 1], { create: true });
    const w = await fh.createWritable(); await w.write(data); await w.close();
  }
  async function nactiZeSlozky(h) {
    const json = JSON.parse(await (await souborPodleCesty(h, 'podpisy.json')).text());
    const images = {};
    const cesty = new Set([json.logo, ...(json.technici || []).map(t => t.podpis)].filter(Boolean));
    for (const c of cesty) {
      try { images[c] = await blobToDataURL(await souborPodleCesty(h, c)); } catch (e) { images[c] = null; }
    }
    return { json, images, zdroj: 'slozka', ts: new Date().toISOString() };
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

  /* datumMode: 'date' (pole DATE), 'createdate' (pole CREATEDATE), 'pevne' (text) */
  async function sestavOoxml(ds, t, datumMode) {
    const logoU = await obrazek(ds, ds.json.logo);
    const podpisU = await obrazek(ds, t.podpis);
    const parts = []; const rels = [];
    const rnd = () => 1000 + Math.floor(Math.random() * 900000);
    let bunka1 = para(''), bunka2 = para('');
    if (logoU) {
      const sz = await imgSize(logoU);
      if (sz) {
        const { cx, cy } = fit(sz, 2044800, 754466);
        rels.push(['rIdPdLogo', 'media/pdlogo.png']); parts.push(['/word/media/pdlogo.png', logoU]);
        bunka1 = para(kresba('rIdPdLogo', rnd(), cx, cy, 'Logo'));
      }
    }
    if (podpisU) {
      const sz = await imgSize(podpisU);
      if (sz) {
        const { cx, cy } = fit(sz, 3000000, 792000);
        rels.push(['rIdPdPodpis', 'media/pdpodpis.png']); parts.push(['/word/media/pdpodpis.png', podpisU]);
        bunka2 = para(kresba('rIdPdPodpis', rnd(), cx, cy, 'Podpis'));
      }
    }
    const datum = dnes();
    let datumXml;
    if (datumMode === 'pevne') datumXml = run(datum);
    else datumXml = pole(datumMode === 'createdate' ? 'CREATEDATE \\@ "dd. MM. yyyy"' : 'DATE \\@ "dd. MM. yyyy"', datum);
    const misto = `${t.predlozka || 'V'} ${t.mesto || ''} dne `;
    const firma = t.firma || ds.json.firma || '';

    const tc = (w, vAlign, extra, inner) =>
      `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="pct"/>${extra}<w:vAlign w:val="${vAlign}"/></w:tcPr>${inner}</w:tc>`;
    const bottom = '<w:tcBorders><w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/></w:tcBorders><w:tcMar><w:bottom w:w="140" w:type="dxa"/></w:tcMar>';
    const top = '<w:tcMar><w:top w:w="85" w:type="dxa"/></w:tcMar>';
    const tbl =
      '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblInd w:w="0" w:type="dxa"/>' +
      '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="113" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="5097"/><w:gridCol w:w="5097"/></w:tblGrid>' +
      `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tc(2500, 'bottom', bottom, bunka1)}${tc(2500, 'bottom', bottom, bunka2)}</w:tr>` +
      `<w:tr><w:trPr><w:cantSplit/></w:trPr>${tc(2500, 'top', top, para(run(misto) + datumXml))}` +
      `${tc(2500, 'top', top, para(run(firma, true)) + para(run(t.jmeno)) + para(run(t.email)) + para(run(t.telefon)))}</w:tr></w:tbl>`;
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

  /* ---------- náhled v panelu (HTML) ---------- */
  async function nahledHtml(ds, t) {
    const logoU = await obrazek(ds, ds.json.logo);
    const podpisU = await obrazek(ds, t.podpis);
    const img = (u, alt, cls) => u ? `<img class="${cls}" src="${u}" alt="${esc(alt)}">` : `<span class="chybi">[chybí: ${esc(alt)}]</span>`;
    return `<table class="nahled"><tr><td class="d">${img(logoU, 'logo', 'logo')}</td><td class="d">${img(podpisU, 'podpis', 'podpis')}</td></tr>` +
      `<tr><td>${esc(t.predlozka || 'V')} ${esc(t.mesto || '')} dne ${dnes()}</td>` +
      `<td><b>${esc(t.firma || ds.json.firma || '')}</b><br>${esc(t.jmeno)}<br>${esc(t.email)}<br>${esc(t.telefon)}</td></tr></table>`;
  }

  return { VERZE, esc, dnes, kliceZJmena, kvGet, kvSet, blobToDataURL, dataURLToBlob, nactiZWebu, obrazek, nactiZeSlozky, zapisSoubor, souborPodleCesty, sestavOoxml, nahledHtml };
})();
