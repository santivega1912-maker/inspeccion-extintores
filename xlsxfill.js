// Escribe inspecciones en la hoja REGISTRO de la herramienta de Excel, editando el XML
// directamente para no perder formatos, fórmulas ni hojas.
(function (root) {
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const COLS = { fecha: 'I', v: ['J', 'K', 'L', 'M', 'N'], vig: 'O', obs: 'Q', fotoId: 'R', fotos: ['S', 'T', 'U', 'V', 'W', 'X'] };
  // Recorrido (hallazgos generales): clave en Z, fecha en AF, resultado en AG, ruta de foto en AH
  const REC = { key: 'Z', fecha: 'AF', val: 'AG', foto: 'AH' };
  // Tipo instalado y capacidad de la etiqueta (Selección automática)
  const TIPO = { tipo: 'AJ', cap: 'AK' };
  const colName = n => { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
  const xesc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  // Hoja simple de solo valores (para el detalle de Selección y Recorrido)
  function sheetXml(sh) {
    const cell = (v, r, c) => { const ref = colName(c) + r;
      if (v == null || v === '') return '';
      if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
      return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`; };
    const all = [...(sh.title ? [[sh.title]] : []), ...(sh.note ? [[sh.note]] : []), ...(sh.title || sh.note ? [[]] : []), sh.header, ...sh.rows];
    const hr = all.indexOf(sh.header) + 1;
    const rows = all.map((r, i) => `<row r="${i + 1}">${r.map((v, j) => cell(v, i + 1, j + 1)).join('')}</row>`).join('');
    const cols = (sh.widths || []).map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
    const last = colName(sh.header.length) + Math.max(hr, all.length);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS_R}">` +
      `<dimension ref="A1:${last}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="${hr}" topLeftCell="A${hr + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="15"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${rows}</sheetData>` +
      `<autoFilter ref="A${hr}:${last}"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
  }
  const colNum = c => c.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const refCol = ref => ref.replace(/\d+/g, '');
  const serial = iso => { const [y, m, d] = iso.split('-').map(Number); return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5; };
  const q = s => String(s).replace(/"/g, '""');

  async function fillWorkbook(data, records, lib, opts = {}) {
    const { JSZip, DOMParser, XMLSerializer } = lib;
    const zip = await JSZip.loadAsync(data);
    const parse = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml');
    const ser = d => new XMLSerializer().serializeToString(d);

    // localizar la hoja REGISTRO
    const wbDoc = await parse('xl/workbook.xml');
    const sheets = Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet'));
    const reg = sheets.find(s => s.getAttribute('name').trim().toUpperCase() === 'REGISTRO');
    if (!reg) throw new Error('El archivo no tiene la hoja REGISTRO. Use la herramienta de inspección de extintores.');
    const rid = reg.getAttributeNS(NS_R, 'id') || reg.getAttribute('r:id');
    const rels = await parse('xl/_rels/workbook.xml.rels');
    const rel = Array.from(rels.getElementsByTagNameNS('*', 'Relationship')).find(r => r.getAttribute('Id') === rid);
    let target = rel.getAttribute('Target');
    const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    const doc = await parse(path);
    const ns = doc.documentElement.namespaceURI;
    const sheetData = doc.getElementsByTagNameNS(ns, 'sheetData')[0];
    const rows = new Map();
    for (const r of Array.from(sheetData.getElementsByTagNameNS(ns, 'row'))) rows.set(+r.getAttribute('r'), r);

    // shared strings para leer la columna A si Excel la guardó como texto
    let shared = null;
    if (zip.file('xl/sharedStrings.xml')) {
      const ss = await parse('xl/sharedStrings.xml');
      shared = Array.from(ss.getElementsByTagNameNS('*', 'si')).map(si => Array.from(si.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join(''));
    }
    const cellOf = (row, col, create) => {
      const ref = col + row.getAttribute('r');
      let after = null;
      for (const c of Array.from(row.getElementsByTagNameNS(ns, 'c'))) {
        const r = c.getAttribute('r');
        if (r === ref) return c;
        if (colNum(refCol(r)) > colNum(col) && !after) after = c;
      }
      if (!create) return null;
      const c = doc.createElementNS(ns, 'c'); c.setAttribute('r', ref);
      row.insertBefore(c, after);
      return c;
    };
    const readVal = c => {
      if (!c) return null;
      const v = c.getElementsByTagNameNS(ns, 'v')[0];
      if (c.getAttribute('t') === 's' && shared && v) return shared[+v.textContent];
      if (c.getAttribute('t') === 'inlineStr') return c.textContent;
      return v ? v.textContent : null;
    };
    // mapa ID -> fila
    const idRow = new Map();
    for (const [n, row] of rows) {
      if (n < 8) continue;
      const v = readVal(cellOf(row, 'A', false));
      if (v != null && /^\d+$/.test(String(v).trim())) idRow.set(+v, row);
    }
    const recRow = new Map();
    for (const [n, row] of rows) {
      if (n < 8) continue;
      const k = readVal(cellOf(row, REC.key, false));
      if (k != null && String(k).trim()) recRow.set(String(k).trim(), row);
    }
    const clear = c => { while (c.firstChild) c.removeChild(c.firstChild); c.removeAttribute('t'); };
    const put = (row, col, val) => {
      const c = cellOf(row, col, true); clear(c);
      if (val == null || val === '') return;
      if (typeof val === 'number') { const v = doc.createElementNS(ns, 'v'); v.textContent = String(val); c.appendChild(v); return; }
      if (typeof val === 'object' && val.f) {
        c.setAttribute('t', 'str');
        const f = doc.createElementNS(ns, 'f'); f.textContent = val.f; c.appendChild(f);
        const v = doc.createElementNS(ns, 'v'); v.textContent = val.text; c.appendChild(v); return;
      }
      c.setAttribute('t', 'inlineStr');
      const is = doc.createElementNS(ns, 'is'), t = doc.createElementNS(ns, 't');
      t.setAttribute('xml:space', 'preserve'); t.textContent = String(val);
      is.appendChild(t); c.appendChild(is);
    };
    // Hipervínculos nativos de celda hacia las fotos (no fórmulas HYPERLINK, que Excel no abre
    // cuando otra hoja toma ese texto con INDEX). Las rutas son relativas a la carpeta del Excel.
    const RNS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const HL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
    const relsPath = path.replace(/([^/]+)$/, '_rels/$1.rels');
    const hadRels = !!zip.file(relsPath);
    const sRels = hadRels ? await parse(relsPath)
      : new DOMParser().parseFromString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RNS}"></Relationships>`, 'application/xml');
    const relList = () => Array.from(sRels.getElementsByTagNameNS('*', 'Relationship'));
    const relIds = new Set(relList().map(r => r.getAttribute('Id')));
    let relN = 0;
    const newRid = () => { let id; do { id = 'rIdFoto' + (++relN); } while (relIds.has(id)); relIds.add(id); return id; };
    let hls = doc.getElementsByTagNameNS(ns, 'hyperlinks')[0] || null;
    const hlByRef = new Map();
    if (hls) for (const h of Array.from(hls.getElementsByTagNameNS(ns, 'hyperlink'))) hlByRef.set(h.getAttribute('ref'), h);
    const AFTER = ['printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors',
      'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'];
    const enc = p => p.split('/').map(encodeURIComponent).join('/');
    let linksTouched = false;
    const setLink = (ref, foto) => {
      const old = hlByRef.get(ref);
      if (old) {
        const id = old.getAttributeNS(NS_R, 'id') || old.getAttribute('r:id');
        const rel = relList().find(r => r.getAttribute('Id') === id);
        if (rel) rel.parentNode.removeChild(rel);
        old.parentNode.removeChild(old); hlByRef.delete(ref); linksTouched = true;
      }
      if (!foto) return;
      if (!hls) {
        hls = doc.createElementNS(ns, 'hyperlinks');
        const after = AFTER.map(n => doc.getElementsByTagNameNS(ns, n)[0]).find(Boolean) || null;
        doc.documentElement.insertBefore(hls, after);
      }
      const id = newRid(), rel = sRels.createElementNS(RNS, 'Relationship');
      rel.setAttribute('Id', id); rel.setAttribute('Type', HL_TYPE); rel.setAttribute('Target', enc(foto)); rel.setAttribute('TargetMode', 'External');
      sRels.documentElement.appendChild(rel);
      const h = doc.createElementNS(ns, 'hyperlink'); h.setAttribute('ref', ref); h.setAttributeNS(NS_R, 'r:id', id);
      hls.appendChild(h); hlByRef.set(ref, h); linksTouched = true;
    };
    const putL = (row, col, val, foto) => { put(row, col, val); setLink(col + row.getAttribute('r'), val == null || val === '' ? null : foto); };
    // Convierte los vínculos hechos con fórmula HYPERLINK por versiones anteriores
    const LEG = /^HYPERLINK\("((?:[^"]|"")*)","((?:[^"]|"")*)"\)$/;
    let legacy = 0;
    for (const [n, row] of rows) {
      if (n < 8) continue;
      for (const col of [...COLS.v, COLS.vig, REC.val]) {
        const c = cellOf(row, col, false); if (!c) continue;
        const f = c.getElementsByTagNameNS(ns, 'f')[0]; if (!f) continue;
        const m = LEG.exec(f.textContent.trim()); if (!m) continue;
        putL(row, col, m[2].replace(/""/g, '"'), m[1].replace(/""/g, '"')); legacy++;
      }
    }

    if (opts.clearAll) for (const row of idRow.values())
      for (const col of [COLS.fecha, ...COLS.v, COLS.vig, COLS.obs, COLS.fotoId, ...COLS.fotos, TIPO.tipo, TIPO.cap]) { const c = cellOf(row, col, false); if (c) clear(c); setLink(col + row.getAttribute('r'), null); }
    if (opts.clearAll) for (const row of recRow.values())
      for (const col of [REC.fecha, REC.val, REC.foto]) { const c = cellOf(row, col, false); if (c) clear(c); setLink(col + row.getAttribute('r'), null); }
    let written = 0; const missing = [], skipped = [];
    for (const r of records) {
      const row = idRow.get(r.id);
      if (!row) { missing.push(r.id); continue; }
      const prev = Number(readVal(cellOf(row, COLS.fecha, false)));
      if (r.fecha && prev && serial(r.fecha) < prev) { skipped.push(r.id); continue; }
      put(row, COLS.fecha, r.fecha ? serial(r.fecha) : null);
      r.v.forEach((x, i) => putL(row, COLS.v[i], x.ok ? 'OK' : (x.txt || ''), x.ok ? null : x.foto));
      if (r.vig.txt) putL(row, COLS.vig, r.vig.txt, r.vig.foto);
      else putL(row, COLS.vig, r.vig.date ? serial(r.vig.date) : null, r.vig.foto);
      put(row, COLS.obs, r.obs || null);
      put(row, COLS.fotoId, r.fotoId || null);
      r.v.forEach((x, i) => put(row, COLS.fotos[i], !x.ok && x.foto ? x.foto : null));
      put(row, COLS.fotos[5], r.vig.foto || null);
      if (opts.tipos) { put(row, TIPO.tipo, r.tipo || null); put(row, TIPO.cap, r.cap || null); }
      written++;
    }
    const recMissing = [], recSkipped = [];
    for (const r of opts.recorrido || []) {
      const row = recRow.get(r.key);
      if (!row) { recMissing.push(r.key); continue; }
      const prev = Number(readVal(cellOf(row, REC.fecha, false)));
      if (r.fecha && prev && serial(r.fecha) < prev) { recSkipped.push(r.key); continue; }
      put(row, REC.fecha, r.fecha ? serial(r.fecha) : null);
      putL(row, REC.val, r.ok ? 'OK' : (r.txt || ''), r.ok ? null : r.foto);
      put(row, REC.foto, !r.ok && r.foto ? r.foto : null);
    }
    if (opts.tipos && rows.get(7)) { put(rows.get(7), TIPO.tipo, 'TIPO INSTALADO'); put(rows.get(7), TIPO.cap, 'CAPACIDAD EN LA ETIQUETA'); }
    if (hls && !hls.getElementsByTagNameNS(ns, 'hyperlink').length) { hls.parentNode.removeChild(hls); hls = null; }
    zip.file(path, ser(doc));
    if (linksTouched || hadRels) {
      if (relList().length) zip.file(relsPath, ser(sRels)); else if (hadRels) zip.remove(relsPath);
      const ct = await parse('[Content_Types].xml');
      if (!Array.from(ct.getElementsByTagNameNS('*', 'Default')).some(d => d.getAttribute('Extension') === 'rels')) {
        const d = ct.createElementNS(ct.documentElement.namespaceURI, 'Default');
        d.setAttribute('Extension', 'rels'); d.setAttribute('ContentType', 'application/vnd.openxmlformats-package.relationships+xml');
        ct.documentElement.insertBefore(d, ct.documentElement.firstChild); zip.file('[Content_Types].xml', ser(ct));
      }
    }

    // hojas de detalle (se reemplazan si ya existen)
    let ctDoc = null;
    for (const sh of opts.sheets || []) {
      const xml = sheetXml(sh);
      const ex = Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet')).find(x => x.getAttribute('name') === sh.name);
      if (ex) {
        const id = ex.getAttributeNS(NS_R, 'id') || ex.getAttribute('r:id');
        const t = Array.from(rels.getElementsByTagNameNS('*', 'Relationship')).find(r => r.getAttribute('Id') === id).getAttribute('Target');
        zip.file(t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, ''), xml); continue;
      }
      let n = 1; while (zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
      zip.file(`xl/worksheets/sheet${n}.xml`, xml);
      const rl = Array.from(rels.getElementsByTagNameNS('*', 'Relationship'));
      let k = rl.length + 1; while (rl.some(r => r.getAttribute('Id') === 'rId' + k)) k++;
      const rel = rels.createElementNS(rels.documentElement.namespaceURI, 'Relationship');
      rel.setAttribute('Id', 'rId' + k); rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'); rel.setAttribute('Target', `worksheets/sheet${n}.xml`);
      rels.documentElement.appendChild(rel);
      const shs = wbDoc.getElementsByTagNameNS('*', 'sheets')[0];
      const maxId = Math.max(0, ...Array.from(shs.getElementsByTagNameNS('*', 'sheet')).map(x => +x.getAttribute('sheetId') || 0));
      const el = wbDoc.createElementNS(wbDoc.documentElement.namespaceURI, 'sheet');
      el.setAttribute('name', sh.name); el.setAttribute('sheetId', String(maxId + 1)); el.setAttributeNS(NS_R, 'r:id', 'rId' + k);
      shs.appendChild(el);
      ctDoc = ctDoc || await parse('[Content_Types].xml');
      const o = ctDoc.createElementNS(ctDoc.documentElement.namespaceURI, 'Override');
      o.setAttribute('PartName', `/xl/worksheets/sheet${n}.xml`); o.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
      ctDoc.documentElement.appendChild(o);
    }
    if (ctDoc) { zip.file('[Content_Types].xml', ser(ctDoc)); zip.file('xl/_rels/workbook.xml.rels', ser(rels)); }

    // que Excel recalcule todo al abrir
    let calc = wbDoc.getElementsByTagNameNS('*', 'calcPr')[0];
    if (!calc) {
      calc = wbDoc.createElementNS(wbDoc.documentElement.namespaceURI, 'calcPr');
      const anchor = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst']
        .map(n => wbDoc.getElementsByTagNameNS('*', n)[0]).find(Boolean) || null;
      wbDoc.documentElement.insertBefore(calc, anchor);
    }
    calc.setAttribute('fullCalcOnLoad', '1');
    zip.file('xl/workbook.xml', ser(wbDoc));
    if (zip.file('xl/calcChain.xml')) {
      zip.remove('xl/calcChain.xml');
      const ct = await parse('[Content_Types].xml');
      for (const o of Array.from(ct.getElementsByTagNameNS('*', 'Override'))) if (o.getAttribute('PartName') === '/xl/calcChain.xml') o.parentNode.removeChild(o);
      zip.file('[Content_Types].xml', ser(ct));
      for (const r of Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))) if (/calcChain/.test(r.getAttribute('Type'))) r.parentNode.removeChild(r);
      zip.file('xl/_rels/workbook.xml.rels', ser(rels));
    }
    return { written, missing, skipped, recMissing, recSkipped, recRows: recRow.size, legacy, links: hlByRef.size, zip };
  }

  // Lee la lista de extintores de la hoja REGISTRO (columnas A a G desde la fila 8)
  async function readList(data, lib) {
    const { JSZip, DOMParser } = lib;
    const zip = await JSZip.loadAsync(data);
    const parse = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml');
    const wbDoc = await parse('xl/workbook.xml');
    const reg = Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet')).find(s => s.getAttribute('name').trim().toUpperCase() === 'REGISTRO');
    if (!reg) throw new Error('El archivo no tiene la hoja REGISTRO. Elige la herramienta de inspección de extintores.');
    const rid = reg.getAttributeNS(NS_R, 'id') || reg.getAttribute('r:id');
    const rels = await parse('xl/_rels/workbook.xml.rels');
    const target = Array.from(rels.getElementsByTagNameNS('*', 'Relationship')).find(r => r.getAttribute('Id') === rid).getAttribute('Target');
    const doc = await parse(target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, ''));
    let shared = [];
    if (zip.file('xl/sharedStrings.xml')) {
      const ss = await parse('xl/sharedStrings.xml');
      shared = Array.from(ss.getElementsByTagNameNS('*', 'si')).map(si => Array.from(si.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join(''));
    }
    const val = c => {
      const t = c.getAttribute('t'), v = c.getElementsByTagNameNS('*', 'v')[0];
      if (t === 's') return v ? shared[+v.textContent] : '';
      if (t === 'inlineStr') return c.textContent;
      if (t === 'str') return v ? v.textContent : '';
      return v ? +v.textContent : null;
    };
    const ext = [], zones = {}, rec = [];
    for (const row of Array.from(doc.getElementsByTagNameNS('*', 'row'))) {
      if (+row.getAttribute('r') < 8) continue;
      const o = {};
      for (const c of Array.from(row.getElementsByTagNameNS('*', 'c'))) { const col = refCol(c.getAttribute('r')); if (['A','B','C','D','E','F','G','Z','AA','AB','AD','AE'].includes(col)) o[col] = val(c); }
      if (o.Z != null && String(o.Z).trim() && typeof o.AB === 'number')
        rec.push({ key: String(o.Z).trim(), code: String(o.AA ?? '').trim(), zone: o.AB, bn: o.AD === '' || o.AD == null ? '' : o.AD, name: String(o.AE ?? '').trim() });
      if (typeof o.A !== 'number' || !o.G) continue;
      const bn = typeof o.D === 'number' ? o.D : String(o.D ?? 'X').trim();
      ext.push({ id: o.A, zone: +o.B, bn, area: String(o.E ?? '').trim(), num: o.F, code: String(o.G).trim() });
      zones[+o.B] = String(o.C ?? '').trim();
    }
    if (!ext.length) throw new Error('No se encontraron extintores en la hoja REGISTRO.');
    return { ext, zones, rec };
  }
  const api = { fillWorkbook, readList };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.XlsxFill = api;
})(this);
