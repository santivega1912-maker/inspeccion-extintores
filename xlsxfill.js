// Escribe inspecciones en la hoja REGISTRO de la herramienta de Excel, editando el XML
// directamente para no perder formatos, fórmulas ni hojas.
(function (root) {
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const colName = n => { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };
  const COLS0 = { fecha: 'I', v: ['J', 'K', 'L', 'M', 'N'], vig: 'O', obs: 'Q', fotoId: 'R', fotos: ['S', 'T', 'U', 'V', 'W', 'X'] };
  // Recorrido (hallazgos generales): clave en Z, fecha en AF, resultado en AG, ruta de foto en AH
  const REC0 = { key: 'Z', code: 'AA', zone: 'AB', bn: 'AD', name: 'AE', fecha: 'AF', val: 'AG', foto: 'AH' };
  // Tipo instalado y capacidad de la etiqueta (Selección automática)
  const TIPO0 = { tipo: 'AJ', cap: 'AK' };
  // Columnas de REGISTRO según los encabezados de la fila 7 (las versiones viejas del Excel usan las de arriba)
  let COLS = COLS0, REC = REC0, TIPO = TIPO0, TIPO_IN = false;
  function layout(head) {
    const norm = t => String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().replace(/\s+/g, ' ').trim();
    const cols = Object.entries(head).map(([c, t]) => [c, norm(t)]).sort((a, b) => colNum(a[0]) - colNum(b[0]));
    const find = (re, after) => { const x = cols.find(([c, t]) => re.test(t) && (!after || colNum(c) > colNum(after))); return x ? x[0] : null; };
    const key = find(/^CLAVE$/);
    const c = { fecha: find(/^FECHA INSPECCION/), v: [/^1\. UBICACION/, /^2\. ALTURA/, /^3\. SELECCION/, /^4\. MARCACION/, /^5\. ESTADO FISICO/].map(r => find(r)),
      vig: find(/^6\. VIGENCIA/), obs: find(/^OBSERVACIONES/), fotoId: find(/^RUTA FOTO ID/), fotos: [1, 2, 3, 4, 5, 6].map(n => find(new RegExp('^RUTA FOTO V' + n + '$'))) };
    COLS = c.fecha && c.v.every(Boolean) && c.vig && c.obs && c.fotoId && c.fotos.every(Boolean) && (!key || colNum(c.fecha) < colNum(key)) ? c : COLS0;
    if (key) { const k = colNum(key);
      REC = { key, code: colName(k + 1), zone: colName(k + 2), bn: colName(k + 4), name: colName(k + 5), fecha: find(/^FECHA INSPECCION/, key) || colName(k + 6), val: find(/^7\. RECORRIDO/) || colName(k + 7), foto: find(/^RUTA FOTO RECORRIDO/) || colName(k + 8) };
    } else REC = REC0;
    const t = find(/^TIPO INSTALADO/), cp = find(/^CAPACIDAD/);
    TIPO = t && cp ? { tipo: t, cap: cp } : TIPO0;
    TIPO_IN = !!(t && cp && (!key || colNum(t) < colNum(key)));
  }
  const headOf = (cells, val) => { const h = {}; for (const c of cells) { const v = val(c); if (v != null && v !== '') h[refCol(c.getAttribute('r'))] = v; } return h; };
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
  let lib0 = null;


  // Formato condicional: subrayado solo donde hay ruta de foto. En las hojas de zona, la regla que subraya
  // los hallazgos se divide en dos: hallazgo (rojo, sin subrayar) y hallazgo con foto (subrayado).
  async function linkLook(zip, wbDoc, rels, parse, ser) {
    if (!zip.file('xl/styles.xml')) return;
    const st = await parse('xl/styles.xml'), sns = st.documentElement.namespaceURI;
    let dxfs = st.getElementsByTagNameNS(sns, 'dxfs')[0];
    if (!dxfs) { dxfs = st.createElementNS(sns, 'dxfs'); const after = ['tableStyles', 'colors', 'extLst'].map(n => st.getElementsByTagNameNS(sns, n)[0]).find(Boolean) || null; st.documentElement.insertBefore(dxfs, after); }
    const list = () => Array.from(dxfs.getElementsByTagNameNS(sns, 'dxf'));
    const addDxf = xml => { const d = new lib0.DOMParser().parseFromString(`<dxf xmlns="${sns}">${xml}</dxf>`, 'application/xml').documentElement;
      const n = st.importNode ? st.importNode(d, true) : d; dxfs.appendChild(n); dxfs.setAttribute('count', String(list().length)); return list().length - 1; };
    const hasU = i => { const d = list()[i]; return !!d && d.getElementsByTagNameNS(sns, 'u').length > 0; };
    const twin = new Map();
    const noU = i => { if (twin.has(i)) return twin.get(i); const c = list()[i].cloneNode(true); for (const u of Array.from(c.getElementsByTagNameNS(sns, 'u'))) u.parentNode.removeChild(u);
      dxfs.appendChild(c); dxfs.setAttribute('count', String(list().length)); twin.set(i, list().length - 1); return list().length - 1; };
    let U = -1, UB = -1;
    const dU = () => U >= 0 ? U : (U = addDxf('<font><u val="single"/></font>'));
    const dU_B = () => UB >= 0 ? UB : (UB = addDxf('<font><u val="single"/><color rgb="FF0563C1"/></font>'));
    let touched = false;
    const relMap = {}; for (const r of Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    // primer argumento de HYPERLINK( ... ) en una fórmula
    const hlArg = f => { const i = f.indexOf('HYPERLINK('); if (i < 0) return null; let d = 0, q = false;
      for (let j = i + 10; j < f.length; j++) { const ch = f[j]; if (ch === '"') q = !q; if (q) continue;
        if (ch === '(') d++; else if (ch === ')') { if (!d) return null; d--; } else if (ch === ',' && !d) return f.slice(i + 10, j); } return null; };
    const relCols = f => f.replace(/(!)\$([A-Z]{1,3})\$(\d+):\$([A-Z]{1,3})\$(\d+)/, '$1$2$$$3:$4$$$5');
    for (const sh of Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet'))) {
      const t = relMap[sh.getAttributeNS(NS_R, 'id') || sh.getAttribute('r:id')]; if (!t) continue;
      const path = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      if (!zip.file(path)) continue;
      const doc = await parse(path), ns = doc.documentElement.namespaceURI;
      const isReg = sh.getAttribute('name').trim().toUpperCase() === 'REGISTRO';
      const cfs = Array.from(doc.getElementsByTagNameNS(ns, 'conditionalFormatting'));
      const have = new Set(cfs.flatMap(c => Array.from(c.getElementsByTagNameNS(ns, 'formula')).map(f => c.getAttribute('sqref') + '|' + f.textContent)));
      let prio = Math.max(0, ...Array.from(doc.getElementsByTagNameNS(ns, 'cfRule')).map(r => +r.getAttribute('priority') || 0));
      const fx = new Map();
      if (!isReg) for (const c of Array.from(doc.getElementsByTagNameNS(ns, 'c'))) { const f = c.getElementsByTagNameNS(ns, 'f')[0]; if (f && f.textContent.includes('HYPERLINK(')) fx.set(c.getAttribute('r'), f.textContent); }
      if (!isReg && !fx.size) continue;
      const add = [];
      const rule = (sqref, formula, dxf) => { if (have.has(sqref + '|' + formula)) return; have.add(sqref + '|' + formula); add.push({ sqref, formula, dxf: typeof dxf === 'function' ? dxf() : dxf }); };
      const covered = new Set();
      const cellsOf = sq => { const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(sq.split(' ')[0]); if (!m) return [];
        const out = [], c1 = colNum(m[1]), c2 = colNum(m[3] || m[1]); for (let r = +m[2]; r <= +(m[4] || m[2]); r++) for (let c = c1; c <= c2; c++) out.push(colName(c) + r); return out; };
      if (isReg) {
        const v0 = COLS.v[0], v4 = COLS.v[4], p0 = COLS.fotos[0];
        rule(`${v0}8:${v4}400`, `AND(${v0}8<>"",${p0}8<>"")`, dU); rule(`${REC.val}8:${REC.val}400`, `AND(${REC.val}8<>"",${REC.foto}8<>"")`, dU);
        rule(`${COLS.vig}8:${COLS.vig}400`, `AND(${COLS.vig}8<>"",${COLS.fotos[5]}8<>"")`, dU_B()); rule('H8:H400', `$${COLS.fotoId}8<>""`, dU_B());
      } else {
        for (const cf of cfs) {
          const sq = cf.getAttribute('sqref') || '', top = sq.split(' ')[0].split(':')[0];
          for (const r of Array.from(cf.getElementsByTagNameNS(ns, 'cfRule'))) {
            const id = +r.getAttribute('dxfId'); if (!hasU(id)) continue;
            const arg = fx.has(top) && hlArg(fx.get(top)); if (!arg) continue;
            const fe = r.getElementsByTagNameNS(ns, 'formula')[0]; if (!fe) continue;
            if (fe.textContent.includes(arg) || fe.textContent.includes(relCols(arg))) { cellsOf(sq).forEach(x => covered.add(x)); continue; }
            r.setAttribute('dxfId', String(noU(id))); touched = true;
            rule(sq, `AND(${fe.textContent},${sq.includes(':') ? relCols(arg) : arg}<>"")`, id);
            cellsOf(sq).forEach(x => covered.add(x));
          }
        }
        // las demás celdas con HYPERLINK (foto de identificación, vigencia): subrayadas solo si hay foto
        const byCol = new Map();
        for (const [ref, f] of fx) { if (covered.has(ref)) continue; const col = refCol(ref), row = +ref.slice(col.length); if (!byCol.has(col)) byCol.set(col, []); byCol.get(col).push({ row, f }); }
        for (const [col, cells] of byCol) {
          cells.sort((a, b) => a.row - b.row);
          let run = [cells[0]];
          const flush = () => { const a = hlArg(run[0].f); if (a) rule(run.length > 1 ? `${col}${run[0].row}:${col}${run[run.length - 1].row}` : col + run[0].row, `${a}<>""`, dU_B); };
          for (const c of cells.slice(1)) { const prev = run[run.length - 1];
            if (c.row === prev.row + 1 && c.f.replace(/\d+/g, '#') === prev.f.replace(/\d+/g, '#')) run.push(c); else { flush(); run = [c]; } }
          flush();
        }
      }
      if (!add.length && !touched) continue;
      const lastCf = cfs[cfs.length - 1];
      const before = lastCf ? lastCf.nextSibling : (['dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'drawing', 'legacyDrawing', 'tableParts', 'extLst'].map(n => doc.getElementsByTagNameNS(ns, n)[0]).find(Boolean) || null);
      for (const a of add) {
        const cf = doc.createElementNS(ns, 'conditionalFormatting'); cf.setAttribute('sqref', a.sqref);
        const r = doc.createElementNS(ns, 'cfRule'); r.setAttribute('type', 'expression'); r.setAttribute('priority', String(++prio)); r.setAttribute('dxfId', String(a.dxf));
        const fe = doc.createElementNS(ns, 'formula'); fe.textContent = a.formula; r.appendChild(fe); cf.appendChild(r);
        doc.documentElement.insertBefore(cf, before);
      }
      zip.file(path, ser(doc)); touched = true;
    }
    if (touched) zip.file('xl/styles.xml', ser(st));
  }

  async function fillWorkbook(data, records, lib, opts = {}) {
    lib0 = lib;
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
    layout(rows.get(7) ? headOf(Array.from(rows.get(7).getElementsByTagNameNS(ns, 'c')), readVal) : {});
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
    if (opts.tipos && rows.get(7) && !TIPO_IN) { put(rows.get(7), TIPO.tipo, 'TIPO INSTALADO'); put(rows.get(7), TIPO.cap, 'CAPACIDAD EN LA ETIQUETA'); }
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

    // Que solo parezcan vínculo los hallazgos y fotos que sí tienen foto
    await linkLook(zip, wbDoc, rels, parse, ser);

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
    const r7 = Array.from(doc.getElementsByTagNameNS('*', 'row')).find(r => +r.getAttribute('r') === 7);
    layout(r7 ? headOf(Array.from(r7.getElementsByTagNameNS('*', 'c')), val) : {});
    for (const row of Array.from(doc.getElementsByTagNameNS('*', 'row'))) {
      if (+row.getAttribute('r') < 8) continue;
      const o = {};
      const want = ['A', 'B', 'C', 'D', 'E', 'F', 'G', REC.key, REC.code, REC.zone, REC.bn, REC.name];
      for (const c of Array.from(row.getElementsByTagNameNS('*', 'c'))) { const col = refCol(c.getAttribute('r')); if (want.includes(col)) o[col] = val(c); }
      const K = o[REC.key], Z = o[REC.zone], BN = o[REC.bn];
      if (K != null && String(K).trim() && typeof Z === 'number')
        rec.push({ key: String(K).trim(), code: String(o[REC.code] ?? '').trim(), zone: Z, bn: BN === '' || BN == null ? '' : BN, name: String(o[REC.name] ?? '').trim() });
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
