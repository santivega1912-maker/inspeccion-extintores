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
  function sheetXml(sh, st = {}) {
    const all = [...(sh.title ? [[sh.title]] : []), ...(sh.note ? [[sh.note]] : []), ...(sh.title || sh.note ? [[]] : []), sh.header, ...sh.rows];
    const hr = all.indexOf(sh.header) + 1, W = sh.widths || [];
    const sOf = (i, j) => { const x = i + 1 < hr ? (sh.title && i === 0 ? st.title : st.note) : i + 1 === hr ? st.head : (W[j] || 10) <= 16 ? st.bodyC : st.bodyL; return x != null ? ` s="${x}"` : ''; };
    const cell = (v, r, c, s) => { const ref = colName(c) + r;
      if (v == null || v === '') return s && r >= hr ? `<c r="${ref}"${s}/>` : '';
      if (typeof v === 'number') return `<c r="${ref}"${s}><v>${v}</v></c>`;
      return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xesc(v)}</t></is></c>`; };
    const n = sh.header.length;
    const rows = all.map((r, i) => `<row r="${i + 1}">${(i + 1 >= hr ? Array.from({ length: n }, (_, j) => r[j]) : r).map((v, j) => cell(v, i + 1, j + 1, sOf(i, j))).join('')}</row>`).join('');
    // colores: verde OK, amarillo hallazgo, gris pendiente
    let cf = '', pr = 0;
    if (st.dxf && sh.color && sh.rows.length) {
      const r1 = hr + 1, r2 = hr + sh.rows.length, L = { g: ['OK', 'Sí', 'Propio'], y: ['Hallazgo', 'No', 'Sin cubrir', 'No coincide'], n: ['Pendiente', 'Sin verificar', 'Sin dato', 'Falta vecino', 'No requiere', 'Apagado'] };
      const cond = (ref, k) => 'OR(' + L[k].map(v => `${ref}="${v}"`).join(',') + (k === 'g' ? `,LEFT(${ref},5)="Apoyo"` : '') + ')';
      const res = colName(sh.color.result + 1);
      for (const k of ['g', 'y', 'n']) {
        for (const c of sh.color.cells || []) { const C = colName(c + 1); cf += `<conditionalFormatting sqref="${C}${r1}:${C}${r2}"><cfRule type="expression" dxfId="${st.dxf[k]}" priority="${++pr}"><formula>${xesc(cond(C + r1, k))}</formula></cfRule></conditionalFormatting>`; }
        for (const c of [sh.color.result, ...(sh.color.rows || [])]) { const C = colName(c + 1); cf += `<conditionalFormatting sqref="${C}${r1}:${C}${r2}"><cfRule type="expression" dxfId="${st.dxf[k]}" priority="${++pr}"><formula>${xesc(cond('$' + res + r1, k))}</formula></cfRule></conditionalFormatting>`; }
      }
    }
    const cols = (sh.widths || []).map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('');
    const last = colName(sh.header.length) + Math.max(hr, all.length);
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NS_R}">` +
      `<dimension ref="A1:${last}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="${hr}" topLeftCell="A${hr + 1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="15"/>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${rows}</sheetData>` +
      `<autoFilter ref="A${hr}:${last}"/>${cf}<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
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


  /* ---------- formato: estilos de REGISTRO en las hojas de detalle y alto de filas ---------- */
  async function stylesDoc(zip, parse) { return zip.file('xl/styles.xml') ? await parse('xl/styles.xml') : null; }
  function addDxf(st, xml) {
    const sns = st.documentElement.namespaceURI;
    let dxfs = st.getElementsByTagNameNS(sns, 'dxfs')[0];
    if (!dxfs) { dxfs = st.createElementNS(sns, 'dxfs'); const after = ['tableStyles', 'colors', 'extLst'].map(n => st.getElementsByTagNameNS(sns, n)[0]).find(Boolean) || null; st.documentElement.insertBefore(dxfs, after); }
    const d = new lib0.DOMParser().parseFromString(`<dxf xmlns="${sns}">${xml}</dxf>`, 'application/xml').documentElement;
    dxfs.appendChild(st.importNode ? st.importNode(d, true) : d);
    const n = dxfs.getElementsByTagNameNS(sns, 'dxf').length; dxfs.setAttribute('count', String(n)); return n - 1;
  }
  // copia de un estilo de celda con ajuste de texto
  function wrapXf(st, s, cache) {
    if (cache.has(s)) return cache.get(s);
    const sns = st.documentElement.namespaceURI, xfs = st.getElementsByTagNameNS(sns, 'cellXfs')[0];
    const list = Array.from(xfs.getElementsByTagNameNS(sns, 'xf')), x = list[+s || 0];
    if (!x) return s;
    const c = x.cloneNode(true);
    let al = c.getElementsByTagNameNS(sns, 'alignment')[0];
    if (!al) { al = st.createElementNS(sns, 'alignment'); c.insertBefore(al, c.firstChild); }
    al.setAttribute('wrapText', '1'); if (!al.getAttribute('vertical')) al.setAttribute('vertical', 'center');
    c.setAttribute('applyAlignment', '1');
    xfs.appendChild(c); xfs.setAttribute('count', String(list.length + 1));
    cache.set(s, String(list.length)); return String(list.length);
  }
  // estilos de REGISTRO (título B1, nota B2, encabezado A7, cuerpo A8 y E8) y colores para las hojas de detalle
  async function detailStyles(zip, regPath, parse, ser) {
    const st = await stylesDoc(zip, parse); if (!st) return {};
    const doc = await parse(regPath), ns = doc.documentElement.namespaceURI, sOf = {};
    for (const c of Array.from(doc.getElementsByTagNameNS(ns, 'c'))) { const r = c.getAttribute('r'); if (['B1', 'B2', 'A7', 'A8', 'E8'].includes(r)) sOf[r] = c.getAttribute('s'); }
    const cache = new Map();
    const o = { title: sOf.B1, note: sOf.B2 != null ? wrapXf(st, sOf.B2, cache) : undefined, head: sOf.A7, bodyC: sOf.A8, bodyL: sOf.E8,
      dxf: { g: addDxf(st, '<font><color rgb="FF006100"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFC6EFCE"/></patternFill></fill>'),
             y: addDxf(st, '<font><color rgb="FF7F6000"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFEB9C"/></patternFill></fill>'),
             n: addDxf(st, '<font><color rgb="FF404040"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFE7E6E6"/></patternFill></fill>') } };
    zip.file('xl/styles.xml', ser(st));
    return o;
  }
  // ancho aproximado en píxeles de un texto en Arial
  const EM = { narrow: 0.27, mid: 0.36, low: 0.53, wide: 0.84, up: 0.69, upw: 0.86, dig: 0.556 };
  const chW = ch => /[il.,;:'|!¡ ]/.test(ch) ? EM.narrow : /[fjtrI()\-\/]/.test(ch) ? EM.mid : /[mwMW]/.test(ch) ? (ch === ch.toLowerCase() ? EM.wide : EM.upw)
    : /[0-9]/.test(ch) ? EM.dig : /[A-ZÁÉÍÓÚÑÜ]/.test(ch) ? EM.up : EM.low;
  function lines(text, px, size, bold) {
    const k = size * 96 / 72 * (bold ? 1.07 : 1), avail = Math.max(10, px);
    let n = 0;
    for (const para of String(text).split(/\r?\n/)) {
      let cur = 0; n++;
      for (const w of para.split(' ')) {
        const ww = [...w].reduce((a, ch) => a + chW(ch), 0) * k, sp = EM.narrow * k;
        if (cur && cur + sp + ww > avail) { n++; cur = 0; }
        if (!cur && ww > avail) { n += Math.ceil(ww / avail) - 1; cur = ww % avail; } else cur += (cur ? sp : 0) + ww;
      }
    }
    return n;
  }

  // Quita la fórmula HYPERLINK de las celdas que no tienen foto: Excel trata como vínculo toda celda cuya fórmula
  // contiene HYPERLINK, aunque muestre solo el texto. Queda solo donde hay una ruta de foto cargada.
  async function stripLinks(zip, wbDoc, rels, parse, ser, regPath) {
    let shared = [];
    if (zip.file('xl/sharedStrings.xml')) { const ss = await parse('xl/sharedStrings.xml');
      shared = Array.from(ss.getElementsByTagNameNS('*', 'si')).map(si => Array.from(si.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join('')); }
    const valOf = (c, ns) => { const t = c.getAttribute('t'), v = c.getElementsByTagNameNS(ns, 'v')[0];
      if (t === 's') return v ? shared[+v.textContent] || '' : ''; if (t === 'inlineStr') return c.textContent; return v ? v.textContent : ''; };
    const reg = await parse(regPath), rns = reg.documentElement.namespaceURI, regCells = new Map();
    for (const c of Array.from(reg.getElementsByTagNameNS(rns, 'c'))) if (!c.getElementsByTagNameNS(rns, 'f')[0]) regCells.set(c.getAttribute('r'), valOf(c, rns));
    const idx = new Map();
    const find = (col, key) => { if (!idx.has(col)) { const m = new Map(); for (const [r, v] of regCells) { const cc = refCol(r); if (cc === col && v !== '') m.set(String(v).trim(), r.slice(cc.length)); } idx.set(col, m); } return idx.get(col).get(String(key).trim()); };
    const ONE = /^INDEX\(REGISTRO!\$?([A-Z]+)\$?8:\$?[A-Z]+\$?\d+,\s*MATCH\(\$?([A-Z]+)\$?(\d+),\s*REGISTRO!\$?([A-Z]+)\$?8:\$?[A-Z]+\$?\d+,\s*0\)\)$/;
    const args = (f, i) => { const out = []; let d = 0, q = false, st = i;
      for (let j = i; j < f.length; j++) { const ch = f[j]; if (ch === '"') q = !q; if (q) continue;
        if (ch === '(') d++; else if (ch === ')') { if (!d) { out.push(f.slice(st, j)); return { out, end: j }; } d--; } else if (ch === ',' && !d) { out.push(f.slice(st, j)); st = j + 1; } }
      return null; };
    const relMap = {}; for (const r of Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    let n = 0;
    for (const sh of Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet'))) {
      const t = relMap[sh.getAttributeNS(NS_R, 'id') || sh.getAttribute('r:id')]; if (!t) continue;
      const path = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      if (!zip.file(path)) continue;
      const isReg = path === regPath, doc = isReg ? reg : await parse(path), ns = doc.documentElement.namespaceURI;
      const cells = Array.from(doc.getElementsByTagNameNS(ns, 'c')), own = new Map();
      let changed = false;
      for (const c of cells) {
        const fe = c.getElementsByTagNameNS(ns, 'f')[0]; if (!fe || !fe.textContent.includes('HYPERLINK(')) continue;
        if (!own.size) for (const x of cells) own.set(x.getAttribute('r'), valOf(x, ns));
        let f = fe.textContent, i;
        while ((i = f.indexOf('HYPERLINK(')) >= 0) {
          const a = args(f, i + 10); if (!a || a.out.length < 1) break;
          const p = a.out[0].trim(); let foto = '';
          const m = ONE.exec(p);
          if (m) { const key = own.get(m[2] + m[3]) ?? '', rr = key !== '' && find(m[4], key); foto = rr ? regCells.get(m[1] + rr) || '' : ''; }
          else if (isReg && /^\$?[A-Z]+\$?\d+$/.test(p)) foto = regCells.get(p.replace(/\$/g, '')) || '';
          else break;                          // no se sabe a qué apunta: se deja igual
          if (foto) { f = f.slice(0, i) + '\u0000' + f.slice(i + 9); continue; }   // con foto: se conserva
          f = f.slice(0, i) + (a.out[1] != null ? a.out[1].trim() : '""') + f.slice(a.end + 1);
        }
        f = f.replace(/\u0000/g, 'HYPERLINK');
        if (f !== fe.textContent) {
          fe.textContent = f; changed = true; n++;
        }
      }
      if (changed) zip.file(path, ser(doc));
    }
    return n;
  }

  async function fitRows(zip, wbDoc, rels, parse, ser, regPath) {
    const st = await stylesDoc(zip, parse); if (!st) return;
    const sns = st.documentElement.namespaceURI;
    const fonts = Array.from(st.getElementsByTagNameNS(sns, 'fonts')[0].getElementsByTagNameNS(sns, 'font')).map(f => {
      const sz = f.getElementsByTagNameNS(sns, 'sz')[0], b = f.getElementsByTagNameNS(sns, 'b')[0];
      return { size: sz ? +sz.getAttribute('val') : 11, bold: !!b && b.getAttribute('val') !== '0' && b.getAttribute('val') !== 'false' }; });
    const xfList = () => Array.from(st.getElementsByTagNameNS(sns, 'cellXfs')[0].getElementsByTagNameNS(sns, 'xf'));
    const xfInfo = new Map();
    const info = s => { s = +s || 0; if (xfInfo.has(s)) return xfInfo.get(s); const x = xfList()[s];
      const al = x && x.getElementsByTagNameNS(sns, 'alignment')[0], w = al && al.getAttribute('wrapText');
      const o = { wrap: w === '1' || w === 'true', ...(fonts[x ? +x.getAttribute('fontId') || 0 : 0] || { size: 11, bold: false }) }; xfInfo.set(s, o); return o; };
    const cache = new Map();
    let shared = [];
    if (zip.file('xl/sharedStrings.xml')) { const ss = await parse('xl/sharedStrings.xml');
      shared = Array.from(ss.getElementsByTagNameNS('*', 'si')).map(si => Array.from(si.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join('')); }
    const valOf = (c, ns) => { const t = c.getAttribute('t'), v = c.getElementsByTagNameNS(ns, 'v')[0];
      if (t === 's') return v ? shared[+v.textContent] || '' : ''; if (t === 'inlineStr') return c.textContent;
      if (t === 'str' || t === 'b' || t === 'e') return v ? v.textContent : ''; return v ? (v.textContent.length > 10 ? v.textContent.slice(0, 10) : v.textContent) : ''; };
    // REGISTRO como tabla para resolver las fórmulas INDEX(REGISTRO!...;MATCH(...)) de las otras hojas
    const reg = await parse(regPath), rns = reg.documentElement.namespaceURI, regCells = new Map();
    for (const c of Array.from(reg.getElementsByTagNameNS(rns, 'c'))) regCells.set(c.getAttribute('r'), valOf(c, rns));
    const regIdx = new Map();
    const regFind = (col, key) => { if (!regIdx.has(col)) { const m = new Map(); for (const [r, v] of regCells) { const cc = refCol(r); if (cc === col && v !== '') m.set(String(v).trim(), r.slice(cc.length)); } regIdx.set(col, m); }
      return regIdx.get(col).get(String(key).trim()); };
    const IDX = /INDEX\(REGISTRO!\$?([A-Z]+)\$?8:\$?[A-Z]+\$?\d+,\s*MATCH\(\$?([A-Z]+)\$?(\d+),\s*REGISTRO!\$?([A-Z]+)\$?8/;
    const IDXG = new RegExp(IDX.source, 'g');
    const relMap = {}; for (const r of Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    let touched = false;
    for (const sh of Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet'))) {
      const t = relMap[sh.getAttributeNS(NS_R, 'id') || sh.getAttribute('r:id')]; if (!t) continue;
      const path = t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
      if (!zip.file(path)) continue;
      const doc = path === regPath ? reg : await parse(path), ns = doc.documentElement.namespaceURI;
      const fmt = doc.getElementsByTagNameNS(ns, 'sheetFormatPr')[0];
      const defW = fmt && +fmt.getAttribute('defaultColWidth') || 8.43;
      const widths = new Map();
      for (const c of Array.from(doc.getElementsByTagNameNS(ns, 'col'))) for (let i = +c.getAttribute('min'); i <= +c.getAttribute('max') && i < 200; i++) widths.set(i, c.getAttribute('hidden') === '1' || c.getAttribute('hidden') === 'true' ? 0 : +c.getAttribute('width') || defW);
      const wOf = i => widths.has(i) ? widths.get(i) : defW;
      const px = (c1, c2) => { let w = 0; for (let i = c1; i <= c2; i++) w += wOf(i); return w * 6.6 - 7; };
      let mcs = doc.getElementsByTagNameNS(ns, 'mergeCells')[0];
      const merges = new Map(), covered = new Set();
      const addM = (c1, r1, c2, r2) => { merges.set(colName(c1) + r1, { c1, r1, c2, r2 }); for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (r !== r1 || c !== c1) covered.add(colName(c) + r); };
      if (mcs) for (const m of Array.from(mcs.getElementsByTagNameNS(ns, 'mergeCell'))) { const x = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(m.getAttribute('ref')); if (x) addM(colNum(x[1]), +x[2], colNum(x[3]), +x[4]); }
      const rowsEl = Array.from(doc.getElementsByTagNameNS(ns, 'row'));
      // última columna de la tabla: la de la fila con más celdas con texto
      let lastCol = 1, best = 0;
      const val = new Map();
      for (const row of rowsEl) {
        let cnt = 0;
        for (const c of Array.from(row.getElementsByTagNameNS(ns, 'c'))) {
          const ref = c.getAttribute('r'), f = c.getElementsByTagNameNS(ns, 'f')[0];
          let v = valOf(c, ns);
          if (f && path !== regPath) {
            // texto que muestra la fórmula: el valor de REGISTRO que trae (no la ruta de la foto); «Ver foto» si solo es un vínculo
            const got = [];
            for (const m of f.textContent.matchAll(IDXG)) { const key = val.get(m[2] + m[3]) ?? '', rr = key !== '' && regFind(m[4], key); const x = rr ? String(regCells.get(m[1] + rr) ?? '') : ''; if (x && !/^Fotos\//.test(x)) got.push(x); }
            if (got.length) v = got.sort((a, b) => b.length - a.length)[0];
            else if (/HYPERLINK\(/.test(f.textContent)) v = 'Ver foto';
            else if (IDX.test(f.textContent)) v = '';
          } else if (f && /HYPERLINK\(/.test(f.textContent)) v = 'Ver foto';
          val.set(ref, v);
          if (v !== '') cnt++;
        }
        if (cnt > best) { best = cnt; lastCol = Math.max(...Array.from(row.getElementsByTagNameNS(ns, 'c')).filter(c => val.get(c.getAttribute('r')) !== '').map(c => colNum(refCol(c.getAttribute('r'))))); }
      }
      while (lastCol > 1 && !wOf(lastCol)) lastCol--;
      let changed = false;
      for (const row of rowsEl) {
        const rn = +row.getAttribute('r'), cells = Array.from(row.getElementsByTagNameNS(ns, 'c'));
        let need = 0;
        for (const c of cells) {
          const ref = c.getAttribute('r'); if (covered.has(ref)) continue;
          const v = val.get(ref); if (v == null || v === '') continue;
          const ci = colNum(refCol(ref)), I = info(c.getAttribute('s'));
          let m = merges.get(ref);
          if (m && m.r2 > m.r1) continue;          // celdas unidas hacia abajo: el texto tiene varias filas
          if (!wOf(ci)) continue;                  // columna oculta
          let w = px(ci, m ? m.c2 : ci);
          if (lines(v, w, I.size, I.bold) <= 1 && !/\n/.test(v)) { need = Math.max(need, I.size * 1.3 + 2); continue; }
          // texto que no cabe: si a la derecha no hay nada, se une hasta el final de la tabla
          if (!m && ci < lastCol && cells.every(o => o === c || (val.get(o.getAttribute('r')) || '') === '') && ![...Array(lastCol - ci).keys()].some(k => covered.has(colName(ci + k + 1) + rn) || merges.has(colName(ci + k + 1) + rn))) {
            if (!mcs) { mcs = doc.createElementNS(ns, 'mergeCells'); const after = ['phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'drawing', 'legacyDrawing', 'tableParts', 'extLst'].map(n => doc.getElementsByTagNameNS(ns, n)[0]).find(Boolean) || null; doc.documentElement.insertBefore(mcs, after); }
            const me = doc.createElementNS(ns, 'mergeCell'); me.setAttribute('ref', ref + ':' + colName(lastCol) + rn); mcs.appendChild(me);
            mcs.setAttribute('count', String(mcs.getElementsByTagNameNS(ns, 'mergeCell').length));
            addM(ci, rn, lastCol, rn); m = merges.get(ref); w = px(ci, lastCol); changed = true;
          }
          if (!I.wrap) { c.setAttribute('s', wrapXf(st, c.getAttribute('s') || '0', cache)); xfInfo.clear(); changed = true; touched = true; }
          need = Math.max(need, lines(v, w, I.size, I.bold) * I.size * 1.3 + 3);
        }
        const cur = +row.getAttribute('ht') || 15;
        // se ajusta al texto (también a menos alto) salvo en filas con celdas unidas hacia abajo
        const vm = [...merges.values()].some(m => m.r2 > m.r1 && rn >= m.r1 && rn <= m.r2);
        if (need && !vm && Math.abs(Math.max(15, need) - cur) > 0.5) { row.setAttribute('ht', String(Math.ceil(Math.max(15, need) * 4) / 4)); row.setAttribute('customHeight', '1'); changed = true; }
        else if (need > cur + 0.5) { row.setAttribute('ht', String(Math.ceil(need * 4) / 4)); row.setAttribute('customHeight', '1'); changed = true; }
      }
      if (changed) zip.file(path, ser(doc));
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
    const st = opts.sheets && opts.sheets.length ? await detailStyles(zip, path, parse, ser) : {};
    for (const sh of opts.sheets || []) {
      const xml = sheetXml(sh, st);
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

    // vínculo solo donde hay foto
    // (no en la base que se guarda al empezar: ahí se conservan las fórmulas para las siguientes descargas)
    if (!opts.clearAll) await stripLinks(zip, wbDoc, rels, parse, ser, path);

    // alto de filas para que todo el texto se lea sin ensanchar columnas
    if (!opts.clearAll) await fitRows(zip, wbDoc, rels, parse, ser, path);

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

  // Excel de Selección y Recorrido (la base): escribe lo que se confirmó en campo, sin tocar fórmulas ni otras hojas.
  //  insp: [{code, tipo, cap, fecha, noext}] → hoja Inspección (E tipo, F capacidad, H fecha, M «Sí» si no hay extintor)
  //  app: filas [A..I] → hoja «Datos de la app» desde la fila 6 (se borra lo anterior en A:I; si no existe la hoja, se crea)
  async function fillBase(data, insp, app, lib, sheetName = 'Datos de la app') {
    const { JSZip, DOMParser, XMLSerializer } = lib;
    const zip = await JSZip.loadAsync(data);
    const parse = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml');
    const ser = d => new XMLSerializer().serializeToString(d);
    const wbDoc = await parse('xl/workbook.xml'), rels = await parse('xl/_rels/workbook.xml.rels');
    const pathOf = name => {
      const s = Array.from(wbDoc.getElementsByTagNameNS('*', 'sheet')).find(x => x.getAttribute('name').trim().toLowerCase() === name.toLowerCase());
      if (!s) return null;
      const id = s.getAttributeNS(NS_R, 'id') || s.getAttribute('r:id');
      const t = Array.from(rels.getElementsByTagNameNS('*', 'Relationship')).find(r => r.getAttribute('Id') === id).getAttribute('Target');
      return t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, '');
    };
    let shared = [];
    if (zip.file('xl/sharedStrings.xml')) {
      const ss = await parse('xl/sharedStrings.xml');
      shared = Array.from(ss.getElementsByTagNameNS('*', 'si')).map(si => Array.from(si.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join(''));
    }
    const sheetOf = async path => {
      const doc = await parse(path), ns = doc.documentElement.namespaceURI, sd = doc.getElementsByTagNameNS(ns, 'sheetData')[0];
      const rows = new Map(); for (const r of Array.from(sd.getElementsByTagNameNS(ns, 'row'))) rows.set(+r.getAttribute('r'), r);
      const rowOf = n => { if (rows.has(n)) return rows.get(n);
        const r = doc.createElementNS(ns, 'row'); r.setAttribute('r', String(n));
        const after = [...rows.keys()].filter(k => k > n).sort((a, b) => a - b)[0];
        sd.insertBefore(r, after ? rows.get(after) : null); rows.set(n, r); return r; };
      const cellOf = (row, col, create) => { const ref = col + row.getAttribute('r'); let after = null;
        for (const c of Array.from(row.getElementsByTagNameNS(ns, 'c'))) { const r = c.getAttribute('r'); if (r === ref) return c; if (colNum(refCol(r)) > colNum(col) && !after) after = c; }
        if (!create) return null; const c = doc.createElementNS(ns, 'c'); c.setAttribute('r', ref); row.insertBefore(c, after); return c; };
      const readVal = c => { if (!c) return ''; const v = c.getElementsByTagNameNS(ns, 'v')[0];
        if (c.getAttribute('t') === 's' && v) return shared[+v.textContent] || ''; if (c.getAttribute('t') === 'inlineStr') return c.textContent; return v ? v.textContent : ''; };
      const hasF = c => !!(c && c.getElementsByTagNameNS(ns, 'f')[0]);
      // escribe un valor (texto, número o vacío) conservando el estilo de la celda
      const put = (row, col, val) => { const c = cellOf(row, col, true);
        while (c.firstChild) c.removeChild(c.firstChild); c.removeAttribute('t');
        if (val == null || val === '') return;
        if (typeof val === 'number') { const v = doc.createElementNS(ns, 'v'); v.textContent = String(val); c.appendChild(v); return; }
        c.setAttribute('t', 'inlineStr'); const is = doc.createElementNS(ns, 'is'), t = doc.createElementNS(ns, 't');
        t.setAttribute('xml:space', 'preserve'); t.textContent = String(val); is.appendChild(t); c.appendChild(is); };
      return { doc, rows, rowOf, cellOf, readVal, hasF, put };
    };
    const res = { insp: 0, inspSkip: 0, app: app.length, created: false };
    // Inspección
    const pI = pathOf('Inspección');
    if (pI && insp.length) {
      const S = await sheetOf(pI), byCode = new Map();
      for (const [n, r] of S.rows) if (n >= 6) { const c = String(S.readVal(S.cellOf(r, 'A', false))).trim(); if (c) byCode.set(c, r); }
      for (const x of insp) {
        const row = byCode.get(x.code); if (!row) { res.inspSkip++; continue; }
        const w = (col, v) => { if (!S.hasF(S.cellOf(row, col, false))) S.put(row, col, v); };
        if (x.noext) { w('E', ''); w('F', ''); w('M', 'Sí'); } else { w('E', x.tipo || ''); w('F', x.cap || ''); w('M', ''); }
        if (x.fecha) w('H', serial(x.fecha));
        res.insp++;
      }
      zip.file(pI, ser(S.doc));
    }
    // Datos de la app
    let pA = pathOf(sheetName);
    if (!pA) {
      res.created = true;
      const head = ['Edificación', 'Código del apoyo', 'Distancia', '¿Clase A a 22,7 m o menos?', 'Distancia para clase B', '¿Clase K a 9,15 m o menos?', 'Clases sin otro extintor', 'Fecha', 'Fuente'];
      const xml = sheetXml({ title: 'DATOS DE LA APP: APOYOS Y DISTANCIAS CONFIRMADOS EN CAMPO', note: 'Lo escribe la app al descargar. Para cada edificación que aparece aquí, estos apoyos reemplazan los de Cobertura y Por completar.', header: head, rows: [], widths: [34, 14, 30, 14, 20, 14, 14, 12, 20] });
      // fila 5 para los encabezados, como en las demás hojas
      let n = 1; while (zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
      pA = `xl/worksheets/sheet${n}.xml`;
      zip.file(pA, xml.replace(/<sheetData>.*<\/sheetData>/, '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>DATOS DE LA APP: APOYOS Y DISTANCIAS CONFIRMADOS EN CAMPO</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Lo escribe la app al descargar. Para cada edificación que aparece aquí, estos apoyos reemplazan los de Cobertura y Por completar.</t></is></c></row><row r="5">' +
        head.map((h, i) => `<c r="${colName(i + 1)}5" t="inlineStr"><is><t>${xesc(h)}</t></is></c>`).join('') + '</row></sheetData>').replace(/<autoFilter[^>]*\/>/, '').replace(/ySplit="\d+" topLeftCell="A\d+"/, 'ySplit="5" topLeftCell="A6"').replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:I5"/>'));
      const rl = Array.from(rels.getElementsByTagNameNS('*', 'Relationship'));
      let k = rl.length + 1; while (rl.some(r => r.getAttribute('Id') === 'rId' + k)) k++;
      const rel = rels.createElementNS(rels.documentElement.namespaceURI, 'Relationship');
      rel.setAttribute('Id', 'rId' + k); rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'); rel.setAttribute('Target', `worksheets/sheet${n}.xml`);
      rels.documentElement.appendChild(rel);
      const shs = wbDoc.getElementsByTagNameNS('*', 'sheets')[0];
      const el = wbDoc.createElementNS(wbDoc.documentElement.namespaceURI, 'sheet');
      el.setAttribute('name', sheetName); el.setAttribute('sheetId', String(Math.max(0, ...Array.from(shs.getElementsByTagNameNS('*', 'sheet')).map(x => +x.getAttribute('sheetId') || 0)) + 1)); el.setAttributeNS(NS_R, 'r:id', 'rId' + k);
      shs.appendChild(el);
      const ct = await parse('[Content_Types].xml');
      const o = ct.createElementNS(ct.documentElement.namespaceURI, 'Override');
      o.setAttribute('PartName', '/' + pA); o.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');
      ct.documentElement.appendChild(o); zip.file('[Content_Types].xml', ser(ct));
    }
    {
      const S = await sheetOf(pA), COLS = 'ABCDEFGHI'.split('');
      for (const [n, r] of S.rows) if (n >= 6) for (const col of COLS) { const c = S.cellOf(r, col, false); if (c && !S.hasF(c)) S.put(r, col, ''); }
      app.forEach((vals, i) => { const row = S.rowOf(6 + i);
        vals.forEach((v, j) => { const col = COLS[j]; if (S.hasF(S.cellOf(row, col, false))) return;
          S.put(row, col, j === 7 && /^\d{4}-\d\d-\d\d$/.test(v) ? serial(v) : v); }); });
      // fecha con formato de fecha si la hoja la creó la app
      zip.file(pA, ser(S.doc));
    }
    // que Excel recalcule todo al abrir
    let calc = wbDoc.getElementsByTagNameNS('*', 'calcPr')[0];
    if (!calc) {
      calc = wbDoc.createElementNS(wbDoc.documentElement.namespaceURI, 'calcPr');
      const anchor = ['oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].map(n => wbDoc.getElementsByTagNameNS('*', n)[0]).find(Boolean) || null;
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
    }
    zip.file('xl/_rels/workbook.xml.rels', ser(rels));
    res.zip = zip;
    return res;
  }

  const api = { fillWorkbook, readList, fillBase };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.XlsxFill = api;
})(this);
