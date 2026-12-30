/* Selección y Recorrido automáticos.
   Lee las reglas y los datos fijos del Excel «Selección y Recorrido» que carga cada usuario
   (hojas Reglas, Datos ubicación, Datos edificación, Cobertura, Inspección, Edificaciones y Por completar)
   y calcula, con los tipos y capacidades de la inspección en curso, la Selección de cada ubicación
   y el Recorrido de cada edificación. Este archivo no trae datos del parque. */
(function (root) {
  const CLS = ['A', 'B', 'C', 'K'];
  const CLS_TXT = { A: 'clase A (madera, papel, tela)', B: 'clase B (líquidos y gases inflamables)', C: 'clase C (equipos eléctricos)', K: 'clase K (aceite de cocina)' };
  const B_OPTS = ['9,15 m o menos', 'Entre 9,15 y 15,25 m', 'Más de 15,25 m'];
  const QS = 'Químico seco, sin ver si es ABC o BC';
  const NOEXT = 'No hay extintor';
  const has = (s, c) => String(s || '').replace(/\(.*\)/g, '').includes(c);
  // Nombres de la versión 5 del Excel -> nombres de tipo de extintor aprobados
  const ALIAS = { 'Multipropósito ABC': 'Polvo químico seco multipropósito ABC', 'CO₂': 'Dióxido de carbono (CO₂)', 'Acetato de potasio (clase K)': 'Acetato de potasio' };
  const VIEJO = Object.fromEntries(Object.entries(ALIAS).map(([a, b]) => [b, a]));
  // Tipo guardado -> tipo que existe en el Excel cargado ('' si no es un tipo de extintor, como «Químico seco, sin ver si es ABC o BC»)
  function canon(fx, t) {
    t = str(t); if (!t || t === QS) return '';
    if (t === NOEXT) return NOEXT;
    if (fx.tipos.includes(t)) return t;
    if (ALIAS[t] && fx.tipos.includes(ALIAS[t])) return ALIAS[t];
    if (VIEJO[t] && fx.tipos.includes(VIEJO[t])) return VIEJO[t];
    return '';
  }
  // Tipos que se muestran en la lista: los del Excel, sin «No hay extintor» ni la opción de dato faltante
  const lista = fx => fx.tipos.filter(t => t !== NOEXT && t !== QS);
  const str = v => v == null ? '' : String(v).trim();
  const colNum = c => c.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const colName = n => { let s = ''; while (n) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; };

  /* ---------- lectura del Excel ---------- */
  async function readBook(data, lib, names) {
    const { JSZip, DOMParser } = lib;
    const zip = await JSZip.loadAsync(data);
    const parse = async p => new DOMParser().parseFromString(await zip.file(p).async('string'), 'application/xml');
    const wb = await parse('xl/workbook.xml');
    const rels = await parse('xl/_rels/workbook.xml.rels');
    const relT = {};
    for (const r of Array.from(rels.getElementsByTagNameNS('*', 'Relationship'))) relT[r.getAttribute('Id')] = r.getAttribute('Target');
    let shared = [];
    if (zip.file('xl/sharedStrings.xml')) {
      const ss = await parse('xl/sharedStrings.xml');
      shared = Array.from(ss.getElementsByTagNameNS('*', 'si')).map(si => Array.from(si.getElementsByTagNameNS('*', 't')).map(t => t.textContent).join(''));
    }
    const out = {};
    const sheets = Array.from(wb.getElementsByTagNameNS('*', 'sheet'));
    for (const want of names) {
      const s = sheets.find(s => s.getAttribute('name').trim().toLowerCase() === want.toLowerCase());
      if (!s) continue;
      const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const t = relT[rid];
      const doc = await parse(t.startsWith('/') ? t.slice(1) : 'xl/' + t.replace(/^\.\//, ''));
      const cells = new Map();
      for (const c of Array.from(doc.getElementsByTagNameNS('*', 'c'))) {
        const ty = c.getAttribute('t'), v = c.getElementsByTagNameNS('*', 'v')[0], f = c.getElementsByTagNameNS('*', 'f')[0];
        let val;
        if (ty === 's') val = v ? shared[+v.textContent] : '';
        else if (ty === 'inlineStr') val = c.textContent;
        else if (ty === 'str' || ty === 'e') val = v ? v.textContent : '';
        else if (ty === 'b') val = v ? v.textContent === '1' : '';
        else val = v ? +v.textContent : '';
        cells.set(c.getAttribute('r'), { v: val, f: f ? f.textContent || '(compartida)' : null });
      }
      out[want] = { get: r => (cells.get(r) || {}).v ?? '', f: r => (cells.get(r) || {}).f || null };
    }
    return out;
  }

  const NEED = ['Reglas', 'Datos ubicación', 'Datos edificación', 'Cobertura', 'Inspección', 'Edificaciones', 'Por completar'];
  async function readReglas(data, lib) {
    const b = await readBook(data, lib, [...NEED, APP_SHEET]);
    const miss = NEED.filter(n => !b[n]);
    if (miss.length) throw new Error('Este archivo no es el de Selección y Recorrido: le faltan las hojas ' + miss.join(', ') + '.');
    const R = b['Reglas'], U = b['Datos ubicación'], E = b['Datos edificación'], C = b['Cobertura'], I = b['Inspección'], ED = b['Edificaciones'], PC = b['Por completar'];
    // Reglas: tabla de Selección, motivos y capacidades
    const grupos = [], tipos = [], sel = {}, mot = {}, cubre = {};
    for (let c = 2; c <= 10; c++) { const g = str(R.get(colName(c) + 5)); if (g) grupos.push(g); }
    for (let r = 6; r <= 30 && str(R.get('A' + r)); r++) {
      const t = str(R.get('A' + r)); tipos.push(t); sel[t] = {}; cubre[t] = str(R.get('K' + r));
      grupos.forEach((g, i) => { sel[t][g] = str(R.get(colName(i + 2) + r)); });
    }
    let mr = 0; for (let r = 10; r <= 60; r++) if (str(R.get('A' + r)) === 'Tipo instalado' && r > 6) { mr = r; break; }
    if (mr) for (let r = mr + 1; r <= mr + 20 && str(R.get('A' + r)); r++) {
      const t = str(R.get('A' + r)); mot[t] = {};
      grupos.forEach((g, i) => { mot[t][g] = str(R.get(colName(i + 2) + r)); });
    }
    let cr = 0; for (let r = 10; r <= 80; r++) if (str(R.get('A' + r)) === 'Clasificación') { cr = r; break; }
    const caps = [];
    if (cr) for (let r = cr + 1; r <= cr + 60 && str(R.get('A' + r)); r++) caps.push({ n: str(R.get('A' + r)), a: str(R.get('B' + r)), b: str(R.get('C' + r)), k: str(R.get('D' + r)) });
    if (!tipos.length || !grupos.length) throw new Error('No se encontró la tabla de Selección en la hoja Reglas.');
    // Ubicaciones (Datos ubicación y la misma fila de Inspección)
    const ubic = {};
    let colAis = ''; for (let c = 1; c <= 40; c++) if (/aislad/i.test(str(U.get(colName(c) + 5)))) { colAis = colName(c); break; }
    for (let r = 6; r <= 2000; r++) {
      const code = str(U.get('A' + r)); if (!code) { if (!str(U.get('A' + (r + 1)))) break; continue; }
      const ic = str(I.get('A' + r)) === code ? r : null;
      const fijoF = ic && I.f('I' + r), fijoV = ic ? str(I.get('I' + r)) : '';
      ubic[code] = { nombre: str(U.get('B' + r)), grupo: str(U.get('D' + r)), clases: str(U.get('E' + r)), minA: +U.get('F' + r) || 0, minB: +U.get('G' + r) || 0,
        minK: /K/i.test(str(U.get('H5'))) ? +String(U.get('H' + r)).replace(',', '.') || 0 : 0,
        req: ic ? str(I.get('D' + r)) : '', edif: ic ? str(I.get('L' + r)) : '', fijo: ic && !fijoF && fijoV ? fijoV : '',
        aislada: !!colAis && /^s[ií]/i.test(str(U.get(colAis + r))), tipo0: ic ? (str(I.get('M' + r)).toLowerCase() === 'sí' && /NO HAY EXTINTOR/i.test(str(I.get('M5'))) ? NOEXT : str(I.get('E' + r))) : '', cap0: ic ? str(I.get('F' + r)) : '' };
    }
    // Edificaciones y qué respondió el usuario en «Por completar» por clase
    const edif = [];
    for (let r = 6; r <= 2000; r++) {
      const nombre = str(E.get('A' + r)); if (!nombre) break;
      const resp = {};
      if (str(ED.get('B' + r)) === nombre) CLS.forEach((k, i) => {
        const f = ED.f(colName(5 + i) + r) || '';
        const m = f.match(/'Por completar'!\$?I\$?(\d+)/);
        if (m) resp[k] = str(PC.get('I' + m[1])) !== '';
        else if (/IF\(TRUE,"Sin cubrir"/.test(f)) resp[k] = true;
      });
      edif.push({ nombre, code: str(E.get('B' + r)), zona: str(E.get('C' + r)), clases: str(E.get('F' + r)), minA: +E.get('G' + r) || 0, minB9: +E.get('H' + r) || 0, minB15: +E.get('I' + r) || 0, cant: +E.get('J' + r) || 0,
        aislada: /aislad/i.test(str(E.get('R5'))) && /^s[ií]/i.test(str(E.get('R' + r))), dato: str(E.get('N' + r)), distC: str(E.get('P' + r)), resp, minK: /K/i.test(str(E.get('Q5'))) ? +String(E.get('Q' + r)).replace(',', '.') || 0 : 0 });
    }
    // Pares edificación y ubicación (propios y apoyos)
    const pares = [];
    for (let r = 6; r <= 5000; r++) {
      const e = str(C.get('A' + r)), code = str(C.get('B' + r));
      if (!e && !str(C.get('A' + (r + 1))) && !str(C.get('A' + (r + 2)))) { if (r > 50) break; continue; }
      if (!e || !code) continue;
      pares.push({ e, code, rel: str(C.get('C' + r)), para: str(C.get('D' + r)), a: str(C.get('E' + r)), b: str(C.get('F' + r)), k: str(C.get('G' + r)) });
    }
    // «Datos de la app»: lo que se confirmó en campo y la app escribió en una descarga anterior.
    // Para cada edificación que aparece ahí, reemplaza sus apoyos de Cobertura y su respuesta de Por completar.
    const apExcel = {}, A = b[APP_SHEET];
    if (A) for (let r = 6; r <= 5000; r++) {
      const nombre = str(A.get('A' + r));
      if (!nombre) { if (!str(A.get('A' + (r + 1))) && !str(A.get('A' + (r + 2)))) break; continue; }
      const ed = edif.find(e => e.nombre === nombre); if (!ed) continue;
      const x = apExcel[nombre] || (apExcel[nombre] = { apoyos: [], ning: {}, resp: {}, fecha: '' });
      const code = str(A.get('B' + r)).toUpperCase();
      if (code && code !== 'NINGUNO') x.apoyos.push({ code, a: str(A.get('D' + r)), b: str(A.get('E' + r)), k: str(A.get('F' + r)) });
      for (const k of str(A.get('G' + r)).toUpperCase().split(/[^ABCK]+/).filter(Boolean)) x.ning[k] = true;
      const f = A.get('H' + r), iso = typeof f === 'number' && f > 0 ? new Date(Math.round((f - 25569) * 864e5)).toISOString().slice(0, 10) : /^\d{4}-\d\d-\d\d/.test(str(f)) ? str(f).slice(0, 10) : '';
      if (iso > x.fecha) x.fecha = iso;
    }
    for (const [nombre, x] of Object.entries(apExcel)) { const ed = edif.find(e => e.nombre === nombre);
      for (const k of CLS) x.resp[k] = !!x.ning[k] || x.apoyos.some(a => !(ubic[a.code] && ubic[a.code].aislada) && paraDeApoyo(ed, a).includes(k)); }
    // el Excel ya trae fórmulas que usan «Datos de la app» (versión 14 en adelante)
    const appListo = /se tiene en cuenta/i.test(str(C.get('AF5')));
    return { v: 1, grupos, tipos, sel, mot, cubre, caps, ubic, edif, pares, apExcel, appListo };
  }
  const APP_SHEET = 'Datos de la app';
  // Filas para «Datos de la app»: una por apoyo, o una con «Ninguno» si la edificación no tiene apoyos
  function filasApp(fx, aps) {
    const out = [];
    for (const [nombre, x] of Object.entries(aps)) {
      const ed0 = x && fx.edif.find(e => e.nombre === nombre); if (!ed0 || ed0.aislada) continue;
      const g = CLS.filter(k => x.ning && x.ning[k]).join(', '), f = x.fecha || '', src = x.fuente || 'App de inspección';
      const dist = a => tramoDe(a) ? tramoTxt(tramoDe(a)) : 'Dato anterior: ' + viejoTxt(a);
      if (!x.apoyos.length) out.push([nombre, 'Ninguno', '', '', '', '', g, f, src]);
      x.apoyos.forEach((a, i) => out.push([nombre, a.code, dist(a), a.a || '', a.b || '', a.k || '', i ? '' : g, f, src]));
    }
    return out;
  }

  /* ---------- cálculo ---------- */
  const capOf = (fx, n) => fx.caps.find(c => c.n === n) || null;
  // Capacidad leída: unidades A, B y K ('' si no hay número)
  function units(fx, cap) { const c = cap ? capOf(fx, capCanon(fx, cap)) : null; return c ? { a: c.a, b: c.b, k: c.k } : { a: '', b: '', k: '' }; }
  // Clases que cubre un tipo; el agente limpio cubre clase A solo si su capacidad trae unidades A
  function cubreOf(fx, tipo, cap) {
    const K = fx.cubre[tipo] || '';
    if (!/A si/i.test(K)) return K;
    const base = K.replace(/\(.*\)/g, '').trim(), u = units(fx, cap);
    return u.a !== '' && +u.a > 0 ? 'A, ' + base : base;
  }
  function mismatch(fx, tipo, cap) {
    const u = units(fx, cap); if (u.a === '') return false;
    const J = cubreOf(fx, tipo, cap);
    return (u.a === '0') === has(J, 'A') || (u.b === '0') === has(J, 'B') || (u.k === '0') === has(J, 'K');
  }

  function seleccion(fx, code, ins) {
    const u = fx.ubic[code];
    if (!u) return { res: '', txt: '', falta: '' };
    if (u.fijo) return { res: u.fijo, txt: '', falta: '' };
    const tipo = ins && canon(fx, ins.tipo), cap = ins && ins.cap;
    if (!tipo) return { res: 'Pendiente', txt: '', falta: ins ? 'Falta el tipo de extintor.' : 'Falta el tipo y la capacidad.' };
    let m = (fx.sel[tipo] || {})[u.grupo];
    const req = u.req ? ' Se requiere: ' + u.req + '.' : '';
    if (tipo === NOEXT && !m) return u.grupo === 'No requiere' ? { res: 'No requiere', txt: '', falta: '' } : { res: 'Hallazgo', txt: 'No hay extintor.' + req, falta: '' };
    if (m === 'Según capacidad') {
      const un0 = units(fx, cap), J0 = cubreOf(fx, tipo, cap);
      if (un0.a === '') return { res: 'Pendiente', txt: '', falta: 'Ver en la etiqueta si trae clase A.' };
      const fal = ['A', 'B', 'C', 'K'].filter(k => has(u.clases, k) && !has(J0, k));
      if (fal.length) return { res: 'Hallazgo', txt: ((fx.mot[tipo] || {})[u.grupo] || 'Con esa capacidad no cubre clase ' + fal.join(', ') + '.') + req, falta: '' };
      m = 'OK';
    }
    if (m && m !== 'OK') {
      if (m === 'Hallazgo') return { res: 'Hallazgo', txt: ((fx.mot[tipo] || {})[u.grupo] || 'El tipo no es el requerido.') + req, falta: '' };
      return { res: m, txt: '', falta: m === 'Pendiente' ? 'Ver en la etiqueta si es ABC o BC.' : '' };
    }
    const un = units(fx, cap), J = cubreOf(fx, tipo, cap);
    if (un.a !== '' && mismatch(fx, tipo, cap)) return { res: 'Pendiente', txt: '', falta: 'El tipo y la capacidad no coinciden: revisar la etiqueta.' };
    if ((has(J, 'A') && un.a !== '' && +un.a < u.minA) || (has(J, 'B') && un.b !== '' && +un.b < u.minB) || (has(J, 'K') && u.minK && un.k !== '' && +un.k.replace(',', '.') < u.minK))
      return { res: 'Hallazgo', txt: 'La capacidad ' + cap + ' no llega al mínimo.' + req, falta: '' };
    return { res: 'OK', txt: '', falta: un.a === '' ? 'Capacidad: sin dato. Se evaluó solo el tipo.' : '' };
  }

  // Motivo por clase de un par edificación-extintor: 'Sí', '[no ...]' o '{pendiente ...}'
  function motivo(fx, ed, p, k, ins) {
    if (p.rel !== 'Propio' && fx.ubic[p.code] && fx.ubic[p.code].aislada) return '[aislada]';
    const tipo = ins ? canon(fx, ins.tipo) : '';
    if (!tipo) {
      // ya se sabe que queda fuera de la distancia para esa clase: no la cubre, aunque falte el tipo o la inspección
      const lejosB = p.b === 'Más de 15,25 m' || p.b === 'Más de 9,15 m, sin medir';
      const lejos = k === 'A' ? p.a === 'No' : k === 'B' ? lejosB : k === 'K' ? p.k === 'No'
        : ed.distC === 'La de clase B' ? lejosB : p.a === 'No' && p.b !== '9,15 m o menos' && p.b !== 'Entre 9,15 y 15,25 m';
      if (lejos) return '[fuera de la distancia]';
      return ins ? '{falta el tipo de extintor}' : '{esperando inspección}';
    }
    if (tipo === NOEXT) return '[no hay extintor]';
    if (mismatch(fx, tipo, ins.cap)) return '{tipo y capacidad no coinciden}';
    const J = cubreOf(fx, tipo, ins.cap), un = units(fx, ins.cap), own = p.rel === 'Propio';
    if (k === 'A') {
      if (tipo === QS) return '{ver si es ABC o BC}';
      if (/A si/i.test(fx.cubre[tipo] || '') && un.a === '') return '{falta la capacidad para saber si cubre clase A}';
      if (!has(J, 'A')) return '[no cubre esa clase]';
      if (p.a === 'No') return '[queda a más de 22,7 m]';
      if (!p.a) return own ? '{propio}' : '{falta la distancia}';
      if (un.a !== '' && +un.a < ed.minA) return '[la capacidad no alcanza]';
      return 'Sí';
    }
    if (k === 'B') {
      if (!has(J, 'B')) return '[no cubre esa clase]';
      if (!p.b) return own ? '{propio}' : '{falta la distancia}';
      if (p.b === 'Más de 15,25 m') return '[queda a más de 15,25 m]';
      if (p.b === 'Más de 9,15 m, sin medir') return '[queda a más de 9,15 m]';
      if (p.b === '9,15 m o menos') return un.b !== '' && +un.b < ed.minB9 ? '[la capacidad no alcanza]' : 'Sí';
      if (un.b === '') return '{falta la capacidad, por la distancia}';
      return +un.b < ed.minB15 ? '[la capacidad no alcanza a esa distancia]' : 'Sí';
    }
    if (k === 'C') {
      if (!has(J, 'C')) return '[no cubre esa clase]';
      if (ed.distC === 'La de clase B') {
        if (!p.b) return own ? '{propio}' : '{falta la distancia}';
        if (p.b === 'Más de 15,25 m') return '[queda a más de 15,25 m]';
        if (p.b === 'Más de 9,15 m, sin medir') return '[queda a más de 9,15 m]';
        return 'Sí';
      }
      if (p.b === '9,15 m o menos' || p.b === 'Entre 9,15 y 15,25 m') return 'Sí';
      if (p.a === 'No') return '[queda a más de 22,7 m]';
      if (!p.a) return own ? '{propio}' : '{falta la distancia}';
      return 'Sí';
    }
    if (!has(J, 'K')) return '[no cubre esa clase]';
    if (p.k === 'No') return '[queda a más de 9,15 m]';
    if (!p.k) return '{falta la distancia}';
    if (ed.minK && un.k !== '' && +un.k.replace(',', '.') < ed.minK) return '[la capacidad no alcanza]';
    return 'Sí';
  }

  // Dato que falta, en palabras
  function falta1(ed, f, k) {
    const m = f.m[k].slice(1, -1), kd = k === 'C' && ed.distC !== 'La de clase B' ? 'A' : k === 'C' ? 'B' : k;
    if (m === 'propio' || m === 'falta la distancia') return 'el tipo sí cubre esa clase, pero falta confirmar la distancia: ' + (kd === 'A' ? 'a 22,7 m o menos' : 'a 9,15 m o menos');
    if (m === 'falta la capacidad, por la distancia') return 'el tipo sí cubre esa clase, pero la distancia es de 9,15 a 15,25 m: falta ver en la etiqueta si la capacidad es ' + ed.minB15 + '-B o más';
    return m;
  }
  /* Por qué los extintores registrados no dejan cubiertas esas clases: separa los que no cubren la clase por su tipo
     de los que sí la cubren pero quedan lejos, no tienen la capacidad o les falta un dato */
  function porque(ed, filas, ks) {
    const g = new Map(), y = l => l.length < 2 ? l.join('') : l.slice(0, -1).join(', ') + ' y ' + l[l.length - 1];
    for (const k of ks) {
      const c = new Map();
      for (const f of filas) { const m = f.m[k]; if (!m) continue;
        const d = m === '[aislada]' ? 'I' : /^\[queda a más de/.test(m) ? 'L' + m.slice(7, -1) : m === '[fuera de la distancia]' ? 'F' : /capacidad no alcanza/.test(m) ? 'K' : m === '[no hay extintor]' ? 'N' : m[0] === '{' ? 'D' + falta1(ed, f, k) : m === 'Sí' ? '' : 'T';
        if (d) c.set(d, [...new Set([...(c.get(d) || []), f.p.code])]); }
      for (const [d, cs] of c) { const key = d + '|' + cs.join(','); if (!g.has(key)) g.set(key, { d, cs, ks: [] }); g.get(key).ks.push(k); }
    }
    const ord = 'ILFKDTN';
    return [...g.values()].sort((a, b) => ord.indexOf(a.d[0]) - ord.indexOf(b.d[0])).map(({ d, cs, ks }) => {
      const n = cs.length > 1, q = (n ? 'Los extintores ' : 'El extintor ') + y(cs), cl = 'clase ' + y(ks);
      if (d[0] === 'I') return `${n ? 'Las ubicaciones ' : 'La ubicación '}${y(cs)}, por estar usualmente ${n ? 'aisladas' : 'aislada'}, no ${n ? 'cuentan' : 'cuenta'} como apoyo.`;
      if (d[0] === 'L') return `${q} sí ${n ? 'cubren' : 'cubre'} ${cl} por su tipo, pero ${n ? 'quedan' : 'queda'} ${d.slice(1)}.`;
      if (d[0] === 'F') return `${q} ${n ? 'quedan' : 'queda'} fuera de la distancia para ${cl}, y falta su tipo.`;
      if (d[0] === 'K') return `${q} sí ${n ? 'cubren' : 'cubre'} ${cl} por su tipo, pero su capacidad no alcanza.`;
      if (d[0] === 'D') return `${q}, ${cl}: ${d.slice(1)}.`;
      if (d[0] === 'N') return `En ${y(cs)} no hay extintor.`;
      const tipo = c => { const f = filas.find(f => f.p.code === c), t = f && f.ins && canon({ tipos: Object.keys(CORTO) }, f.ins.tipo); return t ? c + ' (' + corto(t) + ')' : c; };
      return `${n ? 'Los extintores ' : 'El extintor '}${y(cs.map(tipo))} no ${n ? 'cubren' : 'cubre'} clase ${ks.length < 2 ? ks[0] : ks.slice(0, -1).join(', ') + ' ni ' + ks[ks.length - 1]} por su tipo.`;
    }).filter((x, i, l) => l.indexOf(x) === i).join(' ');
  }

  // Para qué clases cuenta un apoyo escrito en la app: las que tienen la distancia confirmada
  function paraDeApoyo(ed, a) {
    const s = [];
    if (a.a) s.push('A');
    if (a.b) s.push('B');
    if (ed.distC === 'La de clase B' ? a.b : (a.a || a.b === '9,15 m o menos' || a.b === 'Entre 9,15 y 15,25 m')) s.push('C');
    if (a.k) s.push('K');
    return s.join(', ');
  }
  // Apoyos guardados en el Excel para una edificación, juntos por código
  function apoyosFijos(fx, nombre) {
    const m = new Map();
    for (const p of fx.pares) if (p.e === nombre && p.rel !== 'Propio') {
      const o = m.get(p.code) || { code: p.code, a: '', b: '', k: '' };
      if (p.a && !o.a) o.a = p.a; if (p.b && !o.b) o.b = p.b; if (p.k && !o.k) o.k = p.k;
      m.set(p.code, o);
    }
    return [...m.values()];
  }

  /* recorrido(fx, ed, insOf, ap)
     insOf(code) -> {tipo, cap} de la inspección en curso, o null si aún no se inspecciona
     ap: lo que se respondió en la app para la edificación ({apoyos:[{code,a,b,k}], resp:{A,B,C,K}}) o null para usar lo del Excel */
  function recorrido(fx, ed, insOf, ap) {
    const req = CLS.filter(k => has(ed.clases, k));
    const own = fx.pares.filter(p => p.e === ed.nombre && p.rel === 'Propio');
    const aislada = !!ed.aislada || own.length > 0 && own.every(p => fx.ubic[p.code] && fx.ubic[p.code].aislada);
    const sup = aislada ? [] : ap ? ap.apoyos.filter(a => a.code).map(a => ({ e: ed.nombre, code: a.code, rel: 'Apoyo', para: paraDeApoyo(ed, a), a: a.a || '', b: a.b || '', k: a.k || '' }))
                   : fx.pares.filter(p => p.e === ed.nombre && p.rel !== 'Propio');
    // respuesta por clase: «no hay otro» o un apoyo que responde por esa clase (los apoyos aislados no cuentan como respuesta)
    const ais = c => !!(fx.ubic[c] && fx.ubic[c].aislada);
    const resp = aislada ? Object.fromEntries(CLS.map(k => [k, true])) : ap ? (ap.ning ? Object.fromEntries(CLS.map(k => [k, !!ap.ning[k] || sup.some(p => !ais(p.code) && has(p.para, k))])) : ap.resp || {}) : ed.resp;
    const filas = [...own, ...sup].map(p => {
      const ins = insOf(p.code), m = {};
      for (const k of req) if (has(p.para, k)) m[k] = motivo(fx, ed, p, k, ins);
      return { p, ins, m };
    });
    const cls = {};
    for (const k of req) {
      const ms = filas.map(f => f.m[k]).filter(Boolean);
      cls[k] = ms.includes('Sí') ? 'Cubierta' : ms.some(x => x[0] === '{') ? 'Pendiente' : ed.dato ? 'Pendiente' : resp[k] ? 'Sin cubrir' : 'Falta vecino';
    }
    const vals = Object.values(cls);
    const res = vals.includes('Sin cubrir') ? 'Hallazgo' : vals.some(v => v === 'Pendiente' || v === 'Falta vecino') ? 'Pendiente' : 'OK';
    const sinInsp = own.filter(p => !insOf(p.code)).map(p => p.code);
    const faltan = req.filter(k => cls[k] === 'Sin cubrir' || cls[k] === 'Falta vecino');
    // ¿Los propios solos dejan una clase sin cubrir? (para ofrecer apoyo)
    const ownOnly = {};
    for (const k of req) { const ms = filas.filter(f => f.p.rel === 'Propio').map(f => f.m[k]).filter(Boolean); ownOnly[k] = ms.includes('Sí') ? 'Sí' : ms.some(x => x[0] === '{') ? 'Pendiente' : 'No'; }
    const reg = filas.filter((f, i) => filas.findIndex(g => g.p.code === f.p.code) === i)
      .map(f => f.p.code + ' (' + (f.p.rel === 'Propio' ? '' : 'apoyo, ') + (f.ins ? canon(fx, f.ins.tipo) || 'sin tipo' : 'sin inspeccionar') + ')');
    let txt = '';
    if (res === 'Hallazgo') {
      const sc = req.filter(k => cls[k] === 'Sin cubrir');
      txt = 'Sin cubrir: ' + sc.map(k => CLS_TXT[k]).join('; ') + '. ' + (reg.length ? porque(ed, filas, sc) : 'No tiene extintor propio ni de apoyo registrado.');
    }
    const pend = [];
    if (sinInsp.length) pend.push('Esperando inspección de ' + sinInsp.join(', ') + '.');
    const supSin = [...new Set(filas.filter(f => f.p.rel !== 'Propio' && !f.ins && Object.keys(f.m).length).map(f => f.p.code))];
    if (supSin.length) pend.push('Esperando inspección del apoyo ' + supSin.join(', ') + '.');
    const gp = new Map(); // un solo texto para los extintores a los que les falta lo mismo
    for (const f of filas) for (const [k, m] of Object.entries(f.m))
      if (m[0] === '{' && m !== '{esperando inspección}' && cls[k] !== 'Cubierta') { const t = ', clase ' + k + ': ' + falta1(ed, f, k) + '.'; gp.set(t, [...new Set([...(gp.get(t) || []), f.p.code])]); }
    for (const [t, cs] of gp) pend.push((cs.length < 2 ? cs[0] : cs.slice(0, -1).join(', ') + ' y ' + cs[cs.length - 1]) + t);
    const fv = req.filter(k => cls[k] === 'Falta vecino');
    if (fv.length) pend.push('Falta indicar si hay un extintor de apoyo para ' + fv.map(k => 'clase ' + k).join(', ') + '.');
    const supAis = [...new Set(sup.filter(p => ais(p.code)).map(p => p.code))];
    if (fv.length && supAis.length) pend.push((supAis.length > 1 ? 'Las ubicaciones ' : 'La ubicación ') + supAis.join(', ') + ', por estar usualmente ' + (supAis.length > 1 ? 'aisladas, no cuentan' : 'aislada, no cuenta') + ' como apoyo.');
    if (aislada && txt) txt += ' Por estar usualmente aislada, solo cuenta su propio extintor: no recibe apoyos.';
    return { res, cls, txt, aislada, falta: [...new Set(pend)].join(' '), sinInsp, faltan, ownOnly, req, propios: own.map(p => p.code), apoyos: sup, filas };
  }


  /* ---------- argumentos para las hojas de detalle ---------- */
  const CORTO = { 'Polvo químico seco multipropósito ABC': 'PQS ABC', 'Polvo químico seco BC': 'PQS BC', 'Dióxido de carbono (CO₂)': 'CO₂', 'Espuma (AFFF)': 'espuma', 'Agua a presión': 'agua a presión', 'Acetato de potasio': 'acetato de potasio', 'Agente limpio': 'agente limpio' };
  const corto = t => CORTO[t] || t;
  const yList = l => l.length < 2 ? l.join('') : l.slice(0, -1).join(', ') + ' y ' + l[l.length - 1];
  const clsDe = s => CLS.filter(k => has(s, k));
  const num = n => String(n).replace('.', ',');
  const FIN = { OK: 'Está OK.', Hallazgo: 'Requiere corrección.', 'No requiere': 'No requiere.' };

  // Detalle de Selección de una ubicación: ¿tipo cumple?, capacidad requerida, ¿capacidad cumple? y argumento
  function detSel(fx, code, ins) {
    const u = fx.ubic[code]; if (!u) return null;
    const s = seleccion(fx, code, ins), req = clsDe(u.clases);
    const capReq = [u.minA && u.minA + '-A', u.minB && u.minB + '-B', u.minK && num(u.minK) + ' L de clase K'].filter(Boolean);
    const o = { res: s.res, tipoOk: '', capReq: capReq.join(', ') || 'No exige', capOk: '', arg: '' };
    const fin = s.res === 'Pendiente' ? 'Pendiente: ' + s.falta.replace(/\.$/, '').replace(/^./, c => c.toLowerCase()) + '.' : FIN[s.res] || s.res + '.';
    if (u.fijo) { o.arg = u.fijo === 'No requiere' ? 'La ubicación no requiere extintor. No requiere.' : 'Marcado como «' + u.fijo + '» en el Excel de Selección y Recorrido.'; return o; }
    if (!ins) { o.arg = 'Falta inspeccionar. Pendiente.'; return o; }
    const debe = req.length ? 'Debe cubrir clase ' + yList(req) + '.' : 'La ubicación no requiere extintor.';
    const tipo = canon(fx, ins.tipo), cap = str(ins.cap);
    if (!tipo) { o.tipoOk = 'Sin dato'; o.capOk = 'Sin verificar'; o.arg = debe + ' No se registró el tipo de extintor. Pendiente.'; return o; }
    if (tipo === NOEXT) { o.tipoOk = req.length ? 'No' : 'No exige'; o.capOk = 'No aplica'; o.arg = debe + ' No hay extintor. ' + fin; return o; }
    const J = cubreOf(fx, tipo, cap), un = units(fx, cap), m = (fx.sel[tipo] || {})[u.grupo] || '';
    const cub = req.filter(k => has(J, k)), fal = req.filter(k => !has(J, k));
    o.tipoOk = m === 'OK' ? 'Sí' : m === 'Hallazgo' ? 'No' : m === 'Según capacidad' ? (un.a === '' ? 'Sin verificar' : fal.length ? 'No' : 'Sí') : 'Sin verificar';
    let t = 'El ' + corto(tipo) + (clsDe(J).length ? ' cubre clase ' + yList(clsDe(J)) : ' no cubre ninguna de esas clases') + (fal.length && cub.length ? '; no cubre ' + yList(fal) : '') + '.';
    if (o.tipoOk === 'Sin verificar' && un.a === '' && /A si/i.test(fx.cubre[tipo] || '')) t = 'El agente limpio cubre clase B y C; cubre A solo si la etiqueta lo dice.';
    if (o.tipoOk === 'No' && !fal.length) t += ' ' + ((fx.mot[tipo] || {})[u.grupo] || 'No es el tipo pedido.');
    let c;
    const cmp = [has(J, 'A') && u.minA && ['A', +un.a, u.minA], has(J, 'B') && u.minB && ['B', +un.b, u.minB], has(J, 'K') && u.minK && ['K', +String(un.k).replace(',', '.'), u.minK]].filter(Boolean);
    if (un.a === '') { o.capOk = 'Sin verificar'; c = 'No se cuenta con dato de capacidad.'; }
    else if (mismatch(fx, tipo, cap)) { o.capOk = 'No coincide'; c = 'La capacidad ' + cap + ' no coincide con el tipo: revisar la etiqueta.'; }
    else if (!cmp.length) { o.capOk = 'No exige'; c = ''; }
    else {
      const no = cmp.filter(([, v, mn]) => v < mn).map(x => x[0]);
      o.capOk = no.length ? 'No' : 'Sí';
      c = 'Se requiere mínimo ' + yList(cmp.map(([k, , mn]) => k === 'K' ? num(mn) + ' L de clase K' : mn + '-' + k)) + ' y la instalada es ' + cap + (no.length ? ': no cumple en clase ' + yList(no) + '.' : ': cumple.');
    }
    o.arg = [debe, t, c, fin].filter(Boolean).join(' ');
    return o;
  }

  // Detalle de Recorrido de una edificación: quién cubre cada clase, capacidad mínima y argumento
  function detRec(fx, ed, r) {
    const quien = {}, fil = k => r.filas.filter(f => f.m[k]);
    for (const k of CLS) {
      if (!r.req.includes(k)) { quien[k] = 'No exige'; continue; }
      if (r.cls[k] !== 'Cubierta') { quien[k] = r.cls[k]; continue; }
      const f = fil(k).filter(f => f.m[k] === 'Sí').sort((a, b) => (a.p.rel === 'Propio' ? 0 : 1) - (b.p.rel === 'Propio' ? 0 : 1))[0];
      quien[k] = f.p.rel === 'Propio' ? 'Propio' : 'Apoyo ' + f.p.code;
    }
    const capMin = r.req.map(k => k === 'A' ? ed.minA + '-A' : k === 'B' ? ed.minB9 + '-B a 9,15 m o ' + ed.minB15 + '-B hasta 15,25 m' : k === 'K' && ed.minK ? num(ed.minK) + ' L de clase K' : '').filter(Boolean).join('; ') || 'No exige';
    const desc = f => f.p.code + ' (' + (f.ins ? corto(canon(fx, f.ins.tipo)) || 'sin tipo' : 'sin inspeccionar') + (f.ins && str(f.ins.cap) && units(fx, f.ins.cap).a !== '' ? ', ' + f.ins.cap : '') + ')';
    const partes = [r.req.length ? 'Exige clase ' + yList(r.req) + '.' : 'No exige clases.'];
    // Cubiertas por los propios
    const porProp = new Map();
    for (const k of r.req) if (quien[k] === 'Propio') { const f = fil(k).find(f => f.p.rel === 'Propio' && f.m[k] === 'Sí'), d = desc(f); porProp.set(d, [...(porProp.get(d) || []), k]); }
    for (const [d, ks] of porProp) partes.push('El propio ' + d + ' cubre clase ' + yList(ks) + (/, \d|K:/.test(d) ? ', con el tipo y la capacidad.' : ', por el tipo.'));
    // Cubiertas por apoyo: qué aporta (tipo de riesgo o capacidad)
    const porAp = new Map();
    for (const k of r.req) if (quien[k].startsWith('Apoyo')) {
      const f = fil(k).find(f => f.p.code === quien[k].slice(6) && f.m[k] === 'Sí'), own = fil(k).filter(f => f.p.rel === 'Propio').map(f => f.m[k]);
      const why = !r.propios.length ? 'la edificación no tiene extintor propio' : own.includes('[no hay extintor]') ? 'en la edificación no hay extintor'
        : own.some(m => /capacidad no alcanza/.test(m)) ? 'aporta la capacidad que al propio le falta' : own.includes('[no cubre esa clase]') ? 'aporta el tipo de riesgo, que el propio no cubre'
        : own.some(m => m.startsWith('[queda')) ? 'el propio queda fuera de la distancia' : '';
      const key = desc(f) + '|' + why; porAp.set(key, [...(porAp.get(key) || []), k]);
    }
    for (const [key, ks] of porAp) { const [d, why] = key.split('|'); partes.push('El apoyo ' + d + ', dentro del rango, cubre clase ' + yList(ks) + (why ? ': ' + why : '') + '.'); }
    // Sin cubrir, pendientes y falta vecino
    for (const k of r.req) {
      if (r.cls[k] === 'Sin cubrir') {
        const ms = fil(k).map(f => (f.p.rel === 'Propio' ? 'el propio ' : 'el apoyo ') + desc(f) + ' ' + (f.m[k] === '[aislada]' ? 'no cuenta como apoyo, por estar usualmente aislada' : f.m[k].slice(1, -1)).replace(/^la capacidad no alcanza/, 'no tiene la capacidad mínima').replace(/^fuera/, 'queda fuera'));
        partes.push('Clase ' + k + ' sin cubrir: ' + (ms.length ? ms.join('; ') : 'no tiene extintor propio ni de apoyo') + '.');
      } else if (r.cls[k] === 'Pendiente') {
        const ms = fil(k).filter(f => f.m[k][0] === '{').map(f => f.m[k] === '{esperando inspección}' ? 'esperando inspección de ' + f.p.code : f.p.code + ': ' + falta1(ed, f, k));
        partes.push('Clase ' + k + ' pendiente' + (ms.length ? ': ' + [...new Set(ms)].join('; ') : ed.dato ? ': ' + ed.dato.replace(/\.$/, '') : '') + '.');
      } else if (r.cls[k] === 'Falta vecino') { const ai = fil(k).filter(f => f.m[k] === '[aislada]').map(f => f.p.code);
        partes.push('Clase ' + k + ': falta indicar si hay un extintor de apoyo' + (ai.length ? ' (' + yList(ai) + ', por estar usualmente ' + (ai.length > 1 ? 'aisladas, no cuentan' : 'aislada, no cuenta') + ' como apoyo)' : '') + '.'); }
    }
    const sinCap = r.req.some(k => k !== 'C' && r.cls[k] === 'Cubierta' && fil(k).some(f => f.m[k] === 'Sí' && f.ins && units(fx, f.ins.cap).a === ''));
    if (sinCap) partes.push('No se cuenta con dato de capacidad.');
    if (r.aislada) partes.push('Por estar usualmente aislada, solo cuenta su propio extintor: no recibe apoyos.');
    partes.push(FIN[r.res] || r.res + '.');
    return { quien, capMin, arg: partes.join(' ') };
  }

  /* Distancia de un apoyo en un solo tramo (sin clases). Cada tramo equivale a las respuestas por clase que usa el cálculo. */
  const TRAMOS = [['9', '9,15 m o menos'], ['15', 'Más de 9,15 m y hasta 15,25 m'], ['22', 'Más de 15,25 m y hasta 22,7 m'], ['lejos', 'Más de 22,7 m']];
  const TRAMO_ABK = { '9': { a: 'Sí', b: '9,15 m o menos', k: 'Sí' }, '15': { a: 'Sí', b: 'Entre 9,15 y 15,25 m', k: 'No' },
    '22': { a: 'Sí', b: 'Más de 15,25 m', k: 'No' }, lejos: { a: 'No', b: 'Más de 15,25 m', k: 'No' } };
  // tramo de un apoyo guardado: solo si sus respuestas son exactamente las de un tramo (las de versiones anteriores, por clase, no se adivinan)
  const tramoDe = x => { for (const [t, v] of Object.entries(TRAMO_ABK)) if ((x.a || '') === v.a && (x.b || '') === v.b && (x.k || '') === v.k) return t; return ''; };
  const tramoTxt = t => (TRAMOS.find(x => x[0] === t) || [, ''])[1];
  // respuestas por clase de versiones anteriores, en texto
  const viejoTxt = x => [x.a && 'clase A ' + (x.a === 'Sí' ? 'a 22,7 m o menos' : x.a === 'No' ? 'a más de 22,7 m' : x.a.toLowerCase()), x.b && 'clase B ' + x.b.toLowerCase(),
    x.k && 'clase K ' + (x.k === 'Sí' ? 'a 9,15 m o menos' : x.k === 'No' ? 'a más de 9,15 m' : x.k.toLowerCase())].filter(Boolean).join('; ');

  function distancia(ed, k) {
    if (k === 'A') return '22,7 m o menos caminando';
    if (k === 'K') return '9,15 m o menos de la cocina';
    if (k === 'B') return '9,15 m o menos (o entre 9,15 y 15,25 m si su capacidad B es mayor)';
    return ed.distC === 'La de clase B' ? 'la misma de clase B: 9,15 m o menos' : '22,7 m o menos caminando';
  }

  // Capacidad guardada -> una de la lista ('Clase K' de versiones anteriores pasa a «Sin número o no se lee»)
  const capCanon = (fx, c) => { c = str(c); if (!c || fx.caps.some(x => x.n === c)) return c; const sn = fx.caps.find(x => /^Sin n/i.test(x.n)); return sn ? sn.n : ''; };
  const api = { APP_SHEET, filasApp, TRAMOS, TRAMO_ABK, tramoDe, tramoTxt, viejoTxt, porque, detSel, detRec, capCanon, canon, lista, cubreOf, readReglas, seleccion, recorrido, apoyosFijos, paraDeApoyo, distancia, CLS, CLS_TXT, B_OPTS, NOEXT };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Reglas = api;
})(typeof self !== 'undefined' ? self : this);
