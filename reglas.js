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
    const b = await readBook(data, lib, NEED);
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
    for (let r = 6; r <= 2000; r++) {
      const code = str(U.get('A' + r)); if (!code) { if (!str(U.get('A' + (r + 1)))) break; continue; }
      const ic = str(I.get('A' + r)) === code ? r : null;
      const fijoF = ic && I.f('I' + r), fijoV = ic ? str(I.get('I' + r)) : '';
      ubic[code] = { nombre: str(U.get('B' + r)), grupo: str(U.get('D' + r)), clases: str(U.get('E' + r)), minA: +U.get('F' + r) || 0, minB: +U.get('G' + r) || 0,
        minK: /K/i.test(str(U.get('H5'))) ? +String(U.get('H' + r)).replace(',', '.') || 0 : 0,
        req: ic ? str(I.get('D' + r)) : '', edif: ic ? str(I.get('L' + r)) : '', fijo: ic && !fijoF && fijoV ? fijoV : '',
        tipo0: ic ? (str(I.get('M' + r)).toLowerCase() === 'sí' && /NO HAY EXTINTOR/i.test(str(I.get('M5'))) ? NOEXT : str(I.get('E' + r))) : '', cap0: ic ? str(I.get('F' + r)) : '' };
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
      edif.push({ nombre, code: str(E.get('B' + r)), zona: str(E.get('C' + r)), clases: str(E.get('F' + r)), minA: +E.get('G' + r) || 0, minB9: +E.get('H' + r) || 0, minB15: +E.get('I' + r) || 0,
        dato: str(E.get('N' + r)), distC: str(E.get('P' + r)), resp, minK: /K/i.test(str(E.get('Q5'))) ? +String(E.get('Q' + r)).replace(',', '.') || 0 : 0 });
    }
    // Pares edificación y ubicación (propios y apoyos)
    const pares = [];
    for (let r = 6; r <= 5000; r++) {
      const e = str(C.get('A' + r)), code = str(C.get('B' + r));
      if (!e && !str(C.get('A' + (r + 1))) && !str(C.get('A' + (r + 2)))) { if (r > 50) break; continue; }
      if (!e || !code) continue;
      pares.push({ e, code, rel: str(C.get('C' + r)), para: str(C.get('D' + r)), a: str(C.get('E' + r)), b: str(C.get('F' + r)), k: str(C.get('G' + r)) });
    }
    return { v: 1, grupos, tipos, sel, mot, cubre, caps, ubic, edif, pares };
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
    const sup = ap ? ap.apoyos.filter(a => a.code).map(a => ({ e: ed.nombre, code: a.code, rel: 'Apoyo', para: paraDeApoyo(ed, a), a: a.a || '', b: a.b || '', k: a.k || '' }))
                   : fx.pares.filter(p => p.e === ed.nombre && p.rel !== 'Propio');
    const resp = ap ? ap.resp || {} : ed.resp;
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
      const lejos = sc.filter(k => filas.some(f => (f.m[k] || '').startsWith('[queda')));
      txt = 'No hay un extintor que cubra, dentro del rango requerido: ' + sc.map(k => CLS_TXT[k]).join('; ') + '. ' +
        (lejos.length ? 'Sí hay extintor que cubre, pero está fuera de la distancia: ' + lejos.map(k => 'clase ' + k).join(', ') + '. ' : '') +
        (reg.length ? 'Extintores registrados: ' + reg.join('; ') + '.' : 'No tiene extintor propio ni de apoyo registrado.');
    }
    const pend = [];
    if (sinInsp.length) pend.push('Esperando inspección de ' + sinInsp.join(', ') + '.');
    const supSin = [...new Set(filas.filter(f => f.p.rel !== 'Propio' && !f.ins && Object.keys(f.m).length).map(f => f.p.code))];
    if (supSin.length) pend.push('Esperando inspección del apoyo ' + supSin.join(', ') + '.');
    for (const f of filas) for (const [k, m] of Object.entries(f.m))
      if (m[0] === '{' && m !== '{esperando inspección}' && cls[k] !== 'Cubierta') pend.push(f.p.code + ', clase ' + k + ': ' + m.slice(1, -1) + '.');
    const fv = req.filter(k => cls[k] === 'Falta vecino');
    if (fv.length) pend.push('Falta indicar si hay un extintor de apoyo para ' + fv.map(k => 'clase ' + k).join(', ') + '.');
    return { res, cls, txt, falta: [...new Set(pend)].join(' '), sinInsp, faltan, ownOnly, req, propios: own.map(p => p.code), apoyos: sup, filas };
  }

  function distancia(ed, k) {
    if (k === 'A') return '22,7 m o menos caminando';
    if (k === 'K') return '9,15 m o menos de la cocina';
    if (k === 'B') return '9,15 m o menos (o entre 9,15 y 15,25 m si su capacidad B es mayor)';
    return ed.distC === 'La de clase B' ? 'la misma de clase B: 9,15 m o menos' : '22,7 m o menos caminando';
  }

  // Capacidad guardada -> una de la lista ('Clase K' de versiones anteriores pasa a «Sin número o no se lee»)
  const capCanon = (fx, c) => { c = str(c); if (!c || fx.caps.some(x => x.n === c)) return c; const sn = fx.caps.find(x => /^Sin n/i.test(x.n)); return sn ? sn.n : ''; };
  const api = { capCanon, canon, lista, cubreOf, readReglas, seleccion, recorrido, apoyosFijos, paraDeApoyo, distancia, CLS, CLS_TXT, B_OPTS, NOEXT };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Reglas = api;
})(typeof self !== 'undefined' ? self : this);
