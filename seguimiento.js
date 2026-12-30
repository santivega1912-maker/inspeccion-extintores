/* Seguimiento: busca, simula y ordena movimientos de extintores para cubrir los hallazgos de Recorrido.
   Usa las mismas reglas de Selección y Recorrido (reglas.js). No trae datos del parque ni modifica la inspección. */
(function (root) {
  const R = typeof module !== 'undefined' && module.exports ? require('./reglas.js') : root.Reglas;
  const { CLS, NOEXT } = R;
  const has = (s, c) => String(s || '').replace(/\(.*\)/g, '').includes(c);
  const RES = 'RESERVA', COMPRA = 'COMPRA';
  const CERCA = '9,15 m o menos';
  const zona = c => { const n = parseInt(c, 10); return isNaN(n) ? 0 : n; };
  const esSat = o => /sat[eé]lite/i.test(o || '');

  /* fx: reglas; opt.dist: {'edificación|código|clase': 'Sí'|'No'|distancia de B} corrige distancias; opt.fijos: extintores que no se mueven;
     opt.aps(nombre): apoyos escritos en la app o null; opt.rech: claves de acciones rechazadas; opt.hoy: fecha AAAA-MM-DD */
  function crear(fx, opt = {}) {
    const dist = opt.dist || {}, fijos = new Set(opt.fijos || []), rech = new Set(opt.rech || []), hoy = opt.hoy || '';
    const aps = opt.aps || (() => null);
    const aislU = c => !!(fx.ubic[c] && fx.ubic[c].aislada);
    const resp = [], base = fx.edif.map((ed, i) => {
      const ap = aps(ed.nombre);
      const own = fx.pares.filter(p => p.e === ed.nombre && p.rel === 'Propio');
      // una ubicación aislada no da ni recibe apoyos
      const aisl = !!ed.aislada || own.length > 0 && own.every(p => aislU(p.code));
      const sup = aisl ? [] : (ap ? ap.apoyos.filter(a => a.code).map(a => ({ e: ed.nombre, code: a.code, rel: 'Apoyo', para: R.paraDeApoyo(ed, a), a: a.a || '', b: a.b || '', k: a.k || '' }))
        : fx.pares.filter(p => p.e === ed.nombre && p.rel !== 'Propio')).filter(p => !aislU(p.code));
      resp[i] = !ap ? ed.resp || {} : ap.ning ? Object.fromEntries(CLS.map(k => [k, !!ap.ning[k] || sup.some(p => has(p.para, k))])) : ap.resp || {};
      return [...own, ...sup].map(p => {
        const q = { ...p };
        for (const k of ['A', 'B', 'K']) { const d = dist[ed.nombre + '|' + p.code + '|' + k]; if (d) { q[k.toLowerCase()] = d; if (!has(q.para, k) && has(ed.clases, k)) q.para += ', ' + k; if (k === 'A' && has(ed.clases, 'C') && ed.distC !== 'La de clase B' && !has(q.para, 'C')) q.para += ', C'; } }
        return q;
      });
    });
    const idx = new Map(); // código -> edificaciones que lo usan
    base.forEach((ps, i) => ps.forEach(p => { if (!idx.has(p.code)) idx.set(p.code, new Set()); idx.get(p.code).add(i); }));
    const duenos = new Map(); // código -> edificaciones de las que es propio
    base.forEach((ps, i) => ps.forEach(p => { if (p.rel === 'Propio') { if (!duenos.has(p.code)) duenos.set(p.code, []); duenos.get(p.code).push(i); } }));
    const fxe = fx.edif.map((ed, i) => ({ ...fx, pares: base[i] }));
    const memo = new Map();
    const sig = u => u === undefined ? '' : u === null ? '-' : u.tipo + '/' + (u.cap || '');
    const ins = u => u === undefined ? null : u === null ? { tipo: NOEXT, cap: '' } : { tipo: u.tipo, cap: u.cap || '' };

    const copia = S => ({ at: new Map(S.at), res: S.res.slice(), par: { ...S.par }, nuevos: S.nuevos.slice(), sin: { ...S.sin } });
    function paresDe(S, i) {
      const nombre = fx.edif[i].nombre;
      let ps = base[i];
      if (Object.keys(S.sin).length) ps = ps.map(p => { const o = S.sin[p.code]; return !o ? p : o.e === nombre ? { ...p, a: '', b: o.b } : null; }).filter(Boolean);
      const nv = S.nuevos.flatMap(n => n.pares.filter(p => p.e === nombre));
      return nv.length ? [...ps, ...nv] : ps;
    }
    // Recorrido de una edificación en un estado simulado
    function rec(S, i) {
      const ps = paresDe(S, i), k = i + '#' + ps.map(p => p.code + p.a + p.b + p.k + sig(S.at.get(p.code))).join('|');
      if (memo.has(k)) return memo.get(k);
      const ed = { ...fx.edif[i], resp: resp[i] };
      const r = R.recorrido(ps === base[i] ? fxe[i] : { ...fx, pares: ps }, ed, c => ins(S.at.get(c)), null);
      memo.set(k, r); return r;
    }
    const todo = S => fx.edif.map((_, i) => rec(S, i));
    const res = S => todo(S).map(r => r.res);
    const cuenta = S => res(S).reduce((o, x) => (o[x]++, o), { OK: 0, Hallazgo: 0, Pendiente: 0 });

    const sel = (S, code) => fx.ubic[code] ? R.seleccion(fx, code, ins(S.at.get(code))).res : 'OK';
    // ¿Se puede poner ese tipo en esa ubicación sin que el agente sea inadecuado para el riesgo del sitio?
    function apto(tipo, code) {
      const u = fx.ubic[code]; if (!u) return false;
      const m = (fx.sel[tipo] || {})[u.grupo];
      if (m === 'OK' || m === 'No requiere') return true;
      const cub = R.cubreOf(fx, tipo, '');
      if (m !== 'Hallazgo') return false;
      if (has(u.clases, 'C') && !has(cub, 'C')) return false;
      return !CLS.every(k => !has(u.clases, k) || has(cub, k)); // cubre todo y aun así es hallazgo: no sirve para el sitio
    }
    const peligro = (S, code) => { const u = fx.ubic[code], x = S.at.get(code); return !!(u && x && x.tipo && has(u.clases, 'C') && !has(R.cubreOf(fx, x.tipo, x.cap), 'C') && !has(R.cubreOf(fx, x.tipo, x.cap), 'K')); };

    /* Aplica una acción. Devuelve null si ya no corresponde al estado. */
    function aplicar(S0, a) {
      const S = copia(S0), en = [];
      for (const m of a.movs) {
        let u;
        if (m.de === COMPRA) u = { uid: m.u, tipo: m.tipo, cap: m.cap || '', vig: '', nuevo: true };
        else if (m.de === RES) { const j = S.res.findIndex(x => x.uid === m.u); if (j < 0) return null; u = S.res[j]; S.res.splice(j, 1); }
        else { u = S.at.get(m.de); if (!u || u.uid !== m.u) return null; S.at.set(m.de, null); }
        if (u.tipo !== m.tipo) return null;
        en.push([m.a, { ...u, cap: u.cap || m.cap || '', vig: u.vig || m.vig || '', mov: m.a !== RES }]);
      }
      if (a.nuevo) { if (S.nuevos.some(n => n.code === a.nuevo.code)) return null; S.nuevos.push(a.nuevo); }
      for (const [c, u] of en) {
        if (c === RES) { S.res.push(u); continue; }
        if (S.at.get(c)) return null;
        S.at.set(c, u);
      }
      if (a.acercar) S.sin[a.acercar.code] = { e: a.acercar.e, b: CERCA };
      return S;
    }
    const tocados = a => { const s = new Set(); const add = c => (idx.get(c) || []).forEach(i => s.add(i));
      for (const m of a.movs) { if (m.de) add(m.de); add(m.a); } if (a.acercar) add(a.acercar.code);
      if (a.nuevo) a.nuevo.pares.forEach(p => s.add(fx.edif.findIndex(e => e.nombre === p.e))); return s; };
    // Extintores propios que cubren clase A, para no bajar del mínimo por área
    const propA = (S, i) => paresDe(S, i).filter((p, j, l) => p.rel === 'Propio' && l.findIndex(q => q.code === p.code) === j && S.at.get(p.code) && has(R.cubreOf(fx, S.at.get(p.code).tipo, S.at.get(p.code).cap), 'A')).length;
    const solos = r => r.req.length > 0 && r.propios.length > 0 && r.req.every(k => r.ownOnly[k] === 'Sí');

    // Efecto de una acción sobre un estado, o null si no se puede (deja algo descubierto, baja del mínimo, etc.)
    function efecto(S, a) {
      const T = aplicar(S, a); if (!T) return null;
      const o = { resuelve: [], clases: 0, propias: [], sel: 0, apoyos: [], pelig: 0, T };
      for (const i of tocados(a)) {
        const r0 = rec(S, i), r1 = rec(T, i), ed = fx.edif[i];
        for (const k of r0.req) {
          if (r0.cls[k] === 'Cubierta' && r1.cls[k] !== 'Cubierta') return null;
          if (r0.cls[k] !== 'Cubierta' && r1.cls[k] === 'Cubierta') {
            o.clases++;
            const f = r1.filas.filter(f => f.m[k] === 'Sí');
            if (!f.some(f => f.p.rel === 'Propio')) o.apoyos.push({ e: ed.nombre, code: f[0].p.code, k, dk: k === 'C' && ed.distC === 'La de clase B' ? 'B' : k === 'C' ? 'A' : k, b: f[0].p.b, junto: f[0].p.junto || '' });
          }
        }
        if (r0.res === 'OK' && r1.res !== 'OK') return null;
        const min = Math.min(ed.cant || 1, propA(S, i)); if (propA(T, i) < min) return null;
        if (r0.res !== 'OK' && r1.res === 'OK') o.resuelve.push({ i, e: ed.nombre, propio: solos(r1) });
        if (!solos(r0) && solos(r1)) o.propias.push(ed.nombre);
        else if (solos(r0) && !solos(r1)) o.pierde = (o.pierde || 0) + 1;
      }
      for (const c of new Set(a.movs.flatMap(m => [m.de, m.a]))) if (fx.ubic[c]) { o.sel += (sel(T, c) === 'Hallazgo') - (sel(S, c) === 'Hallazgo'); o.pelig += peligro(T, c) - peligro(S, c); }
      return o;
    }

    const libre = code => { const u = fx.ubic[code]; return !!u && u.grupo === 'No requiere'; };
    const movible = u => u && u.tipo && u.tipo !== NOEXT && !u.sat && !u.mov && !fijos.has(u.uid);
    const fijoU = code => { const u = fx.ubic[code]; return !u || (u.fijo && u.fijo !== 'No requiere'); };
    const TIPOS = R.lista(fx);
    const cubre = t => R.cubreOf(fx, t, '');
    // Tipo que se compraría: el primero de la lista que cubre todo lo que falta
    const tipoCompra = ks => TIPOS.find(t => ks.every(k => has(cubre(t), k)) && !/A si/i.test(fx.cubre[t] || '')) || null;
    const clave = a => [a.tipo, ...a.movs.map(m => (m.de === COMPRA ? COMPRA : m.u) + '>' + m.a + ':' + m.tipo), a.acercar ? a.acercar.code + '~' : ''].join(' ');

    function nuevoLugar(i, tipo) {
      const ed = fx.edif[i], esK = has(cubre(tipo), 'K');
      const code = 'NUEVO|' + ed.nombre + (esK ? '|K' : '');
      return { code, e: ed.nombre, zona: zona(ed.code), pares: [{ e: ed.nombre, code, rel: 'Propio', para: ed.clases, a: esK ? '' : 'Sí', b: esK ? '' : CERCA, k: esK ? 'Sí' : '', nuevo: true }] };
    }
    // Otro extintor al lado de uno existente: hereda las distancias de clase K ya confirmadas
    function lugarJunto(code) {
      const ps = [...(idx.get(code) || [])].flatMap(i => base[i].filter(p => p.code === code && p.k === 'Sí' && p.rel !== 'Propio')), c = 'NUEVO|JUNTO A ' + code;
      return { code: c, junto: code, zona: zona(code), pares: ps.map(p => ({ ...p, code: c, a: '', b: '', k: 'Sí', junto: code })) };
    }

    // La edificación dueña tiene sin resolver una clase que este extintor cubre (por ejemplo, solo por distancia): no se le quita
    const leFalta = (S, c, u) => (duenos.get(c) || []).some(i => { const x = rec(S, i); return x.req.some(k => x.cls[k] !== 'Cubierta' && has(cubre(u.tipo), k)); });
    /* Todas las acciones posibles que ayudan a una clase sin cubrir */
    function candidatas(S, compras) {
      const out = new Map(), put = (tipo, movs, x = {}) => { const a = { tipo, movs, ...x }; a.key = clave(a); if (!rech.has(a.key) && !out.has(a.key)) out.set(a.key, a); };
      const unidades = [...S.at].filter(([c, u]) => movible(u) && !fijoU(c) && !S.sin[c] && !String(c).startsWith('NUEVO') && !leFalta(S, c, u));
      const destinos = new Map(), nuevos = new Map(); // destino|tipo
      fx.edif.forEach((ed, i) => {
        const r = rec(S, i), fal = r.req.filter(k => r.cls[k] === 'Sin cubrir'); if (!fal.length) return;
        const distA = r.filas.some(f => f.p.rel === 'Propio' && (f.m.A || '').startsWith('[queda')) && fal.includes('A');
        for (const t of TIPOS) {
          const ck = fal.filter(k => has(cubre(t), k)); if (!ck.length) continue;
          for (const p of paresDe(S, i)) {
            if (!fx.ubic[p.code] || fijoU(p.code) || S.sin[p.code]) continue;
            const act = S.at.get(p.code);
            if (has(cubre(t), 'K') && p.k === 'Sí' && p.rel !== 'Propio' && !S.nuevos.some(x => x.junto === p.code)) nuevos.set('J' + p.code + t, [() => lugarJunto(p.code), t, 'K']);
            if (act === undefined || (act && (!movible(act) || act.tipo === t))) continue; // sin inspeccionar, sin tipo o fijo
            if (!apto(t, p.code)) continue;
            destinos.set(p.code + '#' + t, [p.code, t]);
          }
          if (distA) continue; // área grande: cuántos y dónde se define midiendo en el sitio
          const lejosB = ck.includes('B') && r.filas.some(f => f.p.rel === 'Propio' && (f.m.B || '').startsWith('[queda'));
          if ((has(cubre(t), 'K') && ck.includes('K')) || ((!r.propios.length || lejosB) && !(has(ed.clases, 'C') && !has(cubre(t), 'C')))) {
            const n = nuevoLugar(i, t); if (!S.nuevos.some(x => x.code === n.code)) nuevos.set(n.code + t, [() => n, t, ck.join('')]);
          }
          if (lejosB) for (const f of r.filas) if (f.p.rel === 'Propio' && (f.m.B || '').startsWith('[queda') && S.at.get(f.p.code)?.tipo === t && movible(S.at.get(f.p.code)) && !S.sin[f.p.code] && (fx.sel[t] || {})[fx.ubic[f.p.code]?.grupo] !== 'Hallazgo')
            put('acercar', [], { acercar: { e: ed.nombre, code: f.p.code, u: S.at.get(f.p.code).uid, tipo: t } });
        }
      });
      for (const [dst, t] of destinos.values()) {
        const act = S.at.get(dst) || null, sale = act ? [{ u: act.uid, tipo: act.tipo, de: dst, a: RES }] : [];
        for (const u of S.res) if (u.tipo === t && movible(u)) put('reubicar', [...sale, { u: u.uid, tipo: t, de: RES, a: dst }]);
        for (const [c, u] of unidades) {
          if (u.tipo !== t || c === dst) continue;
          if (libre(c)) put('reubicar', [...sale, { u: u.uid, tipo: t, de: c, a: dst }]);
          else if (act && apto(act.tipo, c)) put('intercambiar', [{ u: u.uid, tipo: t, de: c, a: dst }, { u: act.uid, tipo: act.tipo, de: dst, a: c }]);
        }
      }
      for (const [f, t] of nuevos.values()) {
        const n = f();
        for (const u of S.res) if (u.tipo === t && movible(u)) put('reubicar', [{ u: u.uid, tipo: t, de: RES, a: n.code }], { nuevo: n });
        for (const [c, u] of unidades) {
          if (u.tipo !== t) continue;
          if (libre(c)) put('reubicar', [{ u: u.uid, tipo: t, de: c, a: n.code }], { nuevo: n });
          else { const visto = new Set(); for (const x of S.res) if (movible(x) && x.tipo !== t && !visto.has(x.tipo) && apto(x.tipo, c)) { visto.add(x.tipo);
            put('reubicar', [{ u: u.uid, tipo: t, de: c, a: n.code }, { u: x.uid, tipo: x.tipo, de: RES, a: c }], { nuevo: n }); } }
        }
      }
      if (compras) {
        const falta = (i) => { const r = rec(S, i); return r.req.filter(k => r.cls[k] === 'Sin cubrir'); };
        const sirve = (t, cs) => { const abc = cs.filter(k => k !== 'K'); return has(cubre(t), 'K') ? cs.includes('K') : abc.length && tipoCompra(abc.includes('A') ? ['A', 'B', 'C'] : abc) === t; };
        for (const [dst, t] of destinos.values()) {
          const act = S.at.get(dst) || null; if (![...(idx.get(dst) || [])].some(i => sirve(t, falta(i)))) continue;
          put('cambiar', [...(act ? [{ u: act.uid, tipo: act.tipo, de: dst, a: RES }] : []), { u: 'COMPRA>' + dst, tipo: t, de: COMPRA, a: dst }]);
        }
        for (const [f, t, ck] of nuevos.values()) if (sirve(t, ck.split(''))) { const n = f(); put('agregar', [{ u: 'COMPRA>' + n.code, tipo: t, de: COMPRA, a: n.code }], { nuevo: n }); }
      }
      return [...out.values()];
    }
    const venc = u => !!(u && u.vig && hoy && u.vig < hoy);
    const lejos = a => { let d = 0; for (const m of a.movs) { if (m.de === COMPRA || m.de === RES || m.a === RES) continue; const za = zona(m.de), zb = a.nuevo && m.a === a.nuevo.code ? a.nuevo.zona : zona(m.a); if (za !== zb) d += 1 + Math.abs(za - zb) / 100; } return d; };
    const nCompra = a => a.movs.filter(m => m.de === COMPRA).length;
    // Orden: más edificaciones, más clases, menos compras, no empeorar Selección, conservar propios, menos movimientos, sin vencidos, más cerca
    function puntaje(S, a, o) {
      const v = a.movs.filter(m => m.a !== RES && venc(S.at.get(m.de) || S.res.find(x => x.uid === m.u))).length;
      return [-o.resuelve.length, -o.clases, nCompra(a), o.pelig, a.nuevo ? 1 : 0, Math.max(0, o.sel), (o.pierde || 0) - o.propias.length, a.movs.filter(m => m.a !== RES).length, v, o.sel, lejos(a)];
    }
    const cmp = (x, y) => { for (let i = 0; i < x.p.length; i++) if (x.p[i] !== y.p[i]) return x.p[i] - y.p[i]; return x.a.key < y.a.key ? -1 : 1; };
    function mejor(S, compras) {
      let b = null;
      // Se agrupan por destino; lo que ganaría el destino es la cota para dejar de buscar
      const g = new Map();
      for (const a of candidatas(S, compras)) { const m = a.movs.find(m => m.a !== RES), k = m ? m.a + '#' + m.tipo : a.key; if (!g.has(k)) g.set(k, []); g.get(k).push(a); }
      const l = [...g.values()].map(as => {
        const a = as[0], m = a.movs.find(m => m.a !== RES); if (!m) return { as, c: [-9, -9] };
        const act = S.at.get(m.a), o = efecto(S, { movs: [...(act ? [{ u: act.uid, tipo: act.tipo, de: m.a, a: RES }] : []), { u: 'cota', tipo: m.tipo, de: COMPRA, a: m.a }], nuevo: a.nuevo });
        return { as, c: o ? [-o.resuelve.length, -o.clases] : null };
      }).filter(x => x.c && x.c[1]).sort((x, y) => x.c[0] - y.c[0] || x.c[1] - y.c[1]);
      for (const { as, c } of l) {
        if (b && c[0] !== -9 && (c[0] > b.p[0] || (c[0] === b.p[0] && c[1] > b.p[1]))) break;
        for (const a of as) { const o = efecto(S, a); if (!o || !o.clases) continue; const x = { a, o, p: puntaje(S, a, o) }; if (!b || cmp(x, b) < 0) b = x; }
      }
      return b;
    }
    // Cambios opcionales, sin comprar: quitan un agente inadecuado o hacen que una edificación deje de depender de un apoyo
    function mejorOpcional(S) {
      let b = null; const ys = [...S.at].filter(([c, u]) => movible(u) && !fijoU(c) && !S.sin[c] && !String(c).startsWith('NUEVO'));
      const dst = ys.filter(([c]) => peligro(S, c) || (duenos.get(c) || []).some(i => { const r = rec(S, i); return r.res === 'OK' && !solos(r); }));
      for (const [d, act] of dst) for (const [c, u] of ys) {
        if (c === d || u.tipo === act.tipo || !apto(u.tipo, d)) continue;
        const l = libre(c); if (!l && !apto(act.tipo, c)) continue;
        const a = l ? { tipo: 'reubicar', movs: [{ u: act.uid, tipo: act.tipo, de: d, a: RES }, { u: u.uid, tipo: u.tipo, de: c, a: d }] }
          : { tipo: 'intercambiar', movs: [{ u: u.uid, tipo: u.tipo, de: c, a: d }, { u: act.uid, tipo: act.tipo, de: d, a: c }] };
        a.key = clave(a); if (rech.has(a.key)) continue;
        const o = efecto(S, a); if (!o || o.sel >= 0 || o.pelig > 0 || (o.pierde || 0) > 0 || !(o.pelig < 0 || o.propias.length)) continue;
        const x = { a, o, p: [o.pelig, -o.propias.length, o.sel, a.movs.filter(m => m.a !== RES).length, lejos(a)] }; if (!b || cmp(x, b) < 0) b = x;
      }
      return b;
    }

    // Plan completo desde un estado: acciones sin comprar mientras sirvan; luego compras; al final, opcionales
    function plan(S0, tope = 200) {
      const pasos = []; let S = S0;
      const mete = (x, grupo) => { const { T, ...ef } = x.o; pasos.push({ ...x.a, grupo, ef, S0: S }); S = T; };
      while (pasos.length < tope) {
        const x = mejor(S, false); if (x) { mete(x, 'gratis'); continue; }
        const z = mejorOpcional(S); if (z) { mete(z, 'opcional'); continue; } // puede dejar libre un extintor que evite una compra
        const y = mejor(S, true); if (!y) break; mete(y, 'compra');
      }
      // dep: acciones que deben ir antes; con: acciones que completan el mismo resultado, sin ser obligatorias
      const igual = (p, o) => o && o.resuelve.length >= p.ef.resuelve.length && o.clases >= p.ef.clases && o.propias.length >= p.ef.propias.length;
      pasos.forEach((p, n) => {
        const e0 = efecto(S0, p); p.dep = []; p.con = [];
        if (igual(p, e0)) return;
        let need = pasos.slice(0, n).map((_, j) => j);
        for (let j = 0; j < n; j++) { const t = need.filter(x => x !== j); let Q = S0; for (const x of t) { Q = Q && efecto(Q, pasos[x])?.T; } if (Q && igual(p, efecto(Q, p))) need = t; }
        p[e0 && (e0.clases || e0.propias.length) ? 'con' : 'dep'] = need.map(x => pasos[x].key);
      });
      pasos.forEach(p => delete p.S0);
      return { pasos, S };
    }

    // Lo que el plan no puede resolver y por qué
    function abiertos(S) {
      const medir = [], preg = [], falta = [], otros = [];
      fx.edif.forEach((ed, i) => {
        const r = rec(S, i); if (r.res === 'OK') return;
        const fal = r.req.filter(k => r.cls[k] !== 'Cubierta');
        for (const f of r.filas) for (const k of fal) if ((f.m[k] === '{propio}' || f.m[k] === '{falta la distancia}' || (f.p.rel === 'Propio' && !f.p.a && k === 'A' && f.m[k])) && !preg.some(q => q.e === ed.nombre && q.code === f.p.code && q.k === (k === 'C' && ed.distC !== 'La de clase B' ? 'A' : k)))
          preg.push({ e: ed.nombre, code: f.p.code, k: k === 'C' ? (ed.distC === 'La de clase B' ? 'B' : 'A') : k });
        if (fal.some(k => r.filas.some(f => (f.m[k] || '').startsWith('[queda')))) medir.push({ e: ed.nombre, i, fal });
        else if (r.res === 'Pendiente') falta.push({ e: ed.nombre, i, fal, txt: r.falta });
        else otros.push({ e: ed.nombre, i, fal });
      });
      return { medir, preg, falta, otros };
    }
    return { rec, todo, res, cuenta, aplicar, efecto, plan, abiertos, sel, solos, peligro, propA, candidatas, copia };
  }

  // Estado inicial: registros [{code, tipo, cap, vig, fis, obs}] de la inspección. Lo que no está inspeccionado queda sin definir.
  function estadoInicial(regs) {
    const at = new Map();
    for (const r of regs) at.set(r.code, r.tipo === NOEXT ? null : { uid: r.code, tipo: r.tipo || '', cap: r.cap || '', vig: r.vig || '', vigTxt: r.vigTxt || '', fis: r.fis || '', sat: esSat(r.obs) });
    return { at, res: [], par: {}, nuevos: [], sin: {} };
  }
  const api = { crear, estadoInicial, RES, COMPRA };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Seguimiento = api;
})(typeof self !== 'undefined' ? self : this);
