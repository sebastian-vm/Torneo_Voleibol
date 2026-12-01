/* Torneo Voleibol – motor: reglas, tablas, cuadro final, PDF y XLSX sin dependencias */
(function (G) {
'use strict';
const WIDTHS = {"Helvetica":[278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584,761,556,761,222,556,333,1000,556,556,333,1000,667,333,1000,761,611,761,761,222,222,333,333,350,556,1000,333,1000,500,333,944,761,500,667,278,333,556,556,556,556,260,556,333,737,370,556,584,333,737,333,400,584,333,333,333,556,537,278,333,333,365,556,834,834,834,611,667,667,667,667,667,667,1000,722,667,667,667,667,278,278,278,278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,500,556,556,556,556,278,278,278,278,556,556,556,556,556,556,556,584,611,556,556,556,556,500,556,500],"Helvetica-Bold":[278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584,761,556,761,278,556,500,1000,556,556,333,1000,667,333,1000,761,611,761,761,278,278,500,500,350,556,1000,333,1000,556,333,944,761,500,667,278,333,556,556,556,556,280,556,333,737,370,556,584,333,737,333,400,584,333,333,333,611,556,278,333,333,365,556,834,834,834,611,722,722,722,722,722,722,1000,722,667,667,667,667,278,278,278,278,722,722,778,778,778,778,778,584,778,722,722,722,722,667,667,611,556,556,556,556,556,556,889,556,556,556,556,556,278,278,278,278,611,611,611,611,611,611,611,584,611,611,611,611,611,556,611,556]};
// ------------------------------------------------------------ utilidades
const norm = t => (t || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().trim();
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
function rr(n) {
  if (n === 4) return [[1,0,1],[1,2,3],[2,0,2],[2,1,3],[3,0,3],[3,1,2]];
  let t = [...Array(n).keys()]; if (n % 2) t.push(null);
  const m = t.length, out = [];
  for (let r = 0; r < m - 1; r++) {
    for (let k = 0; k < m / 2; k++) {
      const a = t[k], b = t[m - 1 - k];
      if (a !== null && b !== null) out.push((r % 2 === 0 || k) ? [r + 1, a, b] : [r + 1, b, a]);
    }
    t = [t[0], t[m - 1], ...t.slice(1, m - 1)];
  }
  return out;
}
const MODALIDADES = {
  '1x30': { tipo: 'mejor_de', sets: 1, pts_set: 30, pts_ultimo: 30 },
  '1x25': { tipo: 'mejor_de', sets: 1, pts_set: 25, pts_ultimo: 25 },
  'bo3': { tipo: 'mejor_de', sets: 3, pts_set: 25, pts_ultimo: 15 },
  'bo5': { tipo: 'mejor_de', sets: 5, pts_set: 25, pts_ultimo: 15 },
  'fijos2': { tipo: 'fijos', sets: 2, pts_set: 25, pts_ultimo: 25 },
};
function descModalidad(m) {
  if (m.tipo === 'fijos') return m.sets + ' sets fijos a ' + m.pts_set + ' puntos';
  if (m.sets === 1) return '1 set a ' + m.pts_set + ' puntos';
  return 'Al mejor de ' + m.sets + ' sets (a ' + m.pts_set + ', decisivo a ' + m.pts_ultimo + ')';
}
function descPuntaje(s) {
  const p = s.puntaje, m = s.modalidad;
  if (p.tipo === 'partido') return 'Ganado ' + p.ganado + ' · Perdido ' + p.perdido + (m.tipo === 'fijos' ? ' · Empate ' + p.empate : '');
  if (p.tipo === 'sets') return '1 punto por set ganado';
  if (m.tipo === 'mejor_de' && m.sets > 1) { const w = Math.floor(m.sets / 2) + 1; return 'FIVB: ' + w + '-0' + (w > 2 ? ' o ' + w + '-' + (w - 2) : '') + ' = 3/0 · ' + w + '-' + (w - 1) + ' = 2/1'; }
  return 'FIVB: ganado 3 · perdido 0' + (m.tipo === 'fijos' ? ' · empate 1' : '');
}
const descDesempate = s => s.desempate === 'fivb' ? 'Desempate: puntos, partidos ganados, cociente de sets, cociente de puntos' : 'Desempate: puntos, cociente de puntos (PF/PC), puntos a favor';
const titulo = (s, base) => [base === undefined ? 'TABLA DE POSICIONES' : base, s.categoria, (s.rama || '').toUpperCase()].filter(Boolean).join(' ');

function crearTorneo(cfg) {
  const s = { id: uid(), creado: new Date().toISOString().slice(0, 10), torneo: cfg.torneo.trim(), categoria: (cfg.categoria || '').trim(), rama: cfg.rama || '',
    logo: cfg.logo || null, modalidad: cfg.modalidad, puntaje: cfg.puntaje, desempate: cfg.desempate || 'fivb', vueltas: cfg.vueltas || 1,
    clasifican: cfg.clasifican || 0, tercer: !!cfg.tercer, final_generada: false, grupos: cfg.grupos, partidos: [] };
  const all = Object.values(s.grupos).flat().map(norm);
  if (new Set(all).size !== all.length) throw new Error('Hay nombres de equipo repetidos');
  if (all.some(x => !x)) throw new Error('Falta el nombre de algún equipo');
  let n = 1;
  for (let v = 0; v < s.vueltas; v++) for (const [g, eqs] of Object.entries(s.grupos)) for (const [j, i, k] of rr(eqs.length)) {
    const jj = j + v * (eqs.length - 1 + eqs.length % 2);
    const [x, y] = v === 0 ? [eqs[i], eqs[k]] : [eqs[k], eqs[i]];
    s.partidos.push({ n: n++, fase: 'Grupos', grupo: g, jornada: jj, e1: x, e2: y, sets: null, foto: false, fecha: null });
  }
  return s;
}
const stats = sets => { let s1 = 0, s2 = 0, f = 0, c = 0; for (const [a, b] of sets) { if (a > b) s1++; else if (b > a) s2++; f += a; c += b; } return [s1, s2, f, c]; };
const byN = (s, n) => s.partidos.find(p => p.n === n);
function ref(s, src) { const [k, v] = src; if (k === 'T') return v; const q = byN(s, v); return k === 'W' ? ganador(s, q) : perdedor(s, q); }
function equipos(s, p) { return [p.e1 || (p.src1 ? ref(s, p.src1) : null), p.e2 || (p.src2 ? ref(s, p.src2) : null)]; }
function ganador(s, p) { if (!p || !p.sets) return null; const [e1, e2] = equipos(s, p); const [a, b] = stats(p.sets); return a > b ? e1 : b > a ? e2 : null; }
function perdedor(s, p) { const g = ganador(s, p); if (!g) return null; const [e1, e2] = equipos(s, p); return g === e1 ? e2 : e1; }
function etiqueta(s, p, lado) { const e = equipos(s, p)[lado]; if (e) return e; const [k, v] = p[lado ? 'src2' : 'src1']; return (k === 'W' ? 'Ganador #' : 'Perdedor #') + v; }
function marcador(p, corto) {
  if (!p.sets) return 'pendiente';
  if (p.sets.length === 1) return p.sets[0][0] + ' - ' + p.sets[0][1];
  const [a, b] = stats(p.sets); return corto ? a + ' - ' + b : a + ' - ' + b + '  (' + p.sets.map(x => x.join('-')).join(', ') + ')';
}
function puntosPartido(s, s1, s2) {
  const p = s.puntaje, m = s.modalidad;
  if (p.tipo === 'sets') return [s1, s2];
  if (p.tipo === 'partido') { if (s1 === s2) return [p.empate, p.empate]; return s1 > s2 ? [p.ganado, p.perdido] : [p.perdido, p.ganado]; }
  if (s1 === s2) return [1, 1];
  const w = Math.max(s1, s2), l = Math.min(s1, s2);
  const [a, b] = (m.tipo === 'mejor_de' && m.sets > 1 && l === w - 1) ? [2, 1] : [3, 0];
  return s1 > s2 ? [a, b] : [b, a];
}
/** Valida un marcador. Devuelve {error} o {avisos:[]} */
function validar(s, p, sets) {
  const m = s.modalidad, [e1, e2] = equipos(s, p);
  if (!e1 || !e2) return { error: 'Todavía no se conocen los equipos de este partido' };
  if (!sets.length) return { error: 'Escribe al menos un set' };
  for (const [a, b] of sets) if (!Number.isInteger(a) || !Number.isInteger(b) || a < 0 || b < 0) return { error: 'Los puntos deben ser números enteros' };
  if (sets.some(([a, b]) => a === b)) return { error: 'Un set no puede terminar empatado' };
  const [s1, s2] = stats(sets);
  if (m.tipo === 'fijos') { if (sets.length !== m.sets) return { error: 'Se deben jugar ' + m.sets + ' sets' }; }
  else {
    const w = Math.floor(m.sets / 2) + 1;
    if (Math.max(s1, s2) !== w || sets.length > m.sets) return { error: m.sets === 1 ? 'Escribe el marcador del set' : 'Al mejor de ' + m.sets + ', un equipo debe ganar ' + w + ' sets' };
    const [p1, p2] = stats(sets.slice(0, -1)); if (p1 >= w || p2 >= w) return { error: 'Sobran sets: el partido ya estaba definido' };
  }
  if (p.fase !== 'Grupos' && s1 === s2) return { error: 'En fase final no puede haber empate' };
  const avisos = [];
  sets.forEach(([a, b], i) => {
    if (a === b) avisos.push('E'); 
    const obj = (m.tipo === 'mejor_de' && m.sets > 1 && i === m.sets - 1) ? m.pts_ultimo : m.pts_set;
    const w = Math.max(a, b), l = Math.min(a, b);
    if (w < obj) avisos.push('Set ' + (i + 1) + ': el ganador tiene menos de ' + obj + ' puntos');
    else if (w > obj && w - l !== 2) avisos.push('Set ' + (i + 1) + ': pasó de ' + obj + ' sin diferencia de 2');
  });
  if (avisos.includes('E')) return { error: 'Un set no puede terminar empatado' };
  return { avisos };
}
function posiciones(s, grupo) {
  const out = {};
  for (const [g, eqs] of Object.entries(s.grupos)) {
    if (grupo && g !== grupo) continue;
    const T = {}; eqs.forEach(e => T[e] = { eq: e, grupo: g, pj: 0, pg: 0, pp: 0, pe: 0, sg: 0, sp: 0, pf: 0, pc: 0, pts: 0 });
    for (const p of s.partidos) {
      if (p.fase !== 'Grupos' || p.grupo !== g || !p.sets) continue;
      const [s1, s2, f, c] = stats(p.sets), [q1, q2] = puntosPartido(s, s1, s2);
      for (const [e, a, b, fa, fc, q] of [[p.e1, s1, s2, f, c, q1], [p.e2, s2, s1, c, f, q2]]) {
        const t = T[e]; if (!t) continue; t.pj++; t.sg += a; t.sp += b; t.pf += fa; t.pc += fc; t.pts += q;
        if (a > b) t.pg++; else if (a < b) t.pp++; else t.pe++;
      }
    }
    for (const t of Object.values(T)) { t.cs = t.sp ? t.sg / t.sp : (t.sg ? Infinity : 0); t.cp = t.pc ? t.pf / t.pc : (t.pf ? Infinity : 0); }
    out[g] = Object.values(T).sort((a, b) => cmp(clave(s, a), clave(s, b)) || eqs.indexOf(a.eq) - eqs.indexOf(b.eq));
  }
  return out;
}
const rq = x => -(x === Infinity ? 1e9 : Math.round(x * 1e5) / 1e5);
const clave = (s, t) => s.desempate === 'fivb' ? [-t.pts, -t.pg, rq(t.cs), rq(t.cp)] : [-t.pts, rq(t.cp), -t.pf];
const cmp = (a, b) => { for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return a[i] - b[i]; return 0; };
const fq = x => x === Infinity ? 'MAX' : x.toFixed(3);
function ordenBracket(P) { let o = [1]; while (o.length < P) { const m = o.length * 2 + 1; o = o.flatMap(a => [a, m - a]); } return o; }
const nombreRonda = k => ({ 2: 'Final', 4: 'Semifinal', 8: 'Cuartos de final', 16: 'Octavos de final' })[k] || 'Ronda de ' + k;
const gruposCompletos = s => s.partidos.every(p => p.fase !== 'Grupos' || p.sets);
function generarFinal(s) {
  if (!s.clasifican) throw new Error('Este torneo no tiene fase final');
  if (s.final_generada) throw new Error('La fase final ya fue generada');
  const pos = posiciones(s), K = s.clasifican;
  const cl = [];
  for (const rows of Object.values(pos)) rows.slice(0, K).forEach((t, i) => cl.push(Object.assign({}, t, { pos: i + 1 })));
  cl.sort((a, b) => a.pos - b.pos || cmp(clave(s, a), clave(s, b)));
  const Q = cl.length; if (Q < 2) throw new Error('Se necesitan al menos 2 clasificados');
  const P = 1 << Math.ceil(Math.log2(Q)), order = ordenBracket(P), pares = [];
  for (let i = 0; i < P; i += 2) pares.push([order[i], order[i + 1]]);
  const seed = k => k <= Q ? cl[k - 1] : null;
  pares.forEach((par, i) => {
    const [x, y] = par;
    if (seed(y) && seed(x).grupo === seed(y).grupo) {
      for (let j = pares.length - 1; j >= 0; j--) {
        if (j === i) continue; const [u, v] = pares[j];
        if (seed(v) && seed(v).grupo !== seed(x).grupo && seed(y).grupo !== seed(u).grupo) { par[1] = v; pares[j][1] = y; break; }
      }
    }
  });
  let n = Math.max(...s.partidos.map(p => p.n)) + 1, entradas = [], ronda = 1;
  const nueva = o => Object.assign({ sets: null, foto: false, fecha: null }, o);
  for (const [x, y] of pares) {
    if (!seed(y)) { entradas.push(['T', seed(x).eq]); continue; }
    s.partidos.push(nueva({ n, fase: nombreRonda(P), ronda, e1: seed(x).eq, e2: seed(y).eq, nota: seed(x).pos + '.º ' + seed(x).grupo + ' vs ' + seed(y).pos + '.º ' + seed(y).grupo }));
    entradas.push(['W', n++]);
  }
  let semis = P === 4 ? entradas.filter(e => e[0] === 'W').map(e => e[1]) : [];
  while (entradas.length > 1) {
    ronda++; const nombre = nombreRonda(entradas.length), nuevas = [];
    if (entradas.length === 2 && s.tercer && semis.length === 2) s.partidos.push(nueva({ n: n++, fase: 'Tercer puesto', ronda, src1: ['L', semis[0]], src2: ['L', semis[1]] }));
    for (let i = 0; i < entradas.length; i += 2) { s.partidos.push(nueva({ n, fase: nombre, ronda, src1: entradas[i], src2: entradas[i + 1] })); nuevas.push(['W', n++]); }
    if (entradas.length === 4) semis = nuevas.map(e => e[1]);
    entradas = nuevas;
  }
  s.final_generada = true;
  return cl;
}
function borrarFinal(s) { s.partidos = s.partidos.filter(p => p.fase === 'Grupos'); s.final_generada = false; }
function podio(s) {
  const f = s.partidos.find(p => p.fase === 'Final'), t = s.partidos.find(p => p.fase === 'Tercer puesto'), out = [];
  if (f && f.sets) out.push(['Campeón', ganador(s, f)], ['Subcampeón', perdedor(s, f)]);
  if (t && t.sets) out.push(['Tercer puesto', ganador(s, t)]);
  return out;
}
const slug = t => norm(t).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || 'torneo';

// ------------------------------------------------------------ PDF (sin dependencias)
const CP1252 = { 0x20AC: 128, 0x201A: 130, 0x0192: 131, 0x201E: 132, 0x2026: 133, 0x2020: 134, 0x2021: 135, 0x02C6: 136, 0x2030: 137, 0x0160: 138, 0x2039: 139, 0x0152: 140, 0x017D: 142, 0x2018: 145, 0x2019: 146, 0x201C: 147, 0x201D: 148, 0x2022: 149, 0x2013: 150, 0x2014: 151, 0x02DC: 152, 0x2122: 153, 0x0161: 154, 0x203A: 155, 0x0153: 156, 0x017E: 158, 0x0178: 159 };
const enc = ch => { const c = ch.codePointAt(0); if (c < 128 || (c >= 160 && c < 256)) return c; return CP1252[c] || 63; };
function textW(str, size, bold) { const w = WIDTHS[bold ? 'Helvetica-Bold' : 'Helvetica']; let t = 0; for (const ch of String(str)) { const c = enc(ch); t += c >= 32 ? w[c - 32] : 556; } return t * size / 1000; }
function hex(c) { c = c.replace('#', ''); return [0, 2, 4].map(i => (parseInt(c.substr(i, 2), 16) / 255).toFixed(3)).join(' '); }
function b64ToBytes(b64) { if (typeof atob === 'function') { const s = atob(b64), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u; } return new Uint8Array(Buffer.from(b64, 'base64')); }
class PDF {
  constructor() { this.W = 595.28; this.H = 841.89; this.pages = []; this.images = []; this.cur = null; }
  addPage() { this.cur = []; this.pages.push(this.cur); return this; }
  _y(y) { return (this.H - y).toFixed(2); }
  rect(x, y, w, h, fill, stroke, lw) {
    const o = this.cur; o.push('q');
    if (fill) o.push(hex(fill) + ' rg'); if (stroke) o.push(hex(stroke) + ' RG ' + (lw || 0.5) + ' w');
    o.push(x.toFixed(2) + ' ' + this._y(y + h) + ' ' + w.toFixed(2) + ' ' + h.toFixed(2) + ' re ' + (fill && stroke ? 'B' : fill ? 'f' : 'S')); o.push('Q');
  }
  line(x1, y1, x2, y2, color, lw) { this.cur.push('q ' + hex(color) + ' RG ' + (lw || 0.5) + ' w ' + x1.toFixed(2) + ' ' + this._y(y1) + ' m ' + x2.toFixed(2) + ' ' + this._y(y2) + ' l S Q'); }
  text(x, y, str, size, opt) {
    opt = opt || {}; str = String(str == null ? '' : str);
    if (opt.maxW) { while (str.length > 1 && textW(str, size, opt.bold) > opt.maxW) str = str.slice(0, -2) + '…'; }
    const w = textW(str, size, opt.bold);
    if (opt.align === 'center') x -= w / 2; else if (opt.align === 'right') x -= w;
    let e = ''; for (const ch of str) { const c = enc(ch); e += (c === 40 || c === 41 || c === 92) ? '\\' + String.fromCharCode(c) : String.fromCharCode(c); }
    this.cur.push('BT ' + hex(opt.color || '#000000') + ' rg /' + (opt.bold ? 'F2' : 'F1') + ' ' + size + ' Tf ' + x.toFixed(2) + ' ' + this._y(y) + ' Td (' + e + ') Tj ET');
  }
  /** jpeg: Uint8Array o dataURL JPEG; iw/ih tamaño en píxeles */
  image(jpeg, iw, ih, x, y, w, h) {
    if (typeof jpeg === 'string') jpeg = b64ToBytes(jpeg.split(',')[1]);
    const id = this.images.length; this.images.push({ data: jpeg, w: iw, h: ih });
    this.cur.push('q ' + w.toFixed(2) + ' 0 0 ' + h.toFixed(2) + ' ' + x.toFixed(2) + ' ' + this._y(y + h) + ' cm /Im' + id + ' Do Q');
  }
  output() {
    const chunks = [], offs = []; let len = 0;
    const bin = s => { const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i) & 255; return u; };
    const push = u => { chunks.push(u); len += u.length; };
    const objs = []; // cada obj: [string] o [string, bytes, string]
    const add = parts => { objs.push(parts); return objs.length; };
    const cat = add(null), pagesId = add(null);
    const f1 = add(['<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>']);
    const f2 = add(['<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>']);
    const imgIds = this.images.map(im => add(['<< /Type /XObject /Subtype /Image /Width ' + im.w + ' /Height ' + im.h + ' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ' + im.data.length + ' >>\nstream\n', im.data, '\nendstream']));
    const xo = imgIds.length ? '/XObject << ' + imgIds.map((id, i) => '/Im' + i + ' ' + id + ' 0 R').join(' ') + ' >>' : '';
    const kids = [];
    for (const pg of this.pages) {
      const content = pg.join('\n');
      const cid = add(['<< /Length ' + content.length + ' >>\nstream\n' + content + '\nendstream']);
      kids.push(add(['<< /Type /Page /Parent ' + pagesId + ' 0 R /MediaBox [0 0 ' + this.W + ' ' + this.H + '] /Contents ' + cid + ' 0 R /Resources << /Font << /F1 ' + f1 + ' 0 R /F2 ' + f2 + ' 0 R >> ' + xo + ' >> >>']));
    }
    objs[cat - 1] = ['<< /Type /Catalog /Pages ' + pagesId + ' 0 R >>'];
    objs[pagesId - 1] = ['<< /Type /Pages /Kids [' + kids.map(k => k + ' 0 R').join(' ') + '] /Count ' + kids.length + ' >>'];
    push(bin('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n'));
    objs.forEach((parts, i) => { offs.push(len); push(bin((i + 1) + ' 0 obj\n')); for (const p of parts) push(typeof p === 'string' ? bin(p) : p); push(bin('\nendobj\n')); });
    const xref = len;
    let x = 'xref\n0 ' + (objs.length + 1) + '\n0000000000 65535 f \n'; offs.forEach(o => x += String(o).padStart(10, '0') + ' 00000 n \n');
    push(bin(x + 'trailer\n<< /Size ' + (objs.length + 1) + ' /Root ' + cat + ' 0 R >>\nstartxref\n' + xref + '\n%%EOF'));
    const out = new Uint8Array(len); let o = 0; for (const c of chunks) { out.set(c, o); o += c.length; } return out;
  }
}
/** fotos: { [n]: {data: dataURL jpeg, w, h} } */
function informePDF(s, fotos) {
  fotos = fotos || {};
  const NAVY = '#1F3864', GRAY = '#D9D9D9', LINE = '#BFBFBF', MUTE = '#595959', GOLD = '#FFF2CC';
  const pdf = new PDF(), M = 40, CW = pdf.W - 2 * M; let y = 0;
  const multi = s.modalidad.sets > 1, emp = s.modalidad.tipo === 'fijos';
  const header = t => {
    pdf.addPage(); y = M;
    if (s.logo) { const r = Math.min(86 / s.logo.w, 54 / s.logo.h); pdf.image(s.logo.data, s.logo.w, s.logo.h, M, y, s.logo.w * r, s.logo.h * r); }
    const size = textW(t, 17, true) > CW - 200 ? 13 : 17;
    pdf.text(pdf.W / 2, y + 33, t, size, { bold: true, align: 'center', maxW: CW - 190 });
    y += 64;
  };
  const ensure = h => { if (y + h > pdf.H - M - 20) return false; return true; };
  const table = (cols, rows, widths, boldCols, opts) => {
    opts = opts || {}; const rh = opts.rh || 17, fs = opts.fs || 8.5; let x = M;
    pdf.rect(M, y, CW, rh, NAVY);
    cols.forEach((c, i) => { pdf.text(x + widths[i] / 2, y + rh / 2 + fs * 0.36, c, fs, { bold: true, color: '#FFFFFF', align: 'center', maxW: widths[i] - 4 }); x += widths[i]; });
    y += rh;
    rows.forEach((r, ri) => {
      if (ri % 2 === 0) pdf.rect(M, y, CW, rh, GRAY);
      x = M; r.forEach((v, i) => { pdf.text(x + widths[i] / 2, y + rh / 2 + fs * 0.36, v, fs, { bold: boldCols.includes(i), align: 'center', maxW: widths[i] - 4 }); x += widths[i]; });
      pdf.rect(M, y, CW, rh, null, LINE, 0.4); x = M; widths.slice(0, -1).forEach(w => { x += w; pdf.line(x, y, x, y + rh, LINE, 0.4); });
      if (opts.cut && ri + 1 === opts.cut) pdf.line(M, y + rh, M + CW, y + rh, NAVY, 1.6);
      y += rh;
    });
  };
  const sub = t => { pdf.text(pdf.W / 2, y, t, 8, { color: MUTE, align: 'center', maxW: CW }); y += 12; };
  const h2 = t => { pdf.text(M, y + 10, t, 11.5, { bold: true, color: NAVY }); y += 16; };
  const jug = s.partidos.filter(p => p.sets).length, tot = s.partidos.length;
  const parcial = jug < tot || (s.clasifican && !s.final_generada);
  // 1. posiciones
  header(titulo(s));
  sub(s.torneo + ' · ' + descModalidad(s.modalidad) + (parcial ? ' · INFORME PARCIAL' : ''));
  const pod = podio(s);
  if (pod.length) {
    const w = CW / pod.length; pdf.rect(M, y, CW, 40, GOLD, NAVY, 0.8);
    pod.forEach(([k, v], i) => { pdf.text(M + w * i + w / 2, y + 14, k.toUpperCase(), 8, { bold: true, color: NAVY, align: 'center' }); pdf.text(M + w * i + w / 2, y + 31, v, 12.5, { bold: true, align: 'center', maxW: w - 8 }); });
    y += 50;
  }
  const cols = ['POS', 'EQUIPO', 'PJ', 'PG', 'PP'].concat(emp ? ['PE'] : [], multi ? ['SG', 'SP', 'CS'] : [], ['PF', 'PC', 'CP', 'TOTAL']);
  const nn = cols.length - 2, wpos = 32, wn = 38, weq = CW - wpos - nn * wn, widths = [wpos, weq].concat(Array(nn).fill(wn));
  const P = posiciones(s);
  for (const [g, rows] of Object.entries(P)) {
    const h = 16 + 17 * (rows.length + 1) + 6;
    if (!ensure(h)) header(titulo(s));
    h2('GRUPO ' + g);
    table(cols, rows.map((t, i) => [i + 1, t.eq, t.pj, t.pg, t.pp].concat(emp ? [t.pe] : [], multi ? [t.sg, t.sp, fq(t.cs)] : [], [t.pf, t.pc, fq(t.cp), t.pts])), widths, [0, 1, cols.length - 1], { cut: s.clasifican });
    y += 6;
  }
  y += 4; sub(descPuntaje(s) + ' · ' + descDesempate(s)); if (s.clasifican) sub('Clasifican ' + s.clasifican + ' por grupo (línea azul)');
  // 2. resultados
  const mw = multi ? 120 : 64;
  const tablaPartidos = (ps, conJ) => {
    const c = ['#'].concat(conJ ? ['J'] : [], ['EQUIPO 1', 'MARCADOR', 'EQUIPO 2', 'GANADOR']);
    const rest = CW - (conJ ? 50 : 26) - mw, w = [26].concat(conJ ? [24] : [], [rest * 0.34, mw, rest * 0.34, rest * 0.32]);
    table(c, ps.map(p => [p.n].concat(conJ ? [p.jornada] : [], [etiqueta(s, p, 0), marcador(p), etiqueta(s, p, 1), ganador(s, p) || (p.sets ? 'Empate' : '')])), w, [c.length - 3, c.length - 1], { fs: multi ? 7.8 : 8.5 });
    y += 6;
  };
  header(titulo(s, 'RESULTADOS'));
  for (const g of Object.keys(s.grupos)) {
    const ps = s.partidos.filter(p => p.fase === 'Grupos' && p.grupo === g);
    if (!ensure(16 + 17 * (ps.length + 1))) header(titulo(s, 'RESULTADOS'));
    h2('GRUPO ' + g); tablaPartidos(ps, true);
  }
  const ko = s.partidos.filter(p => p.fase !== 'Grupos');
  if (ko.length) {
    header(titulo(s, 'FASE FINAL'));
    const fases = [...new Set(ko.map(p => p.fase))];
    const orden = fases.filter(f => f !== 'Tercer puesto' && f !== 'Final').concat(['Tercer puesto', 'Final'].filter(f => fases.includes(f)));
    for (const f of orden) { const ps = ko.filter(p => p.fase === f); if (!ensure(16 + 17 * (ps.length + 1))) header(titulo(s, 'FASE FINAL')); h2(f.toUpperCase()); tablaPartidos(ps, false); }
  }
  // 3. soportes
  const conFoto = s.partidos.filter(p => p.foto && fotos[p.n]);
  const sinFoto = s.partidos.filter(p => p.sets && !(p.foto && fotos[p.n])).map(p => '#' + p.n);
  if (conFoto.length || sinFoto.length) {
    const cw = (CW - 16) / 2;
    for (let k = 0; k < Math.max(conFoto.length, 1); k += 4) {
      header(titulo(s, 'SOPORTES'));
      if (k === 0 && sinFoto.length) sub('Partidos sin foto de soporte: ' + sinFoto.join(', '));
      const top = y + 4, ch = (pdf.H - M - 24 - top) / 2 - 34;
      conFoto.slice(k, k + 4).forEach((p, i) => {
        const f = fotos[p.n], cx = M + (i % 2) * (cw + 16), cy = top + Math.floor(i / 2) * (ch + 34);
        const r = Math.min(cw / f.w, ch / f.h), w = f.w * r, h = f.h * r;
        pdf.image(f.data, f.w, f.h, cx + (cw - w) / 2, cy + (ch - h), w, h);
        const fase = p.fase === 'Grupos' ? 'Grupo ' + p.grupo : p.fase;
        pdf.text(cx + cw / 2, cy + ch + 12, 'Partido #' + p.n + ' · ' + fase, 8.5, { bold: true, align: 'center', maxW: cw });
        pdf.text(cx + cw / 2, cy + ch + 24, etiqueta(s, p, 0) + '  ' + marcador(p, true) + '  ' + etiqueta(s, p, 1) + (p.fecha ? ' · ' + p.fecha : ''), 8.5, { align: 'center', maxW: cw });
      });
    }
  }
  // pie de página
  pdf.pages.forEach((pg, i) => { pdf.cur = pg; pdf.text(M, pdf.H - 22, s.torneo + ' · ' + titulo(s, ''), 7.5, { color: '#808080', maxW: CW - 80 }); pdf.text(pdf.W - M, pdf.H - 22, 'Página ' + (i + 1) + ' de ' + pdf.pages.length, 7.5, { color: '#808080', align: 'right' }); });
  return pdf.output();
}

// ------------------------------------------------------------ XLSX (zip sin compresión)
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
const crc32 = u => { let c = 0xFFFFFFFF; for (let i = 0; i < u.length; i++) c = CRC[(c ^ u[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
function zip(files) {
  const te = new TextEncoder(), parts = [], cen = []; let off = 0;
  const u16 = v => [v & 255, (v >> 8) & 255], u32 = v => [v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255];
  for (const [name, str] of files) {
    const nb = te.encode(name), data = te.encode(str), crc = crc32(data);
    const h = new Uint8Array([0x50, 0x4b, 3, 4, ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(nb.length), ...u16(0)]);
    parts.push(h, nb, data);
    cen.push(new Uint8Array([0x50, 0x4b, 1, 2, ...u16(20), ...u16(20), ...u16(0x0800), ...u16(0), ...u16(0), ...u16(0x21), ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(nb.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(off)]), nb);
    off += h.length + nb.length + data.length;
  }
  const cl = cen.reduce((a, b) => a + b.length, 0);
  const end = new Uint8Array([0x50, 0x4b, 5, 6, 0, 0, 0, 0, ...u16(files.length), ...u16(files.length), ...u32(cl), ...u32(off), 0, 0]);
  const all = parts.concat(cen, [end]), out = new Uint8Array(all.reduce((a, b) => a + b.length, 0)); let o = 0;
  for (const p of all) { out.set(p, o); o += p.length; } return out;
}
const xe = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const colL = i => { let s = ''; i++; while (i) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
// estilos: 0 normal,1 encabezado,2 celda,3 celda gris,4 negrita,5 negrita gris,6 num,7 num gris,8 título,9 subtítulo grupo,10 nota
const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>' +
 '<fonts count="6"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="16"/><color rgb="FF1F3864"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FF1F3864"/><name val="Calibri"/></font><font><i/><sz val="10"/><color rgb="FF595959"/><name val="Calibri"/></font></fonts>' +
 '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/></patternFill></fill></fills>' +
 '<borders count="2"><border/><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom></border></borders>' +
 '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="11"><xf/>' +
 '<xf fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
 '<xf borderId="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
 '<xf fillId="3" borderId="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
 '<xf fontId="2" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
 '<xf fontId="2" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
 '<xf numFmtId="164" borderId="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
 '<xf numFmtId="164" fillId="3" borderId="1" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
 '<xf fontId="3" applyFont="1"/><xf fontId="4" applyFont="1"/><xf fontId="5" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
function sheetXML(rows, widths) {
  // rows: array de arrays de celdas {v, s} | null
  let x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>';
  if (widths) x += '<cols>' + widths.map((w, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols>';
  x += '<sheetData>';
  rows.forEach((r, ri) => {
    if (!r) return; x += '<row r="' + (ri + 1) + '">';
    r.forEach((c, ci) => {
      if (c == null) return; const ref = colL(ci) + (ri + 1), st = c.s ? ' s="' + c.s + '"' : '';
      if (c.v === '' || c.v == null) x += '<c r="' + ref + '"' + st + '/>';
      else if (typeof c.v === 'number' && isFinite(c.v)) x += '<c r="' + ref + '"' + st + '><v>' + c.v + '</v></c>';
      else x += '<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' + xe(c.v === Infinity ? 'MAX' : c.v) + '</t></is></c>';
    });
    x += '</row>';
  });
  return x + '</sheetData><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="portrait" fitToWidth="1" fitToHeight="0"/></worksheet>';
}
function informeXLSX(s) {
  const multi = s.modalidad.sets > 1, emp = s.modalidad.tipo === 'fijos', NS = s.modalidad.sets;
  const C = (v, s_) => ({ v, s: s_ }), Z = (v, z, bold, num) => C(v, num ? (z ? 7 : 6) : bold ? (z ? 5 : 4) : (z ? 3 : 2));
  const sheets = [];
  // Equipos
  let R = [[null, C(s.torneo + ' · ' + titulo(s, ''), 8)], null];
  [['Modalidad', descModalidad(s.modalidad)], ['Puntaje', descPuntaje(s)], ['Desempate', descDesempate(s).replace('Desempate: ', '')], ['Fase final', s.clasifican ? 'Clasifican ' + s.clasifican + ' por grupo' + (s.tercer ? ' + 3.er puesto' : '') : 'No']].forEach(([k, v]) => R.push([null, C(k, 9), C(v)]));
  R.push(null);
  const gs = Object.entries(s.grupos), maxT = Math.max(...gs.map(g => g[1].length));
  const hr = [null]; gs.forEach(([g]) => { hr.push(C('GRUPO ' + g, 1), null); }); R.push(hr);
  for (let i = 0; i < maxT; i++) { const r = [null]; gs.forEach(([, eqs]) => r.push(eqs[i] ? Z(eqs[i], i % 2, true) : null, null)); R.push(r); }
  sheets.push(['Equipos', sheetXML(R, [2].concat(...gs.map(() => [24, 2])))]);
  // Jornada
  R = [[null, C(titulo(s, 'RESULTADOS'), 8)], null];
  const hj = ['#', 'Fase', 'J', 'EQUIPO 1'].concat([...Array(NS)].map((_, i) => 'S' + (i + 1) + ' E1'), ['SETS E1', 'SETS E2'], [...Array(NS)].map((_, i) => 'S' + (i + 1) + ' E2'), ['EQUIPO 2', 'GANADOR', 'Fecha']);
  R.push([null].concat(hj.map(h => C(h, 1))));
  s.partidos.forEach((p, i) => {
    const z = i % 2, st = p.sets || [], [a, b] = st.length ? stats(st) : ['', ''];
    R.push([null, Z(p.n, z), Z(p.fase === 'Grupos' ? 'Grupo ' + p.grupo : p.fase, z), Z(p.jornada || '', z), Z(etiqueta(s, p, 0), z, true)]
      .concat([...Array(NS)].map((_, k) => Z(st[k] ? st[k][0] : '', z)), [Z(a, z, true), Z(b, z, true)], [...Array(NS)].map((_, k) => Z(st[k] ? st[k][1] : '', z)),
        [Z(etiqueta(s, p, 1), z, true), Z(ganador(s, p) || (st.length ? 'Empate' : ''), z, true), Z(p.fecha || '', z)]));
  });
  sheets.push(['Jornada', sheetXML(R, [2, 5, 16, 5, 20].concat(Array(NS).fill(7), [9, 9], Array(NS).fill(7), [20, 20, 12]))]);
  // Tabla
  const P = posiciones(s);
  const full = ['POS', 'EQUIPO', 'PARTIDOS JUGADOS', 'PARTIDOS GANADOS', 'PARTIDOS PERDIDOS'].concat(emp ? ['PARTIDOS EMPATADOS'] : [], multi ? ['SETS GANADOS', 'SETS PERDIDOS', 'COCIENTE DE SETS'] : [], ['PUNTOS A FAVOR', 'PUNTOS EN CONTRA', 'COCIENTE DE PUNTOS', 'PUNTOS']);
  const keys = ['pj', 'pg', 'pp'].concat(emp ? ['pe'] : [], multi ? ['sg', 'sp', 'cs'] : [], ['pf', 'pc', 'cp', 'pts']);
  R = [[null, C('TABLA DE RESULTADOS POR GRUPO', 8)], null];
  for (const [g, eqs] of gs) {
    R.push([null, C('GRUPO ' + g, 9)]); R.push([null].concat(full.map(h => C(h, 1))));
    const pos = {}; P[g].forEach((t, i) => pos[t.eq] = i + 1);
    eqs.forEach((e, i) => { const t = P[g].find(x => x.eq === e), z = i % 2; R.push([null, Z(pos[e], z), Z(e, z, true)].concat(keys.map(k => Z(t[k] === Infinity ? 'MAX' : t[k], z, k === 'pts', k === 'cs' || k === 'cp')))); });
    R.push(null);
  }
  R.push([null, C(descPuntaje(s) + ' · ' + descDesempate(s), 10)]);
  sheets.push(['Tabla', sheetXML(R, [2, 6, 20].concat(Array(full.length - 2).fill(12)))]);
  // Tabla final
  const short = ['POS', 'EQUIPO', 'PJ', 'PG', 'PP'].concat(emp ? ['PE'] : [], multi ? ['SG', 'SP', 'CS'] : [], ['PF', 'PC', 'CP', 'TOTAL']);
  R = [[null, C(titulo(s), 8)], [null, C(s.torneo + ' · ' + descModalidad(s.modalidad), 10)], null];
  const pod = podio(s); if (pod.length) { R.push([null].concat(...pod.map(([k, v]) => [C(k + ': ' + v, 4), null, null]))); R.push(null); }
  for (const [g] of gs) {
    R.push([null, C('GRUPO ' + g, 9)]); R.push([null].concat(short.map(h => C(h, 1))));
    P[g].forEach((t, i) => { const z = i % 2; R.push([null, Z(i + 1, z, true), Z(t.eq, z, true)].concat(keys.map(k => Z(t[k] === Infinity ? 'MAX' : t[k], z, k === 'pts', k === 'cs' || k === 'cp')))); });
    R.push(null);
  }
  sheets.push(['Tabla final', sheetXML(R, [2, 6, 20].concat(Array(short.length - 2).fill(8)))]);
  const ko = s.partidos.filter(p => p.fase !== 'Grupos');
  if (ko.length) {
    R = [[null, C(titulo(s, 'FASE FINAL'), 8)], null, [null].concat(['#', 'FASE', 'EQUIPO 1', 'MARCADOR', 'EQUIPO 2', 'GANADOR'].map(h => C(h, 1)))];
    ko.forEach((p, i) => { const z = i % 2; R.push([null, Z(p.n, z), Z(p.fase, z), Z(etiqueta(s, p, 0), z, true), Z(marcador(p), z, true), Z(etiqueta(s, p, 1), z, true), Z(ganador(s, p) || '', z, true)]); });
    sheets.push(['Fase final', sheetXML(R, [2, 6, 18, 20, 24, 20, 20])]);
  }
  const files = [
    ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') + '</Types>'],
    ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + sheets.map((sh, i) => '<sheet name="' + xe(sh[0]) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map((_, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
    ['xl/styles.xml', STYLES],
  ].concat(sheets.map((sh, i) => ['xl/worksheets/sheet' + (i + 1) + '.xml', sh[1]]));
  return zip(files);
}
G.Core = { norm, uid, rr, MODALIDADES, descModalidad, descPuntaje, descDesempate, titulo, crearTorneo, stats, byN, equipos, ganador, perdedor, etiqueta, marcador,
  validar, posiciones, fq, generarFinal, borrarFinal, gruposCompletos, podio, slug, informePDF, informeXLSX, PDF, zip };
})(typeof window !== 'undefined' ? window : globalThis);
