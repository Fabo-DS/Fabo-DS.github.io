// SPDX-License-Identifier: GPL-3.0-or-later
// Visor de planos DXF (AutoCAD) sin dependencias: lee el DXF de texto, lo pasa a líneas y
// textos en coordenadas del dibujo y lo dibuja en un <canvas> con zoom y desplazamiento
// (rueda, arrastre, pellizco). Sólo lectura. Funciona sin señal con la copia del equipo.
//
//   parseDxf(texto)            -> { capas, bloques, entidades, unidades }
//   aplanar(dxf)               -> { prims, capas }  (líneas/textos ya transformados)
//   montarVisorDxf(div, texto) -> { destruir() }

// ---------- lectura ----------
export function esDxfBinario(texto) { return String(texto).startsWith("AutoCAD Binary DXF"); }

function pares(texto) {
  const l = String(texto).split(/\r\n|\r|\n/);
  const out = [];
  for (let i = 0; i + 1 < l.length; i += 2) {
    const c = parseInt(l[i].trim(), 10);
    if (Number.isNaN(c)) { i -= 1; continue; } // línea suelta: se vuelve a alinear
    out.push([c, l[i + 1]]);
  }
  return out;
}

const num = (v) => { const n = parseFloat(v); return Number.isFinite(n) ? n : 0; };

// Agrupa los pares en registros que empiezan con código 0.
function registros(ps, desde, hasta) {
  const regs = [];
  let cur = null;
  for (let i = desde; i < hasta; i++) {
    const [c, v] = ps[i];
    if (c === 0) { cur = { tipo: v.trim(), g: [] }; regs.push(cur); }
    else if (cur) cur.g.push([c, v]);
  }
  return regs;
}

const val = (r, c, def) => { const p = r.g.find((x) => x[0] === c); return p ? p[1] : def; };
const nval = (r, c, def = 0) => { const p = r.g.find((x) => x[0] === c); return p ? num(p[1]) : def; };

export function parseDxf(texto) {
  if (esDxfBinario(texto)) throw new Error("es un DXF binario; guárdalo como DXF ASCII o súbelo como DWG");
  const ps = pares(texto);
  // Secciones
  const secciones = {};
  for (let i = 0; i < ps.length; i++) {
    if (ps[i][0] === 0 && ps[i][1].trim() === "SECTION" && ps[i + 1]?.[0] === 2) {
      const nombre = ps[i + 1][1].trim();
      let j = i + 2;
      while (j < ps.length && !(ps[j][0] === 0 && ps[j][1].trim() === "ENDSEC")) j++;
      secciones[nombre] = [i + 2, j];
      i = j;
    }
  }
  let unidades = 0;
  if (secciones.HEADER) {
    const [a, b] = secciones.HEADER;
    for (let i = a; i < b; i++) if (ps[i][0] === 9 && ps[i][1].trim() === "$INSUNITS" && ps[i + 1]) unidades = num(ps[i + 1][1]);
  }
  const capas = {};
  if (secciones.TABLES) {
    for (const r of registros(ps, ...secciones.TABLES)) {
      if (r.tipo !== "LAYER") continue;
      const nombre = val(r, 2, "0").trim();
      const color = nval(r, 62, 7);
      const tc = val(r, 420);
      capas[nombre] = { nombre, color: Math.abs(color) || 7, rgb: tc != null ? rgbDe(num(tc)) : null,
        visible: color >= 0 && !(nval(r, 70) & 1) };
    }
  }
  const bloques = {};
  if (secciones.BLOCKS) {
    let b = null;
    for (const r of registros(ps, ...secciones.BLOCKS)) {
      if (r.tipo === "BLOCK") { b = { nombre: val(r, 2, "").trim(), x: nval(r, 10), y: nval(r, 20), regs: [] }; bloques[b.nombre] = b; }
      else if (r.tipo === "ENDBLK") b = null;
      else if (b) b.regs.push(r);
    }
    for (const k in bloques) bloques[k].entidades = entidadesDe(bloques[k].regs);
  }
  const entidades = secciones.ENTITIES ? entidadesDe(registros(ps, ...secciones.ENTITIES)) : [];
  return { capas, bloques, entidades, unidades };
}

// Junta POLYLINE+VERTEX…SEQEND e INSERT+ATTRIB…SEQEND en una sola entidad.
function entidadesDe(regs) {
  const out = [];
  for (let i = 0; i < regs.length; i++) {
    const r = regs[i];
    if (r.tipo === "POLYLINE" || (r.tipo === "INSERT" && nval(r, 66) === 1)) {
      r.hijos = [];
      while (i + 1 < regs.length && regs[i + 1].tipo !== "SEQEND" && (regs[i + 1].tipo === "VERTEX" || regs[i + 1].tipo === "ATTRIB")) r.hijos.push(regs[++i]);
      if (regs[i + 1]?.tipo === "SEQEND") i++;
    }
    out.push(r);
  }
  return out;
}

// ---------- colores ----------
const rgbDe = (n) => "#" + (n & 0xffffff).toString(16).padStart(6, "0");
const FIJOS = { 1: "#ff0000", 2: "#ffff00", 3: "#00ff00", 4: "#00ffff", 5: "#0000ff", 6: "#ff00ff", 7: "#ffffff", 8: "#808080", 9: "#c0c0c0",
  250: "#333333", 251: "#505050", 252: "#696969", 253: "#828282", 254: "#bebebe", 255: "#ffffff" };
export function colorAci(i) {
  if (FIJOS[i]) return FIJOS[i];
  if (i < 10 || i > 249) return "#ffffff";
  const h = Math.floor((i - 10) / 10) * 15, k = (i - 10) % 10;
  const v = [1, 1, 0.8, 0.8, 0.6, 0.6, 0.5, 0.5, 0.3, 0.3][k], claro = k % 2 === 1;
  // HSV (s=1) y, en los impares, mezcla al 50 % con blanco escalado por v.
  const f = (n) => { const kk = (n + h / 60) % 6; return 1 - Math.max(0, Math.min(kk, 4 - kk, 1)); };
  return "#" + [5, 3, 1].map((n) => {
    let c = f(n); if (claro) c = c + (1 - c) * 0.5;
    return Math.floor(c * v * 255 + 1e-6).toString(16).padStart(2, "0");
  }).join("");
}

// ---------- geometría ----------
const I = [1, 0, 0, 1, 0, 0];
const mul = (a, b) => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
  a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];
const ap = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];

function arco(cx, cy, r, a0, a1, out) { // radianes, sentido antihorario
  while (a1 <= a0) a1 += Math.PI * 2;
  const n = Math.max(4, Math.ceil((a1 - a0) / (Math.PI / 36)));
  for (let k = 0; k <= n; k++) { const a = a0 + (a1 - a0) * k / n; out.push(cx + r * Math.cos(a), cy + r * Math.sin(a)); }
  return out;
}

// Tramo con "bulge" (arco entre dos vértices de polilínea).
function conBulge(x1, y1, x2, y2, b, out) {
  if (!b) { out.push(x2, y2); return; }
  const th = 4 * Math.atan(b), d = Math.hypot(x2 - x1, y2 - y1);
  if (!d) return;
  const r = d / (2 * Math.sin(th / 2));
  const mx = (x1 + x2) / 2, my = (y1 + y2) / 2, h = r * Math.cos(th / 2);
  const nx = -(y2 - y1) / d, ny = (x2 - x1) / d;
  const cx = mx + nx * h, cy = my + ny * h;
  const a0 = Math.atan2(y1 - cy, x1 - cx);
  const n = Math.max(2, Math.ceil(Math.abs(th) / (Math.PI / 36)));
  for (let k = 1; k <= n; k++) { const a = a0 + th * k / n; out.push(cx + Math.abs(r) * Math.cos(a), cy + Math.abs(r) * Math.sin(a)); }
}

function polilinea(vs, cerrada) { // vs = [{x,y,b}]
  if (!vs.length) return [];
  const out = [vs[0].x, vs[0].y];
  for (let k = 1; k < vs.length; k++) conBulge(vs[k - 1].x, vs[k - 1].y, vs[k].x, vs[k].y, vs[k - 1].b, out);
  if (cerrada && vs.length > 2) conBulge(vs.at(-1).x, vs.at(-1).y, vs[0].x, vs[0].y, vs.at(-1).b, out);
  return out;
}

function vertsLw(r) {
  const vs = [];
  for (const [c, v] of r.g) {
    if (c === 10) vs.push({ x: num(v), y: 0, b: 0 });
    else if (c === 20 && vs.length) vs.at(-1).y = num(v);
    else if (c === 42 && vs.length) vs.at(-1).b = num(v);
  }
  return vs;
}

function spline(r) {
  const grado = nval(r, 71, 3), nudos = [], ctrl = [], ajuste = [];
  for (const [c, v] of r.g) {
    if (c === 40) nudos.push(num(v));
    else if (c === 10) ctrl.push([num(v), 0]); else if (c === 20 && ctrl.length) ctrl.at(-1)[1] = num(v);
    else if (c === 11) ajuste.push([num(v), 0]); else if (c === 21 && ajuste.length) ajuste.at(-1)[1] = num(v);
  }
  const n = ctrl.length;
  if (n < 2 || nudos.length !== n + grado + 1) return (ajuste.length > 1 ? ajuste : ctrl).flat();
  const out = [], t0 = nudos[grado], t1 = nudos[n], pasos = Math.max(16, n * 8);
  for (let s = 0; s <= pasos; s++) {
    const t = Math.min(t0 + (t1 - t0) * s / pasos, t1 - 1e-12 * Math.abs(t1 || 1));
    let k = grado; while (k < n - 1 && t >= nudos[k + 1]) k++;
    const d = []; for (let j = 0; j <= grado; j++) d.push([...ctrl[k - grado + j]]);
    for (let rr = 1; rr <= grado; rr++) for (let j = grado; j >= rr; j--) {
      const i = k - grado + j, den = nudos[i + grado - rr + 1] - nudos[i], a = den ? (t - nudos[i]) / den : 0;
      d[j] = [(1 - a) * d[j - 1][0] + a * d[j][0], (1 - a) * d[j - 1][1] + a * d[j][1]];
    }
    out.push(...d[grado]);
  }
  return out;
}

function limpiarMtext(s) {
  return unicode(s).replace(/\\P/g, "\n").replace(/\\~/g, " ")
    .replace(/\\[ACcFfHhQqTtWw][^;\\{}]*;/g, "").replace(/\\S([^;]*)[\^#/]([^;]*);/g, "$1/$2")
    .replace(/\\[LlOoKk]/g, "").replace(/\\\\/g, "\\").replace(/[{}]/g, "")
    .replace(/%%[cC]/g, "Ø").replace(/%%[dD]/g, "°").replace(/%%[pP]/g, "±");
}
const unicode = (s) => s.replace(/\\U\+([0-9A-Fa-f]{4})/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
const limpiarTexto = (s) => unicode(s).replace(/%%[cC]/g, "Ø").replace(/%%[dD]/g, "°").replace(/%%[pP]/g, "±").replace(/%%[uUoO]/g, "");

// ---------- aplanado: entidades -> primitivas en coordenadas del dibujo ----------
// prim: { t: "l", p: [x,y,...], cerr, relleno, capa, color } | { t: "x", x, y, h, rot, s, ha, va, capa, color }
export function aplanar(dxf) {
  const prims = [];
  const usadas = new Set();
  const capaDe = (n) => dxf.capas[n] || { nombre: n, color: 7, visible: true };

  function colorDe(r, capa, heredado) {
    const tc = val(r, 420);
    if (tc != null) return rgbDe(num(tc));
    const c = nval(r, 62, 256);
    if (c === 0) return heredado || "#ffffff";
    if (c === 256 || c < 0) { const L = capaDe(capa); return L.rgb || colorAci(L.color); }
    return colorAci(c);
  }

  function emitir(r, m, capaPadre, colorPadre, prof) {
    if (nval(r, 60) === 1) return;
    let capa = val(r, 8, "0").trim();
    if (capa === "0" && capaPadre) capa = capaPadre; // lo de la capa 0 en un bloque toma la del INSERT
    const color = colorDe(r, capa, colorPadre);
    const linea = (pts, cerr, relleno) => {
      if (pts.length < 4) return;
      const p = new Array(pts.length);
      for (let k = 0; k < pts.length; k += 2) { const q = ap(m, pts[k], pts[k + 1]); p[k] = q[0]; p[k + 1] = q[1]; }
      usadas.add(capa);
      prims.push({ t: "l", p, cerr: !!cerr, relleno: relleno === true, tinte: relleno === "tinte", capa, color });
    };
    const escala = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])) || 1;
    const texto = (x, y, h, rotGrados, s, ha, va) => {
      if (!s.trim()) return;
      const [px, py] = ap(m, x, y);
      const [dx, dy] = [m[0] * Math.cos(rotGrados * Math.PI / 180) + m[2] * Math.sin(rotGrados * Math.PI / 180),
        m[1] * Math.cos(rotGrados * Math.PI / 180) + m[3] * Math.sin(rotGrados * Math.PI / 180)];
      usadas.add(capa);
      prims.push({ t: "x", x: px, y: py, h: h * escala, rot: Math.atan2(dy, dx), s, ha, va, capa, color });
    };

    switch (r.tipo) {
      case "LINE": linea([nval(r, 10), nval(r, 20), nval(r, 11), nval(r, 21)]); break;
      case "LWPOLYLINE": linea(polilinea(vertsLw(r), nval(r, 70) & 1), nval(r, 70) & 1); break;
      case "POLYLINE": {
        const f = nval(r, 70);
        if (f & 64) { // malla de caras: se dibujan las aristas de cada cara
          const vs = (r.hijos || []).filter((v) => !(nval(v, 70) & 128) || !(nval(v, 70) & 64));
          const caras = (r.hijos || []).filter((v) => (nval(v, 70) & 128) && !(nval(v, 70) & 64));
          for (const c of caras) {
            const idx = [71, 72, 73, 74].map((k) => Math.abs(nval(c, k))).filter(Boolean);
            const pts = idx.map((k) => vs[k - 1]).filter(Boolean).flatMap((v) => [nval(v, 10), nval(v, 20)]);
            linea(pts, true);
          }
          break;
        }
        const vs = (r.hijos || []).filter((v) => !(nval(v, 70) & 16)).map((v) => ({ x: nval(v, 10), y: nval(v, 20), b: nval(v, 42) }));
        linea(polilinea(vs, f & 1), f & 1);
        break;
      }
      case "CIRCLE": linea(arco(nval(r, 10), nval(r, 20), nval(r, 40), 0, Math.PI * 2, []), true); break;
      case "ARC": linea(arco(nval(r, 10), nval(r, 20), nval(r, 40), nval(r, 50) * Math.PI / 180, nval(r, 51) * Math.PI / 180, [])); break;
      case "ELLIPSE": {
        const cx = nval(r, 10), cy = nval(r, 20), ax = nval(r, 11), ay = nval(r, 21), k = nval(r, 40, 1);
        let a0 = nval(r, 41, 0), a1 = nval(r, 42, Math.PI * 2);
        while (a1 <= a0) a1 += Math.PI * 2;
        const n = Math.max(8, Math.ceil((a1 - a0) / (Math.PI / 36))), pts = [];
        for (let s = 0; s <= n; s++) { const t = a0 + (a1 - a0) * s / n, c = Math.cos(t), sn = Math.sin(t);
          pts.push(cx + ax * c - ay * k * sn, cy + ay * c + ax * k * sn); }
        linea(pts, a1 - a0 >= Math.PI * 2 - 1e-9);
        break;
      }
      case "SPLINE": linea(spline(r), nval(r, 70) & 1); break;
      case "SOLID": case "TRACE": case "3DFACE": {
        const p = [10, 11, 12, 13].map((c) => [nval(r, c), nval(r, c + 10)]);
        const orden = r.tipo === "3DFACE" ? p : [p[0], p[1], p[3], p[2]]; // SOLID: 3.º y 4.º van cruzados
        linea(orden.flat(), true, r.tipo !== "3DFACE" || undefined);
        break;
      }
      case "POINT": { const x = nval(r, 10), y = nval(r, 20); linea([x, y, x, y + 1e-9]); break; }
      case "TEXT": case "ATTRIB": {
        if (r.tipo === "ATTRIB" && (nval(r, 70) & 1)) break; // atributo invisible
        const ha = nval(r, 72), va = nval(r, 74, nval(r, 73));
        const alin = ha || va;
        texto(alin ? nval(r, 11) : nval(r, 10), alin ? nval(r, 21) : nval(r, 20), nval(r, 40, 1), nval(r, 50),
          limpiarTexto(val(r, 1, "")), ha, va);
        break;
      }
      case "MTEXT": {
        const s = r.g.filter((p) => p[0] === 3).map((p) => p[1]).join("") + val(r, 1, "");
        const at = nval(r, 71, 1) - 1;
        let rot = nval(r, 50);
        if (val(r, 11) != null) rot = Math.atan2(nval(r, 21), nval(r, 11)) * 180 / Math.PI;
        texto(nval(r, 10), nval(r, 20), nval(r, 40, 1), rot, limpiarMtext(s), [0, 1, 2][at % 3], [3, 2, 1][Math.floor(at / 3)] ?? 3);
        break;
      }
      case "INSERT": case "DIMENSION": case "ACAD_TABLE": {
        const b = dxf.bloques[val(r, 2, "").trim()];
        if (b && prof < 12) {
          const esDim = r.tipo !== "INSERT"; // cotas y tablas: su bloque anónimo ya va en coordenadas del dibujo
          const sx = esDim ? 1 : nval(r, 41, 1), sy = esDim ? 1 : nval(r, 42, 1);
          const rot = esDim ? 0 : nval(r, 50) * Math.PI / 180;
          const cols = esDim ? 1 : Math.max(1, nval(r, 70, 1)), filas = esDim ? 1 : Math.max(1, nval(r, 71, 1));
          const dc = nval(r, 44), df = nval(r, 45);
          const capaB = capa, colorB = color;
          for (let fi = 0; fi < filas; fi++) for (let co = 0; co < cols; co++) {
            const ox = co * dc, oy = fi * df;
            const ix = esDim ? 0 : nval(r, 10), iy = esDim ? 0 : nval(r, 20);
            const c = Math.cos(rot), s = Math.sin(rot);
            const local = [c * sx, s * sx, -s * sy, c * sy,
              ix + c * ox - s * oy, iy + s * ox + c * oy];
            const mm = mul(m, mul(local, [1, 0, 0, 1, -b.x, -b.y]));
            for (const e of b.entidades) emitir(e, mm, capaB, colorB, prof + 1);
          }
        }
        for (const a of r.hijos || []) emitir(a, m, capaPadre, colorPadre, prof);
        break;
      }
      case "HATCH": {
        // Sólo los contornos de polilínea y los tramos rectos/arcos; relleno sólido o un tinte suave.
        const solido = nval(r, 70) === 1;
        const g = r.g;
        let i = g.findIndex((p) => p[0] === 91);
        if (i < 0) break;
        const lazos = num(g[i][1]);
        i++;
        for (let L = 0; L < lazos && i < g.length; L++) {
          while (i < g.length && g[i][0] !== 92) i++;
          if (i >= g.length) break;
          const tipo = num(g[i][1]); i++;
          const pts = [];
          if (tipo & 2) {
            let hayBulge = 0, n = 0;
            for (; i < g.length && (g[i][0] === 72 || g[i][0] === 73 || g[i][0] === 93); i++) {
              if (g[i][0] === 72) hayBulge = num(g[i][1]); else if (g[i][0] === 93) n = num(g[i][1]);
            }
            const vs = [];
            for (; i < g.length && vs.length <= n && [10, 20, 42].includes(g[i][0]); i++) {
              const [c, v] = g[i];
              if (c === 10) { if (vs.length === n) break; vs.push({ x: num(v), y: 0, b: 0 }); }
              else if (c === 20) vs.at(-1).y = num(v); else if (c === 42 && hayBulge) vs.at(-1).b = num(v);
            }
            pts.push(...polilinea(vs, true));
          } else {
            let n = 0; if (g[i]?.[0] === 93) { n = num(g[i][1]); i++; }
            for (let e = 0; e < n && i < g.length; e++) {
              const te = g[i]?.[0] === 72 ? num(g[i][1]) : 0; i++;
              const lee = (codes) => { const o = {}; while (i < g.length && codes.includes(g[i][0])) { o[g[i][0]] = num(g[i][1]); i++; } return o; };
              if (te === 1) { const o = lee([10, 20, 11, 21]); if (!pts.length) pts.push(o[10], o[20]); pts.push(o[11], o[21]); }
              else if (te === 2) { const o = lee([10, 20, 40, 50, 51, 73]);
                const a0 = (o[50] || 0) * Math.PI / 180, a1 = (o[51] || 0) * Math.PI / 180;
                if (o[73] !== 0) pts.push(...arco(o[10], o[20], o[40], a0, a1, []));
                else { // sentido horario: ángulos guardados en espejo
                  let s0 = -a0, s1 = -a1; while (s1 >= s0) s1 -= Math.PI * 2;
                  const n = Math.max(4, Math.ceil((s0 - s1) / (Math.PI / 36)));
                  for (let k = 0; k <= n; k++) { const a = s0 + (s1 - s0) * k / n; pts.push(o[10] + o[40] * Math.cos(a), o[20] + o[40] * Math.sin(a)); }
                }
              } else { // elipse o spline de contorno: se saltan sus datos
                while (i < g.length && ![72, 97, 92].includes(g[i][0])) i++;
              }
            }
          }
          while (i < g.length && g[i][0] !== 92 && g[i][0] !== 75) i++;
          if (pts.length >= 6) linea(pts, true, solido ? true : "tinte");
        }
        break;
      }
      default: break;
    }
  }

  for (const e of dxf.entidades) emitir(e, I, null, null, 0);
  const capas = Object.values(dxf.capas).filter((c) => usadas.has(c.nombre));
  for (const n of usadas) if (!dxf.capas[n]) capas.push({ nombre: n, color: 7, visible: true });
  capas.sort((a, b) => a.nombre.localeCompare(b.nombre, "es", { numeric: true }));
  return { prims, capas };
}

// Encuadre: descarta el 0,5 % de puntos más alejados (suele haber restos sueltos lejos del plano).
export function encuadre(prims) {
  const xs = [], ys = [];
  for (const p of prims) {
    if (p.t === "x") { xs.push(p.x); ys.push(p.y); continue; }
    for (let k = 0; k < p.p.length; k += 2) { xs.push(p.p[k]); ys.push(p.p[k + 1]); }
  }
  if (!xs.length) return null;
  const corte = (a) => { a.sort((u, v) => u - v); const n = a.length, q = n > 200 ? Math.floor(n * 0.005) : 0; return [a[q], a[n - 1 - q]]; };
  const [x0, x1] = corte(xs), [y0, y1] = corte(ys);
  return { x0, y0, x1, y1 };
}

// ---------- visor ----------
const CSS = `
.dxfv{position:relative;flex:1;min-height:0;overflow:hidden;touch-action:none;user-select:none;-webkit-user-select:none;background:var(--dxf-bg)}
.dxfv{--dxf-bg:#1d2026;--dxf-fg:#e8eaed;--dxf-panel:rgba(32,35,42,.94);--dxf-line:rgba(255,255,255,.14)}
.dxfv.claro{--dxf-bg:#ffffff;--dxf-fg:#1f2328;--dxf-panel:rgba(255,255,255,.96);--dxf-line:rgba(0,0,0,.14)}
.dxfv canvas{position:absolute;inset:0;width:100%;height:100%;cursor:grab}
.dxfv canvas:active{cursor:grabbing}
.dxfv-bar{position:absolute;right:10px;bottom:10px;display:flex;flex-direction:column;gap:6px;z-index:2}
.dxfv-bar button{width:40px;height:40px;border-radius:10px;border:1px solid var(--dxf-line);background:var(--dxf-panel);color:var(--dxf-fg);
  display:grid;place-items:center;cursor:pointer;padding:0;box-shadow:0 1px 4px rgba(0,0,0,.25)}
.dxfv-bar button[aria-pressed=true]{outline:2px solid #4c8dff}
.dxfv-bar svg{width:20px;height:20px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}
.dxfv-capas{position:absolute;right:60px;bottom:10px;max-height:calc(100% - 20px);width:min(260px,calc(100% - 80px));overflow:auto;z-index:3;
  background:var(--dxf-panel);color:var(--dxf-fg);border:1px solid var(--dxf-line);border-radius:10px;padding:6px 0;font:13px system-ui,sans-serif}
.dxfv-capas b{display:block;padding:4px 12px 6px;font-size:12px;opacity:.75}
.dxfv-capas label{display:flex;align-items:center;gap:8px;padding:5px 12px;cursor:pointer}
.dxfv-capas i{width:12px;height:12px;border-radius:3px;flex:none;border:1px solid var(--dxf-line)}
.dxfv-capas span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dxfv-info{position:absolute;left:10px;bottom:10px;z-index:2;font:12px system-ui,sans-serif;color:var(--dxf-fg);opacity:.7;pointer-events:none}
`;
const ICO = {
  mas: '<path d="M12 5v14M5 12h14"/>', menos: '<path d="M5 12h14"/>',
  ajustar: '<path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/>',
  capas: '<path d="m12 4 8.5 4.5L12 13 3.5 8.5z"/><path d="m3.5 12.5 8.5 4.5 8.5-4.5"/><path d="m3.5 16.5 8.5 4.5 8.5-4.5" opacity=".6"/>',
  fondo: '<circle cx="12" cy="12" r="8"/><path d="M12 4a8 8 0 0 1 0 16z" fill="currentColor"/>',
};

export function montarVisorDxf(div, texto, opciones = {}) {
  const dxf = parseDxf(texto);
  const { prims, capas } = aplanar(dxf);
  const caja = encuadre(prims);
  if (!caja) throw new Error("el plano no tiene elementos que se puedan dibujar");
  // Se trabaja relativo al centro: coordenadas UTM grandes pierden precisión en el canvas.
  const cx0 = (caja.x0 + caja.x1) / 2, cy0 = (caja.y0 + caja.y1) / 2;
  const ocultas = new Set(capas.filter((c) => !c.visible).map((c) => c.nombre));

  if (!document.getElementById("dxfv-css")) {
    const st = document.createElement("style"); st.id = "dxfv-css"; st.textContent = CSS; document.head.appendChild(st);
  }
  let claro = false;
  try { claro = localStorage.getItem("visorDxf.fondo") === "claro"; } catch { /* sin almacenamiento */ }
  div.innerHTML = "";
  div.className = "dxfv" + (claro ? " claro" : "");
  const cv = document.createElement("canvas");
  cv.setAttribute("aria-label", "Plano DXF: arrastra para mover, rueda o pellizco para acercar");
  const bar = document.createElement("div"); bar.className = "dxfv-bar";
  const boton = (k, t) => `<button type="button" data-k="${k}" title="${t}" aria-label="${t}"><svg viewBox="0 0 24 24" aria-hidden="true">${ICO[k]}</svg></button>`;
  bar.innerHTML = boton("mas", "Acercar") + boton("menos", "Alejar") + boton("ajustar", "Ver todo el plano") +
    (capas.length > 1 ? boton("capas", "Capas") : "") + boton("fondo", "Fondo claro u oscuro");
  const info = document.createElement("div"); info.className = "dxfv-info";
  div.append(cv, bar, info);

  // Caminos por color, armados una vez (relativos al centro).
  let lotes = [];
  function armar() {
    const mapa = new Map();
    for (const p of prims) {
      if (p.t !== "l" || ocultas.has(p.capa)) continue;
      const clave = p.color + (p.relleno ? "|f" : p.tinte ? "|t" : "");
      let l = mapa.get(clave);
      if (!l) { l = { color: p.color, relleno: p.relleno, tinte: p.tinte, path: new Path2D() }; mapa.set(clave, l); }
      const q = p.p;
      l.path.moveTo(q[0] - cx0, q[1] - cy0);
      for (let k = 2; k < q.length; k += 2) l.path.lineTo(q[k] - cx0, q[k + 1] - cy0);
      if (p.cerr) l.path.closePath();
    }
    lotes = [...mapa.values()].sort((a, b) => (b.relleno || b.tinte ? 1 : 0) - (a.relleno || a.tinte ? 1 : 0));
  }
  armar();
  const textos = prims.filter((p) => p.t === "x");

  const vista = { s: 1, x: 0, y: 0 }; // pantalla = (mundo - centro) * s + (x, y), con Y invertida
  let w = 0, h = 0, dpr = 1, pendiente = false;

  function ajustar() {
    const bw = Math.max(caja.x1 - caja.x0, 1e-9), bh = Math.max(caja.y1 - caja.y0, 1e-9);
    vista.s = Math.min(w / bw, h / bh) * 0.92 || 1;
    vista.x = w / 2; vista.y = h / 2;
    dibujar();
  }
  function tamano() {
    const r = div.getBoundingClientRect();
    const nuevo = !w;
    w = r.width; h = r.height; dpr = window.devicePixelRatio || 1;
    cv.width = Math.round(w * dpr); cv.height = Math.round(h * dpr);
    if (nuevo) ajustar(); else dibujar();
  }
  // Los colores muy claros (blanco, amarillo, cian) se oscurecen sobre fondo claro, y los muy
  // oscuros se aclaran sobre fondo oscuro, para que todo se lea en ambos fondos.
  const cacheColor = new Map();
  const colorVisible = (c) => {
    const k = (claro ? "c" : "o") + c;
    if (cacheColor.has(k)) return cacheColor.get(k);
    const n = parseInt(c.slice(1), 16), rgb = [n >> 16 & 255, n >> 8 & 255, n & 255];
    const lum = (0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]) / 255;
    let out = c;
    if (claro && lum > 0.97) out = "#000000";
    else if (claro && lum > 0.6) out = "#" + rgb.map((v) => Math.round(v * 0.55).toString(16).padStart(2, "0")).join("");
    else if (!claro && lum < 0.03) out = "#ffffff";
    else if (!claro && lum < 0.18) out = "#" + rgb.map((v) => Math.round(v + (255 - v) * 0.45).toString(16).padStart(2, "0")).join("");
    cacheColor.set(k, out);
    return out;
  };
  function dibujar() {
    if (pendiente) return;
    pendiente = true;
    requestAnimationFrame(() => {
      pendiente = false;
      const ctx = cv.getContext("2d");
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.clearRect(0, 0, cv.width, cv.height);
      ctx.setTransform(vista.s * dpr, 0, 0, -vista.s * dpr, vista.x * dpr, vista.y * dpr);
      ctx.lineWidth = 1 / vista.s; ctx.lineJoin = "round"; ctx.lineCap = "round";
      for (const l of lotes) {
        const c = colorVisible(l.color);
        if (l.relleno) { ctx.fillStyle = c; ctx.fill(l.path, "evenodd"); }
        else if (l.tinte) { ctx.globalAlpha = 0.18; ctx.fillStyle = c; ctx.fill(l.path, "evenodd"); ctx.globalAlpha = 1; }
        else { ctx.strokeStyle = c; ctx.stroke(l.path); }
      }
      // Textos: en píxeles de pantalla, sólo si se alcanzan a leer.
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.textBaseline = "alphabetic";
      for (const t of textos) {
        if (ocultas.has(t.capa)) continue;
        const px = t.h * vista.s;
        if (px < 3) continue;
        const sx = (t.x - cx0) * vista.s + vista.x, sy = -(t.y - cy0) * vista.s + vista.y;
        if (sx < -2000 || sx > w + 2000 || sy < -2000 || sy > h + 2000) continue;
        ctx.save();
        ctx.translate(sx, sy); ctx.rotate(-t.rot);
        ctx.font = `${px}px "Segoe UI", Arial, sans-serif`;
        ctx.fillStyle = colorVisible(t.color);
        ctx.textAlign = ["left", "center", "right", "left", "center", "left"][t.ha] || "left";
        const lineas = t.s.split("\n"), alto = px * 1.35;
        const dy = t.va === 3 ? px : t.va === 2 ? px / 2 - (lineas.length - 1) * alto / 2 : t.va === 1 ? -(lineas.length - 1) * alto : 0;
        lineas.forEach((ln, k) => ctx.fillText(ln, 0, dy + k * alto));
        ctx.restore();
      }
    });
  }
  function zoomEn(f, sx, sy) {
    const s = Math.min(Math.max(vista.s * f, 1e-9), 1e9);
    const k = s / vista.s;
    vista.x = sx - (sx - vista.x) * k; vista.y = sy - (sy - vista.y) * k; vista.s = s;
    dibujar();
  }

  // Punteros: un dedo/ratón mueve, dos dedos pellizcan, doble toque ajusta.
  const pts = new Map();
  let pinch = null, ultimoToque = 0;
  const local = (e) => { const r = cv.getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; };
  cv.addEventListener("pointerdown", (e) => {
    cv.setPointerCapture(e.pointerId);
    pts.set(e.pointerId, local(e));
    if (pts.size === 2) { const [a, b] = [...pts.values()]; pinch = { d: Math.hypot(a[0] - b[0], a[1] - b[1]), m: [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2] }; }
    if (e.pointerType !== "mouse" && pts.size === 1) {
      const ahora = Date.now();
      if (ahora - ultimoToque < 300) ajustar();
      ultimoToque = ahora;
    }
  });
  cv.addEventListener("pointermove", (e) => {
    if (!pts.has(e.pointerId)) return;
    const prev = pts.get(e.pointerId), cur = local(e);
    pts.set(e.pointerId, cur);
    if (pts.size === 1) { vista.x += cur[0] - prev[0]; vista.y += cur[1] - prev[1]; dibujar(); }
    else if (pts.size === 2 && pinch) {
      const [a, b] = [...pts.values()];
      const d = Math.hypot(a[0] - b[0], a[1] - b[1]), m = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
      vista.x += m[0] - pinch.m[0]; vista.y += m[1] - pinch.m[1];
      if (pinch.d > 0) zoomEn(d / pinch.d, m[0], m[1]); else dibujar();
      pinch = { d, m };
    }
  });
  const fin = (e) => { pts.delete(e.pointerId); if (pts.size < 2) pinch = null; };
  cv.addEventListener("pointerup", fin); cv.addEventListener("pointercancel", fin);
  cv.addEventListener("dblclick", ajustar);
  cv.addEventListener("wheel", (e) => {
    e.preventDefault();
    const [sx, sy] = local(e);
    zoomEn(Math.exp(-e.deltaY * (e.deltaMode === 1 ? 0.05 : 0.0015)), sx, sy);
  }, { passive: false });

  let panel = null;
  function alternarCapas(btn) {
    if (panel) { panel.remove(); panel = null; btn.setAttribute("aria-pressed", "false"); return; }
    panel = document.createElement("div"); panel.className = "dxfv-capas";
    panel.innerHTML = `<b>Capas (${capas.length})</b>` + capas.map((c, k) =>
      `<label><input type="checkbox" data-c="${k}"${ocultas.has(c.nombre) ? "" : " checked"}><i style="background:${c.rgb || colorAci(c.color)}"></i><span></span></label>`).join("");
    panel.querySelectorAll("span").forEach((s, k) => { s.textContent = capas[k].nombre; s.title = capas[k].nombre; });
    panel.addEventListener("change", (e) => {
      const c = capas[Number(e.target.dataset.c)];
      if (e.target.checked) ocultas.delete(c.nombre); else ocultas.add(c.nombre);
      armar(); dibujar();
    });
    div.appendChild(panel); btn.setAttribute("aria-pressed", "true");
  }
  bar.addEventListener("click", (e) => {
    const b = e.target.closest("button"); if (!b) return;
    const k = b.dataset.k;
    if (k === "mas") zoomEn(1.5, w / 2, h / 2);
    else if (k === "menos") zoomEn(1 / 1.5, w / 2, h / 2);
    else if (k === "ajustar") ajustar();
    else if (k === "capas") alternarCapas(b);
    else if (k === "fondo") {
      claro = !claro; div.classList.toggle("claro", claro);
      try { localStorage.setItem("visorDxf.fondo", claro ? "claro" : "oscuro"); } catch { /* sin almacenamiento */ }
      dibujar();
    }
  });

  const UNI = { 1: "pulgadas", 2: "pies", 4: "mm", 5: "cm", 6: "m" };
  info.textContent = [`${prims.length.toLocaleString("es")} elementos`, UNI[dxf.unidades] && `unidades: ${UNI[dxf.unidades]}`].filter(Boolean).join(" · ");
  if (opciones.sinInfo) info.hidden = true;

  const ro = new ResizeObserver(() => tamano());
  ro.observe(div);
  tamano();
  return { destruir() { ro.disconnect(); div.innerHTML = ""; div.className = ""; }, prims, capas };
}
