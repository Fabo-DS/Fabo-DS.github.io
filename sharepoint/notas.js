// Notas de Gestión documental (Agregar → Nota): una HOJA LIBRE, como un PDF en el visor. Se toca
// donde se quiere escribir (cuadro de texto en ese punto), se dibuja con lápiz o destacador, se abre
// espacio en blanco para anotar a mano y se puede transcribir una reunión en vivo. La pantalla está
// en nota-lienzo.js y el Word que se guarda en la carpeta abierta, en nota-word.js. Aquí van los datos.
//
// Hoja (doc): { v: 2, h, textos: [{ id, x, y, w, h, fs, c, t }], trazos: [{ id, k: "ink"|"hl", c, w, p }] }
// en unidades de hoja: ANCHO = 800 de ancho, y hacia abajo. p = puntos enteros [x0, y0, dx1, dy1, ...]
// (diferencias desde el anterior: comprime mucho mejor). Transcripción: [{ t: ISO, s: texto }].
//
// Parte pura (se prueba con `node --test sharepoint/tests/notas.test.mjs`).


export const MAX_TITULO = 255;

export const ANCHO = 800;                     // ancho lógico de la hoja
export const ALTO_INICIAL = Math.round(ANCHO * 1.414); // proporción A4
export const RENGLON = 32;                    // separación de las líneas de la hoja
export const MAS_HOJA = Math.round(ALTO_INICIAL / 2);

export const docVacio = () => ({ v: 2, h: ALTO_INICIAL, textos: [], trazos: [] });
export const nuevoId = () => Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-4);

// ---------- trazos ----------
// [[x, y], ...] (decimales) → [x0, y0, dx1, dy1, ...] enteros.
export function empaquetar(puntos) {
  const out = [];
  let px = 0, py = 0;
  puntos.forEach(([x, y], i) => {
    const ix = Math.round(x), iy = Math.round(y);
    if (i && ix === px && iy === py) return;
    out.push(i ? ix - px : ix, i ? iy - py : iy);
    px = ix; py = iy;
  });
  return out;
}
export function desempaquetar(p) {
  const out = [];
  let x = 0, y = 0;
  for (let i = 0; i + 1 < (p || []).length; i += 2) {
    x = i ? x + p[i] : p[i]; y = i ? y + p[i + 1] : p[i + 1];
    out.push([x, y]);
  }
  return out;
}

// Ramer–Douglas–Peucker: menos puntos, misma forma (eps en unidades de hoja).
export function simplificar(points, eps = 0.6) {
  if (points.length < 3) return points;
  const [ax, ay] = points[0], [bx, by] = points[points.length - 1];
  const dx = bx - ax, dy = by - ay, len = Math.hypot(dx, dy);
  let maxD = 0, idx = 0;
  for (let i = 1; i < points.length - 1; i++) {
    const [px, py] = points[i];
    // Trazo cerrado (empieza y termina en el mismo punto): distancia al punto de inicio.
    const d = len < 1e-6 ? Math.hypot(px - ax, py - ay) : Math.abs(dy * px - dx * py + bx * ay - by * ax) / len;
    if (d > maxD) { maxD = d; idx = i; }
  }
  if (maxD <= eps) return [points[0], points[points.length - 1]];
  return [...simplificar(points.slice(0, idx + 1), eps).slice(0, -1), ...simplificar(points.slice(idx), eps)];
}

// Caja de un trazo { x, y, x2, y2 } (sin grosor).
export function cajaTrazo(tr) {
  const P = desempaquetar(tr.p);
  if (!P.length) return { x: 0, y: 0, x2: 0, y2: 0 };
  let x = Infinity, y = Infinity, x2 = -Infinity, y2 = -Infinity;
  for (const [a, b] of P) { x = Math.min(x, a); y = Math.min(y, b); x2 = Math.max(x2, a); y2 = Math.max(y2, b); }
  return { x, y, x2, y2 };
}

// ¿La goma en (x, y) con radio r toca el trazo? (distancia a cada segmento)
export function tocaTrazo(tr, x, y, r) {
  const P = desempaquetar(tr.p), rr = r + (tr.w || 0) / 2;
  if (P.length === 1) return Math.hypot(P[0][0] - x, P[0][1] - y) <= rr;
  for (let i = 1; i < P.length; i++) {
    const [ax, ay] = P[i - 1], [bx, by] = P[i];
    const dx = bx - ax, dy = by - ay, l2 = dx * dx + dy * dy;
    const t = l2 ? Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * dy) / l2)) : 0;
    if (Math.hypot(ax + t * dx - x, ay + t * dy - y) <= rr) return true;
  }
  return false;
}
export const altoTexto = (tx) => tx.h || Math.max(1, String(tx.t || "").split("\n").length) * (tx.fs || 20) * 1.4;
export const tocaTexto = (tx, x, y, r = 0) => x >= tx.x - r && x <= tx.x + tx.w + r && y >= tx.y - r && y <= tx.y + altoTexto(tx) + r;

// Lo más bajo que tiene algo escrito o dibujado.
export function fondoContenido(doc) {
  let b = 0;
  for (const t of doc.textos || []) b = Math.max(b, t.y + altoTexto(t));
  for (const tr of doc.trazos || []) b = Math.max(b, cajaTrazo(tr).y2 + (tr.w || 0) / 2);
  return b;
}

// Abre (dy > 0) o cierra (dy < 0) espacio en la altura y0: todo lo que empieza más abajo baja o sube.
// Cerrar sólo quita espacio vacío (no monta nada encima de lo de arriba). Devuelve el doc nuevo y el dy aplicado.
export function abrirEspacio(doc, y0, dy) {
  const empieza = (o) => ("p" in o ? cajaTrazo(o).y : o.y);
  if (dy < 0) {
    let tope = 0; // lo más bajo de lo que queda arriba de y0
    for (const t of doc.textos) if (t.y < y0) tope = Math.max(tope, t.y + altoTexto(t));
    for (const tr of doc.trazos) { const c = cajaTrazo(tr); if (c.y < y0) tope = Math.max(tope, c.y2); }
    dy = Math.max(dy, Math.min(0, tope + 4 - y0));
  }
  dy = Math.round(dy);
  if (!dy) return { doc, dy: 0 };
  const textos = doc.textos.map((t) => (t.y >= y0 ? { ...t, y: t.y + dy } : t));
  const trazos = doc.trazos.map((tr) => {
    if (empieza(tr) < y0) return tr;
    const p = tr.p.slice(); p[1] += dy;
    return { ...tr, p };
  });
  const h = Math.max(ALTO_INICIAL, doc.h + dy, Math.ceil(fondoContenido({ textos, trazos }) + RENGLON * 2));
  return { doc: { ...doc, h, textos, trazos }, dy };
}

// ---------- texto plano (búsqueda y resumen) ----------
export function textoPlano(doc) {
  return [...(doc?.textos || [])].filter((t) => String(t.t || "").trim())
    .sort((a, b) => (Math.abs(a.y - b.y) < 8 ? a.x - b.x : a.y - b.y)).map((t) => t.t.trim()).join("\n");
}
export const textoTranscripcion = (trans) => (trans || []).map((s) => (s.n ? s.n + ": " : "") + s.s).join(" ").replace(/\s+/g, " ").trim();

// Título: el escrito, o la primera línea de la hoja, o "Nota del <fecha>".
export function tituloNota(titulo, doc, fecha = new Date()) {
  const t = String(titulo || "").replace(/\s+/g, " ").trim();
  if (t) return t.slice(0, MAX_TITULO);
  const primera = textoPlano(doc).split("\n")[0]?.trim();
  if (primera) return primera.slice(0, 80);
  return `Nota del ${new Intl.DateTimeFormat("es", { day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" }).format(fecha)}`;
}
export const notaVacia = (doc, trans) => !textoPlano(doc) && !(doc?.trazos || []).length && !(trans || []).length;

// ---------- compresión (la hoja va dentro del Word, ver nota-word.js) ----------
const b64 = (u8) => { let s = ""; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000)); return btoa(s); };
const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
async function pasar(u8, stream) {
  const r = new Blob([u8]).stream().pipeThrough(stream);
  return new Uint8Array(await new Response(r).arrayBuffer());
}
// Objeto → texto para una columna: "z1:" + base64(deflate(JSON)) o "j1:" + JSON si no hay compresión.
export async function codificar(obj) {
  const json = JSON.stringify(obj);
  if (typeof CompressionStream === "undefined") return "j1:" + json;
  return "z1:" + b64(await pasar(new TextEncoder().encode(json), new CompressionStream("deflate-raw")));
}
export async function decodificar(s, defecto = null) {
  if (!s) return defecto;
  try {
    if (s.startsWith("j1:")) return JSON.parse(s.slice(3));
    if (s.startsWith("z1:")) return JSON.parse(new TextDecoder().decode(await pasar(unb64(s.slice(3)), new DecompressionStream("deflate-raw"))));
  } catch (e) { console.warn("Nota ilegible", e); }
  return defecto;
}
