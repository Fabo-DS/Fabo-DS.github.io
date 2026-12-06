// Notas del proyecto, dentro de Gestión documental (botón "Notas" de la barra del explorador).
//
// Una nota es una HOJA LIBRE, como un PDF en el visor: se toca donde se quiere escribir (cuadro de
// texto en ese punto), se dibuja con lápiz o destacador, se abre espacio en blanco para anotar a mano
// y se puede transcribir una reunión en vivo. La pantalla está en nota-lienzo.js; aquí van los datos.
//
// Dónde se guardan: lista de SharePoint "NotasProyecto" en el MISMO sitio del proyecto abierto
// (el de su biblioteca, hoy /sites/Tovaku), igual que ComentariosPDF e HistorialDocumental: son
// datos que necesita la gente de cada proyecto. La columna Proyecto separa las notas de cada proyecto.
// Las notas NO son para datos de dinero (CLAUDE.md: presupuestos, costos y precios van en
// /sites/Administracion); el editor lo recuerda.
//
// Columnas (texto): Title, Proyecto (código), Autor (correo), AutorNombre, Fecha (ISO de creación),
// Modificado (ISO), ModificadoPor (correo), Tipo ("Nota" | "Reunión", si tiene transcripción),
// Contenido (texto plano de la hoja + transcripción, para buscar; largo), Dibujo (la hoja: textos y
// trazos, comprimida; larga), Transcripcion (segmentos con hora, comprimidos; larga),
// AudioUrl y DuracionSeg (reservadas para guardar el audio de la reunión más adelante).
//
// Hoja (doc): { v: 2, h, textos: [{ id, x, y, w, h, fs, c, t }], trazos: [{ id, k: "ink"|"hl", c, w, p }] }
// en unidades de hoja: ANCHO = 800 de ancho, y hacia abajo. p = puntos enteros [x0, y0, dx1, dy1, ...]
// (diferencias desde el anterior: comprime mucho mejor). Transcripción: [{ t: ISO, s: texto }].
//
// Parte pura (se prueba con `node --test sharepoint/tests/notas.test.mjs`).

import { SpList, normEmail } from "./roles.js";

export const LISTA_NOTAS = "NotasProyecto";
export const TIPOS = { NOTA: "Nota", REUNION: "Reunión" };
export const COLS = ["Proyecto", "Autor", "AutorNombre", "Fecha", "Modificado", "ModificadoPor", "Tipo",
  "Contenido", "Dibujo", "Transcripcion", "AudioUrl", "DuracionSeg"];
export const MULTILINEA = ["Contenido", "Dibujo", "Transcripcion"];
export const MAX_TITULO = 255;
// Límite seguro de una columna de texto largo de SharePoint (63.999 caracteres).
export const MAX_COLUMNA = 60000;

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
export const textoTranscripcion = (trans) => (trans || []).map((s) => s.s).join(" ").replace(/\s+/g, " ").trim();

// Título: el escrito, o la primera línea de la hoja, o "Nota del <fecha>".
export function tituloNota(titulo, doc, fecha = new Date()) {
  const t = String(titulo || "").replace(/\s+/g, " ").trim();
  if (t) return t.slice(0, MAX_TITULO);
  const primera = textoPlano(doc).split("\n")[0]?.trim();
  if (primera) return primera.slice(0, 80);
  return `Nota del ${new Intl.DateTimeFormat("es", { day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" }).format(fecha)}`;
}
export const notaVacia = (doc, trans) => !textoPlano(doc) && !(doc?.trazos || []).length && !(trans || []).length;

// ---------- compresión para SharePoint ----------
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

// ---------- permisos ----------
// perm = permissions(user, proyecto) de roles.js. Visita sólo lee. Ingeniero crea y edita/borra las suyas.
// Jefe de proyecto y administrador, todas. Sin nota = una nota nueva.
export function permisosNota(perm, correo, nota = null) {
  const leer = !!perm?.read;
  const crear = !!perm?.upload;
  const jefe = perm?.delete === "direct";
  const propia = !!nota && !!correo && normEmail(nota.autor) === normEmail(correo);
  const editar = !nota ? crear : crear && (propia || jefe);
  return { leer, crear, editar, borrar: !!nota && editar };
}

// ---------- lista ----------
export function ordenarNotas(notas) {
  const t = (n) => new Date(n.modificado || n.fecha || 0).getTime() || 0;
  return [...(notas || [])].sort((a, b) => t(b) - t(a));
}
const norm = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
export function filtrarNotas(notas, texto) {
  const q = norm(texto).trim();
  if (!q) return notas || [];
  const ws = q.split(/\s+/);
  return (notas || []).filter((n) => {
    const h = norm([n.titulo, n.contenido, n.autorNombre, n.autor].join(" "));
    return ws.every((w) => h.includes(w));
  });
}
export function resumen(contenido, max = 140) {
  const s = String(contenido || "").replace(/\s+/g, " ").trim();
  return s.length > max ? s.slice(0, max - 1).replace(/\s+\S*$/, "") + "…" : s;
}

export const deItem = (it) => {
  const f = it.fields || {};
  return {
    id: it.id, titulo: f.Title || "", contenido: f.Contenido || "", proyecto: f.Proyecto || "",
    autor: normEmail(f.Autor), autorNombre: f.AutorNombre || f.Autor || "",
    fecha: f.Fecha || it.createdDateTime || "", modificado: f.Modificado || f.Fecha || it.lastModifiedDateTime || "",
    modificadoPor: normEmail(f.ModificadoPor), tipo: f.Tipo || TIPOS.NOTA,
    dibujo: f.Dibujo || "", transcripcion: f.Transcripcion || "", audioUrl: f.AudioUrl || "", duracionSeg: Number(f.DuracionSeg) || 0,
  };
};

// Campos de la lista a partir de lo que hay en pantalla. Lanza Error si no cabe.
export async function camposNota({ titulo, doc, trans }) {
  const dibujo = await codificar(doc), transcripcion = trans?.length ? await codificar(trans) : "";
  if (dibujo.length > MAX_COLUMNA) throw new Error("La hoja tiene demasiados trazos para guardarse en una sola nota. Crea una nota nueva para seguir.");
  if (transcripcion.length > MAX_COLUMNA) throw new Error("La transcripción es demasiado larga para una sola nota. Detén la transcripción y sigue en una nota nueva.");
  const texto = [textoPlano(doc), textoTranscripcion(trans)].filter(Boolean).join("\n\n");
  return { Title: tituloNota(titulo, doc), Contenido: texto.slice(0, MAX_COLUMNA), Dibujo: dibujo, Transcripcion: transcripcion,
    Tipo: trans?.length ? TIPOS.REUNION : TIPOS.NOTA };
}

const sameCode = (a, b) => String(a || "").toLowerCase() === String(b || "").toLowerCase();

export class NotesStore {
  // graph(url, opts) llama a Microsoft Graph y devuelve el JSON. siteId = id del sitio del proyecto.
  constructor(graph, siteId) {
    this.list = new SpList(graph, null, null, LISTA_NOTAS, COLS, MULTILINEA);
    this.list.siteId = siteId; // el sitio ya lo conoce el explorador (state.lib.site.id)
  }
  async notas(proyecto) {
    const todas = await this.list.items(deItem);
    return ordenarNotas(todas.filter((n) => sameCode(n.proyecto, proyecto)));
  }
  // La lista se crea la primera vez que alguien guarda una nota (necesita permiso de edición en el sitio).
  async asegurarLista() {
    if (await this.list.list()) return;
    try { await this.list.create(); }
    catch (e) {
      const err = new Error(`No existe la lista "${LISTA_NOTAS}" en el sitio del proyecto y tu usuario no pudo crearla (${e.message}). Pídele al propietario del sitio que guarde la primera nota.`);
      err.cause = e; throw err;
    }
  }
  async crear(campos, { proyecto, autor, autorNombre }) {
    await this.asegurarLista();
    const ahora = new Date().toISOString();
    const r = await this.list.add({ ...campos, Proyecto: proyecto, Autor: normEmail(autor), AutorNombre: autorNombre || "",
      Fecha: ahora, Modificado: ahora, ModificadoPor: normEmail(autor) });
    return deItem(r);
  }
  async guardar(id, campos, por) {
    const ahora = new Date().toISOString();
    await this.list.patch(id, { ...campos, Modificado: ahora, ModificadoPor: normEmail(por) });
    return { modificado: ahora, modificadoPor: normEmail(por) };
  }
  async borrar(id) { await this.list.remove(id); }
}

// Modo demo: notas de ejemplo en memoria (se pierden al recargar).
export class MockNotes {
  constructor(ahora = new Date()) {
    const h = (d) => new Date(ahora.getTime() - d * 3600000).toISOString();
    this.seq = 3;
    const base = { proyecto: "PRY01", tipo: TIPOS.NOTA, dibujo: "", transcripcion: "", audioUrl: "", duracionSeg: 0 };
    const doc1 = { ...docVacio(), textos: [
      { id: "a", x: 48, y: 32, w: 600, fs: 26, c: "#1f2937", t: "Visita a terreno: sala de bombas" },
      { id: "b", x: 48, y: 96, w: 640, fs: 18, c: "#1f2937", t: "Revisar el anclaje de la bomba B-02.\nFalta la placa del tablero TDF-1." },
      { id: "c", x: 440, y: 320, w: 300, fs: 16, c: "#dc2626", t: "Croquis del anclaje ←" }],
    trazos: [{ id: "t1", k: "ink", c: "#1d4ed8", w: 3, p: empaquetar([[80, 300], [380, 300], [380, 460], [80, 460], [80, 300]]) },
      { id: "t2", k: "ink", c: "#1d4ed8", w: 3, p: empaquetar([[130, 460], [130, 520], [330, 520], [330, 460]]) }] };
    this.lista = [
      { ...base, id: "n1", titulo: "Visita a terreno: sala de bombas", autor: "ana.perez@absolute.example", autorNombre: "Ana Pérez",
        doc: doc1, fecha: h(30), modificado: h(5) },
      { ...base, id: "n2", titulo: "Acuerdos reunión de coordinación", autor: "jorge.diaz@absolute.example", autorNombre: "Jorge Díaz",
        tipo: TIPOS.REUNION, doc: { ...docVacio(), textos: [{ id: "a", x: 48, y: 32, w: 640, fs: 20, c: "#1f2937", t: "1. El cliente aprueba la revisión B.\n2. Próxima reunión el lunes 10:00." }] },
        trans: [{ t: h(50), s: "Buenos días, partimos con la revisión de los planos eléctricos." }, { t: h(49.9), s: "El cliente aprueba la revisión B." }],
        fecha: h(50), modificado: h(50) },
      { ...base, id: "n3", proyecto: "PRY02", titulo: "Pendientes subestación", autor: "carlos.ruiz@absolute.example", autorNombre: "Carlos Ruiz",
        doc: docVacio(), fecha: h(80), modificado: h(80) },
    ];
    for (const n of this.lista) n.contenido = [textoPlano(n.doc), textoTranscripcion(n.trans)].filter(Boolean).join("\n\n");
    this.listo = Promise.all(this.lista.map(async (n) => {
      n.dibujo = await codificar(n.doc); n.transcripcion = n.trans ? await codificar(n.trans) : "";
      delete n.doc; delete n.trans;
    }));
  }
  async notas(proyecto) {
    await this.listo;
    return ordenarNotas(this.lista.filter((n) => sameCode(n.proyecto, proyecto)).map((n) => ({ ...n })));
  }
  async crear(campos, { proyecto, autor, autorNombre }) {
    const ahora = new Date().toISOString();
    const n = { id: `n${++this.seq}`, proyecto, autor: normEmail(autor), autorNombre, fecha: ahora, modificado: ahora, modificadoPor: normEmail(autor),
      titulo: campos.Title, contenido: campos.Contenido, dibujo: campos.Dibujo, transcripcion: campos.Transcripcion, tipo: campos.Tipo, audioUrl: "", duracionSeg: 0 };
    this.lista.push(n);
    return { ...n };
  }
  async guardar(id, campos, por) {
    const n = this.lista.find((x) => x.id === id), ahora = new Date().toISOString();
    if (n) Object.assign(n, { titulo: campos.Title, contenido: campos.Contenido, dibujo: campos.Dibujo, transcripcion: campos.Transcripcion,
      tipo: campos.Tipo, modificado: ahora, modificadoPor: normEmail(por) });
    return { modificado: ahora, modificadoPor: normEmail(por) };
  }
  async borrar(id) { this.lista = this.lista.filter((n) => n.id !== id); }
}
