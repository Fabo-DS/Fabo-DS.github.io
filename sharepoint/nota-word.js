// Nota → documento Word (.docx) que se guarda en la carpeta abierta del explorador.
//
// El Word queda legible y editable en Office: el título, los textos de la hoja como párrafos
// (con su tamaño, color y sangría según dónde estaban), los dibujos a lápiz/destacador como
// imágenes (con los textos que los acompañan al lado, para que el croquis no se desarme) y, al
// final, la transcripción de la reunión con la hora de cada frase.
//
// Además lleva la hoja original (textos, trazos, transcripción) en una parte "customXml" que Word
// conserva al guardar: así la plataforma vuelve a abrir la nota como hoja y se sigue editando.
// Si alguien cambia el Word en Office y después la nota se guarda desde la plataforma, manda la hoja.
//
//   planBloques(doc)                         bloques en orden de lectura (puro, se prueba en Node)
//   notaADocx({ titulo, doc, trans, ... }, rasterizar)   → Uint8Array del .docx
//   leerNotaDocx(bytes)                       → { titulo, doc, trans } | null
//   esNota(nombre)                            ¿el archivo es una nota? (NOTA_….docx)
//   nombreNota(fecha, iniciales, titulo)      "NOTA_2026-12-06_03-40_FD Reunión semanal.docx"

import { zipStore } from "./agregar.js";
import { ANCHO, cajaTrazo, altoTexto, codificar, decodificar, tituloNota } from "./notas.js";

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006";
export const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const NS_NOTA = "urn:absolute:nota";

// A4 con márgenes de 2,5 cm: ancho útil 16 cm = 9072 twips = 5.760.000 EMU. La hoja mide ANCHO unidades.
const EMU_UNIDAD = 5760000 / ANCHO;          // 7200 EMU por unidad de hoja
const PT_UNIDAD = EMU_UNIDAD / 12700;        // ≈ 0,567 pt por unidad
const TW_UNIDAD = PT_UNIDAD * 20;            // twips por unidad

export const esNota = (nombre) => /^NOTA_.*\.docx$/i.test(String(nombre || ""));
const pad = (n) => String(n).padStart(2, "0");
const limpio = (s) => String(s || "").replace(/[\\/:*?"<>|#%\u0000-\u001f]/g, " ").replace(/\s+/g, " ").trim().slice(0, 80);
export function nombreNota(d, ini, titulo) {
  const base = `NOTA_${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}_${pad(d.getHours())}-${pad(d.getMinutes())}_${ini}`;
  const t = limpio(titulo);
  return `${base}${t ? " " + t : ""}.docx`;
}

// ---------- orden de lectura ----------
// Agrupa los trazos que se tocan o están cerca (en vertical) en zonas de dibujo; los textos que caen
// dentro de una zona van en la imagen con el dibujo. El resto de los textos son párrafos.
// Devuelve [{ tipo: "texto", t, y } | { tipo: "dibujo", x1, y1, x2, y2, trazos, textos, y }] ordenado por y.
export function planBloques(doc, margen = 16) {
  const zonas = [], resaltes = new Map(); // texto → color del destacador que lo marca
  const textos = [...(doc.textos || [])].filter((t) => String(t.t || "").trim()).sort((a, b) => a.y - b.y);
  // Destacador encima de un texto: el texto queda resaltado en Word (sigue siendo texto, no imagen).
  const marca = (tr) => {
    if (tr.k !== "hl") return null;
    const c = cajaTrazo(tr);
    return textos.find((t) => c.x < t.x + t.w && c.x2 > t.x && c.y >= t.y - tr.w / 2 && c.y2 <= t.y + altoTexto(t) + tr.w / 2) || null;
  };
  const trazos = [];
  for (const tr of doc.trazos || []) { const t = marca(tr); if (t) resaltes.set(t, tr.c); else trazos.push(tr); }
  for (const tr of trazos.sort((a, b) => cajaTrazo(a).y - cajaTrazo(b).y)) {
    const c = cajaTrazo(tr), m = (tr.w || 0) / 2;
    const z = { x1: c.x - m, y1: c.y - m, x2: c.x2 + m, y2: c.y2 + m, trazos: [tr], textos: [] };
    const ult = zonas[zonas.length - 1];
    if (ult && z.y1 <= ult.y2 + margen * 1.5) {
      ult.x1 = Math.min(ult.x1, z.x1); ult.x2 = Math.max(ult.x2, z.x2); ult.y2 = Math.max(ult.y2, z.y2); ult.trazos.push(tr);
    } else zonas.push(z);
  }
  const libres = [];
  // Un texto que se cruza con una zona se dibuja con ella (y la agranda); se repite hasta que nada cambie.
  let cambio = true;
  const usados = new Set();
  while (cambio) {
    cambio = false;
    for (const t of textos) {
      if (usados.has(t)) continue;
      const y2 = t.y + altoTexto(t);
      const z = zonas.find((z) => t.y < z.y2 && y2 > z.y1);
      if (!z) continue;
      usados.add(t); z.textos.push(t); cambio = true;
      z.x1 = Math.min(z.x1, t.x); z.x2 = Math.max(z.x2, t.x + t.w); z.y1 = Math.min(z.y1, t.y); z.y2 = Math.max(z.y2, y2);
    }
    // Zonas que ahora se solapan se juntan.
    zonas.sort((a, b) => a.y1 - b.y1);
    for (let i = 1; i < zonas.length; i++) {
      const a = zonas[i - 1], b = zonas[i];
      if (b.y1 <= a.y2) {
        Object.assign(a, { x1: Math.min(a.x1, b.x1), x2: Math.max(a.x2, b.x2), y2: Math.max(a.y2, b.y2), trazos: [...a.trazos, ...b.trazos], textos: [...a.textos, ...b.textos] });
        zonas.splice(i--, 1); cambio = true;
      }
    }
  }
  for (const t of textos) if (!usados.has(t)) libres.push({ tipo: "texto", t, y: t.y, resalte: resaltes.get(t) || null });
  const dib = zonas.map((z) => ({
    tipo: "dibujo", trazos: z.trazos, textos: z.textos, y: z.y1,
    x1: Math.max(0, Math.floor(z.x1 - margen)), y1: Math.max(0, Math.floor(z.y1 - margen)),
    x2: Math.min(ANCHO, Math.ceil(z.x2 + margen)), y2: Math.ceil(z.y2 + margen),
  }));
  return [...libres, ...dib].sort((a, b) => a.y - b.y || (a.t?.x ?? 0) - (b.t?.x ?? 0));
}

// ---------- XML de Word ----------
const x = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]))
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
const hex = (c) => (/^#[0-9a-f]{6}$/i.test(c || "") ? c.slice(1).toUpperCase() : "1F2937");
// Color del destacador sobre papel blanco (38 % de opacidad, como en pantalla).
const sobreBlanco = (c) => hex(c).match(/../g).map((h) => Math.round(parseInt(h, 16) * 0.38 + 255 * 0.62).toString(16).padStart(2, "0")).join("").toUpperCase();
function runs(texto, { sz, color, bold = false, fondo = null }) {
  const rpr = `<w:rPr>${bold ? "<w:b/>" : ""}<w:color w:val="${color}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>${fondo ? `<w:shd w:val="clear" w:color="auto" w:fill="${fondo}"/>` : ""}</w:rPr>`;
  return String(texto).split("\n").map((l, i) => `${i ? "<w:r><w:br/></w:r>" : ""}<w:r>${rpr}<w:t xml:space="preserve">${x(l)}</w:t></w:r>`).join("");
}
const parrafo = (contenido, { antes = 0, despues = 0, sangria = 0 } = {}) =>
  `<w:p><w:pPr><w:spacing w:before="${Math.round(antes)}" w:after="${Math.round(despues)}"/>${sangria ? `<w:ind w:left="${Math.round(sangria)}"/>` : ""}</w:pPr>${contenido}</w:p>`;
function imagen(rid, n, wEmu, hEmu) {
  return `<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${wEmu}" cy="${hEmu}"/><wp:docPr id="${n}" name="Dibujo ${n}"/>`
    + `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:nvPicPr><pic:cNvPr id="${n}" name="dibujo${n}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${wEmu}" cy="${hEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}
const horaCorta = (iso) => { try { return new Date(iso).toLocaleTimeString("es", { hour: "2-digit", minute: "2-digit" }); } catch { return ""; } };

// rasterizar(bloqueDibujo) → Promise<Uint8Array PNG> (en el navegador, con canvas; ver rasterizarCanvas).
export async function notaADocx({ titulo, doc, trans = [], autor = "", proyecto = "", fecha = new Date() }, rasterizar) {
  const tit = tituloNota(titulo, doc, fecha);
  const media = [], cuerpo = [];
  cuerpo.push(parrafo(runs(tit, { sz: 36, color: "1F2937", bold: true }), { despues: 60 }));
  const sub = [proyecto && `Proyecto ${proyecto}`, autor, new Intl.DateTimeFormat("es", { dateStyle: "long", timeStyle: "short" }).format(fecha)].filter(Boolean).join(" · ");
  cuerpo.push(parrafo(runs(sub, { sz: 18, color: "6B7280" }), { despues: 240 }));
  let fin = 0; // dónde terminó el bloque anterior (unidades de hoja), para respetar los espacios
  const gap = (y) => Math.min(1440, Math.max(0, (y - fin) * TW_UNIDAD * 0.6));
  for (const b of planBloques(doc)) {
    if (b.tipo === "texto") {
      const t = b.t, sz = Math.max(12, Math.round((t.fs || 20) * PT_UNIDAD * 2));
      cuerpo.push(parrafo(runs(t.t.trim(), { sz, color: hex(t.c), fondo: b.resalte ? sobreBlanco(b.resalte) : null }), { antes: gap(t.y), despues: 80, sangria: Math.min(t.x, ANCHO * 0.6) * TW_UNIDAD }));
      fin = t.y + altoTexto(t);
    } else {
      const png = await rasterizar(b);
      if (!png) continue;
      media.push(png);
      const n = media.length, w = (b.x2 - b.x1) * EMU_UNIDAD, h = (b.y2 - b.y1) * EMU_UNIDAD;
      cuerpo.push(imagen(`rIdImg${n}`, n, Math.round(w), Math.round(h)));
      fin = b.y2;
    }
  }
  if (trans.length) {
    cuerpo.push(parrafo(runs("Transcripción", { sz: 28, color: "1F2937", bold: true }), { antes: 360, despues: 120 }));
    for (const s of trans) cuerpo.push(parrafo(runs(`${horaCorta(s.t)}  `, { sz: 18, color: "6B7280" }) + (s.n ? runs(`${s.n}: `, { sz: 22, color: "1F2937", bold: true }) : "") + runs(s.s, { sz: 22, color: "1F2937" }), { despues: 80 }));
  }
  const datos = await codificar({ v: 2, titulo: titulo || "", doc, trans });
  const docXml = `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${cuerpo.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const rels = media.map((_, i) => `<Relationship Id="rIdImg${i + 1}" Type="${REL}/image" Target="media/dibujo${i + 1}.png"/>`).join("")
    + `<Relationship Id="rIdNota" Type="${REL}/customXml" Target="../customXml/item1.xml"/>`;
  const core = `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${x(tit)}</dc:title><dc:creator>${x(autor)}</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${fecha.toISOString().replace(/\.\d+Z$/, "Z")}</dcterms:created></cp:coreProperties>`;
  return zipStore([
    ["[Content_Types].xml", `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`],
    ["_rels/.rels", `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`],
    ["docProps/core.xml", core],
    ["word/document.xml", docXml],
    ["word/_rels/document.xml.rels", `${XML}<Relationships xmlns="${PKG}/relationships">${rels}</Relationships>`],
    ["customXml/item1.xml", `${XML}<nota xmlns="${NS_NOTA}" v="2">${datos}</nota>`],
    ["customXml/itemProps1.xml", `${XML}<ds:datastoreItem ds:itemID="{6E0B3A52-3C4B-4F55-9B8A-0A1B5C0DAB51}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${NS_NOTA}"/></ds:schemaRefs></ds:datastoreItem>`],
    ["customXml/_rels/item1.xml.rels", `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>`],
    ...media.map((png, i) => [`word/media/dibujo${i + 1}.png`, png]),
  ]);
}

// ---------- lectura ----------
// Lee las entradas de un .zip (guardado o comprimido con deflate, como lo deja Word).
export async function leerZip(bytes) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error("No es un archivo Word válido.");
  const n = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const dec = new TextDecoder(), out = new Map();
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const metodo = dv.getUint16(p + 10, true), tam = dv.getUint32(p + 20, true);
    const ln = dv.getUint16(p + 28, true), le = dv.getUint16(p + 30, true), lc = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    const nombre = dec.decode(u8.subarray(p + 46, p + 46 + ln));
    out.set(nombre, async () => {
      const ini = off + 30 + dv.getUint16(off + 26, true) + dv.getUint16(off + 28, true), datos = u8.subarray(ini, ini + tam);
      if (metodo === 0) return datos;
      if (metodo !== 8) throw new Error("Compresión no soportada");
      const r = new Blob([datos]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
      return new Uint8Array(await new Response(r).arrayBuffer());
    });
    p += 46 + ln + le + lc;
  }
  return out;
}

export async function leerNotaDocx(bytes) {
  const zip = await leerZip(bytes), dec = new TextDecoder();
  for (const [nombre, leer] of zip) {
    if (!/^customXml\/item\d+\.xml$/.test(nombre)) continue;
    const xml = dec.decode(await leer());
    if (!xml.includes(NS_NOTA)) continue;
    const m = xml.match(/<nota[^>]*>([^<]*)<\/nota>/);
    const d = m && await decodificar(m[1].trim());
    if (d?.doc) return { titulo: d.titulo || "", doc: d.doc, trans: d.trans || [] };
  }
  return null;
}

// ---------- imagen de un dibujo (navegador) ----------
// curva(points) → atributo "d" de un trazo suave (el mismo que se ve en pantalla).
export function rasterizarCanvas(curva, escala = 2.5) {
  return async (b) => {
    const w = Math.max(1, Math.round((b.x2 - b.x1) * escala)), h = Math.max(1, Math.round((b.y2 - b.y1) * escala));
    const cv = document.createElement("canvas"); cv.width = w; cv.height = h;
    const g = cv.getContext("2d");
    g.fillStyle = "#fff"; g.fillRect(0, 0, w, h);
    g.setTransform(escala, 0, 0, escala, -b.x1 * escala, -b.y1 * escala);
    g.lineCap = "round"; g.lineJoin = "round";
    // Primero el destacador (queda debajo), después el lápiz y los textos.
    for (const tr of [...b.trazos].sort((a, c) => (a.k === "hl" ? 0 : 1) - (c.k === "hl" ? 0 : 1))) {
      g.globalAlpha = tr.k === "hl" ? 0.38 : 1; g.strokeStyle = tr.c; g.lineWidth = tr.w;
      g.stroke(new Path2D(curva(tr)));
    }
    g.globalAlpha = 1; g.textBaseline = "middle";
    for (const t of b.textos) {
      const fs = t.fs || 20, lh = Math.max(fs * 1.25, 32);
      g.font = `${fs}px system-ui, -apple-system, "Segoe UI", sans-serif`; g.fillStyle = t.c || "#1f2937";
      let y = t.y + lh / 2;
      for (const parr of String(t.t).split("\n")) {
        let linea = "";
        for (const pal of parr.split(/(\s+)/)) {
          const prueba = linea + pal;
          if (linea && g.measureText(prueba).width > t.w) { g.fillText(linea.trimEnd(), t.x, y); y += lh; linea = pal.trimStart(); }
          else linea = prueba;
        }
        g.fillText(linea, t.x, y); y += lh;
      }
    }
    const blob = await new Promise((r) => cv.toBlob(r, "image/png"));
    return new Uint8Array(await blob.arrayBuffer());
  };
}
