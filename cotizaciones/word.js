// Genera el Word de una cotización con el formato de las ofertas técnico-económicas de Absolute.
//
// Parte de /cotizaciones/plantilla-absolute.docx (estilos, encabezado, pie y tablas de una oferta real)
// y reemplaza sus marcadores. La plantilla se puede cambiar en Word sin tocar el código:
//   {{NUMERO}} {{REV}} {{FECHA}} {{PROYECTO}} {{ATENCION}} {{PREPARADA}} {{APROBADA}} {{LOGO_CLIENTE}}
//   {{#SECCIONES}} … {{/SECCIONES}}   con párrafos muestra {{S.TITULO}} {{S.TEXTO}} {{S.VINETA}} {{S.SUBTITULO}}
//   {{#HITOS}} … {{/HITOS}}           bloque que se quita si no hay hitos; fila {{H.N}} {{H.NOMBRE}} {{H.INICIO}} {{H.DURACION}} {{H.PAGO}}
//   fila de ítems {{I.N}} {{I.DESC}} {{I.PU}} {{I.CANT}} {{I.TOTAL}}, {{TOTAL_NETO}} {{OBSERVACIONES}}
//   {{V.SERV}} {{V.MAT}} {{V.EQ}} {{V.TOTAL}} {{VALIDEZ}} {{DURACION}} {{CONDICIONES}} {{PAGO}} {{IVA_TXT}}
//   {{EMP_RAZON}} {{EMP_RUT}} {{EMP_DIR}} {{EMP_GIRO}} {{TELEFONOS}} {{CORREOS}}
// Un marcador cuyo valor tiene varias líneas repite su párrafo, una vez por línea.
//
// Las funciones sobre XML son puras (se prueban con node --test); generarWord usa JSZip en el navegador.

import { calcular, fmtMonto, totalItem, itemCuenta, porCategoria, plazoHitos, textoSeccion, monedaDe } from "./datos.js";

const JSZIP_CDN = "https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js";

export const escXml = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const RE_P = /<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;
const RE_TR = /<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/g;
const textoDe = (xml) => (xml.match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, "")).join("")
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&amp;/g, "&");

// Word suele partir un marcador en varias corridas ({{NUM + ERO}}). Deja cada párrafo con marcadores
// en una sola corrida (con el formato de la primera). Los párrafos con imágenes no se tocan.
export function unirCorridas(xml) {
  return xml.replace(RE_P, (p) => {
    if (!p.includes("{{") && !/\{<\/w:t>/.test(p)) return p;
    const txt = textoDe(p);
    if (!/\{\{[^}]+\}\}/.test(txt) || p.includes("<w:drawing")) return p;
    const tokens = txt.match(/\{\{[^}]+\}\}/g);
    if (tokens.every((t) => p.includes(escXml(t)))) return p; // ya está entero
    const ini = p.match(/^<w:p(?:\s[^>]*)?>/)[0];
    const ppr = (p.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [""])[0];
    const run = (p.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g) || []).find((r) => /<w:t[\s>]/.test(r)) || "";
    const rpr = (run.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [""])[0];
    return `${ini}${ppr}<w:r>${rpr}<w:t xml:space="preserve">${escXml(txt)}</w:t></w:r></w:p>`;
  });
}

// Reemplaza marcadores en un trozo de XML. vals: { "NUMERO": "6927", "CONDICIONES": ["línea 1", "línea 2"] }.
// Un valor lista repite el párrafo que lo contiene (lista vacía = párrafo vacío).
export function reemplazar(xml, vals) {
  return xml.replace(RE_P, (p) => {
    if (!p.includes("{{")) return p;
    const multi = Object.keys(vals).find((k) => Array.isArray(vals[k]) && p.includes(`{{${k}}}`));
    const simple = (x) => x.replace(/\{\{([^{}]+)\}\}/g, (m, k) => (k in vals && !Array.isArray(vals[k]) ? escXml(vals[k]) : m));
    if (!multi) return simple(p);
    const lineas = vals[multi].length ? vals[multi] : [""];
    return lineas.map((l) => simple(p.split(`{{${multi}}}`).join(escXml(l)))).join("");
  });
}

// Repite la fila de tabla que contiene {{P.x}} una vez por registro. registros: [{ x: "…" }].
export function repetirFilas(xml, prefijo, registros) {
  return xml.replace(RE_TR, (tr) => {
    if (!tr.includes(`{{${prefijo}.`)) return tr;
    return registros.map((r) => reemplazar(tr, Object.fromEntries(Object.entries(r).map(([k, v]) => [`${prefijo}.${k}`, v])))).join("");
  });
}

// Posición [inicio, fin) del párrafo que contiene el texto dado.
function parrafoCon(xml, texto, desde = 0) {
  RE_P.lastIndex = 0;
  for (const m of xml.matchAll(RE_P)) {
    if (m.index >= desde && m[0].includes(texto)) return [m.index, m.index + m[0].length, m[0]];
  }
  return null;
}

// Bloque {{#NOMBRE}} … {{/NOMBRE}}: fn(contenidoInterior) devuelve el XML que lo reemplaza
// (los párrafos marcadores se quitan). Si fn devuelve null se quita todo el bloque.
export function bloque(xml, nombre, fn) {
  const a = parrafoCon(xml, `{{#${nombre}}}`);
  if (!a) return xml;
  const b = parrafoCon(xml, `{{/${nombre}}}`, a[1]);
  if (!b) return xml;
  const r = fn(xml.slice(a[1], b[0]));
  return xml.slice(0, a[0]) + (r ?? "") + xml.slice(b[1]);
}

// Convierte el texto de una sección en párrafos: línea en blanco separa párrafos,
// "- " o "• " al inicio es viñeta y "## " es subtítulo.
export function bloquesTexto(texto) {
  const out = [];
  let parrafo = [];
  const cerrar = () => { if (parrafo.length) out.push({ tipo: "texto", texto: parrafo.join(" ") }); parrafo = []; };
  for (const raw of String(texto || "").split(/\r?\n/)) {
    const l = raw.trim();
    if (!l || /^[-•*]$/.test(l)) { cerrar(); continue; }
    const v = /^[-•*]\s+(.*)$/.exec(l), s = /^#{2,3}\s+(.*)$/.exec(l);
    if (v) { cerrar(); if (v[1].trim()) out.push({ tipo: "vineta", texto: v[1].trim() }); }
    else if (s) { cerrar(); out.push({ tipo: "subtitulo", texto: s[1].trim() }); }
    else parrafo.push(l);
  }
  cerrar();
  return out;
}

// Arma las secciones con los párrafos muestra de la plantilla.
export function xmlSecciones(interior, secciones) {
  const muestra = (k) => (parrafoCon(interior, `{{S.${k}}}`) || [0, 0, ""])[2];
  const m = { TITULO: muestra("TITULO"), TEXTO: muestra("TEXTO"), VINETA: muestra("VINETA") || muestra("TEXTO"), SUBTITULO: muestra("SUBTITULO") || muestra("TITULO") };
  const p = (k, t) => m[k].replace(/\{\{S\.[A-Z]+\}\}/g, () => escXml(t));
  const vacio = p("TEXTO", "");
  let out = "";
  for (const s of secciones) {
    out += p("TITULO", s.titulo) + vacio;
    let previo = null;
    for (const b of bloquesTexto(s.texto)) {
      if (b.tipo === "vineta") out += p("VINETA", b.texto);
      else { if (previo === "vineta") out += vacio; out += b.tipo === "subtitulo" ? p("SUBTITULO", b.texto) : p("TEXTO", b.texto) + vacio; }
      previo = b.tipo;
    }
    if (previo === "vineta") out += vacio;
  }
  return out;
}

const fechaDMA = (iso) => { const [y, m, d] = String(iso || "").slice(0, 10).split("-"); return y ? `${d}-${m}-${y}` : ""; };
const lineas = (t) => String(t || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
const semanas = (n) => `${n} semana${Number(n) === 1 ? "" : "s"}`;

// Valores de todos los marcadores. equipo: filas de CotizacionesEquipo (para teléfonos y correos).
export function valoresWord(c, { cfg, equipo = [] } = {}) {
  const t = calcular(c, cfg), cat = porCategoria(c), m = (n) => fmtMonto(n, c.moneda, cfg);
  const dec = monedaDe(c.moneda, cfg).decimales;
  const items = (c.items || []).filter((it) => itemCuenta(it) || it.opcional);
  const personas = [c.responsable, c.aprobador].filter(Boolean)
    .map((correo) => equipo.find((e) => e.correo === String(correo).toLowerCase()) || { correo, telefono: "" });
  const obs = lineas(c.observaciones);
  if (Number(c.descuentoPct)) obs.unshift(`Incluye descuento de ${c.descuentoPct}% (${m(t.descuento)}) sobre ${m(t.subtotal)}.`);
  const plazo = plazoHitos(c.hitos);
  const duracion = c.duracionTexto || (plazo ? semanas(plazo) : "");
  const e = cfg.empresa || {};
  return {
    vals: {
      NUMERO: c.numero || "", REV: String(c.revision ?? 0), FECHA: fechaDMA(c.fechaEmision), PROYECTO: c.titulo || "",
      ATENCION: c.contacto?.nombre || "", PREPARADA: c.responsableNombre || c.responsable || "", APROBADA: c.aprobadorNombre || c.aprobador || "",
      TOTAL_NETO: m(t.neto), OBSERVACIONES: obs,
      "V.SERV": cat.Servicios ? m(cat.Servicios) : "", "V.MAT": cat.Materiales ? m(cat.Materiales) : "", "V.EQ": cat.Equipos ? m(cat.Equipos) : "",
      "V.TOTAL": m(t.neto), VALIDEZ: `${c.validezDias ?? 30} días`, DURACION: duracion,
      CONDICIONES: lineas(c.condiciones), PAGO: c.condicionesPago || "",
      IVA_TXT: Number(c.ivaPct) ? `VALOR NETO NO INCLUYE I.V.A. ${c.ivaPct}%` : "VALOR EXENTO DE I.V.A.",
      EMP_RAZON: e.razonSocial || e.nombre || "", EMP_RUT: e.rut || "", EMP_DIR: e.direccion || "", EMP_GIRO: e.giro || "",
      TELEFONOS: personas.map((p) => p.telefono).filter(Boolean), CORREOS: personas.map((p) => p.correo).filter(Boolean),
    },
    items: items.map((it, i) => ({
      N: String(i + 1),
      DESC: [it.descripcion, ...lineas(it.detalle), ...(itemCuenta(it) ? [] : ["(Opcional: no incluido en el total)"])].filter(Boolean),
      PU: m(it.precio), CANT: new Intl.NumberFormat("es-CL", { maximumFractionDigits: 2 }).format(Number(it.cantidad) || 0) + (it.unidad && it.unidad !== "gl" ? ` ${it.unidad}` : ""),
      TOTAL: itemCuenta(it) ? m(Math.round(totalItem(it) * 10 ** dec) / 10 ** dec) : "Opcional",
    })),
    hitos: (c.hitos || []).map((h, i) => ({
      N: String(i + 1), NOMBRE: h.nombre || "", INICIO: `Semana ${Number(h.inicio) || 1}`, DURACION: semanas(Number(h.duracion) || 0),
      PAGO: Number(h.pago) ? `${h.pago}%` : "—",
    })),
    secciones: (c.secciones || []).filter((s) => s.obligatoria || s.incluida !== false)
      .map((s) => ({ titulo: s.titulo, texto: textoSeccion(s.texto, c) })),
  };
}

// Imagen en línea (logo del cliente). rid: relación de la imagen; cx, cy en EMU.
export function xmlImagen(rid, cx, cy, id = 9001, nombre = "Logo cliente") {
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${escXml(nombre)}"/>`
    + `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="${escXml(nombre)}"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`
    + `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

// Tamaño del logo en la portada: cabe en 5 × 4 cm sin deformarse.
export function medidaLogo(ancho, alto, maxCm = [5, 4]) {
  const emu = 360000, r = Math.min((maxCm[0] * emu) / ancho, (maxCm[1] * emu) / alto);
  return [Math.round(ancho * r), Math.round(alto * r)];
}

// Rellena el document.xml. logo = { rid, cx, cy } o null.
export function rellenarDocumento(xml, datos, logo = null) {
  let x = unirCorridas(xml);
  x = bloque(x, "SECCIONES", (interior) => xmlSecciones(interior, datos.secciones));
  x = bloque(x, "HITOS", (interior) => (datos.hitos.length ? repetirFilas(interior, "H", datos.hitos) : null));
  x = repetirFilas(x, "I", datos.items);
  const pl = parrafoCon(x, "{{LOGO_CLIENTE}}");
  if (pl) {
    const sinTexto = pl[2].replace(/<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*\{\{LOGO_CLIENTE\}\}[\s\S]*?<\/w:r>/, logo ? xmlImagen(logo.rid, logo.cx, logo.cy) : "");
    x = x.slice(0, pl[0]) + sinTexto + x.slice(pl[1]);
  }
  return reemplazar(x, datos.vals);
}

// ---------- navegador ----------
export function cargarJSZip() {
  if (window.JSZip) return Promise.resolve(window.JSZip);
  return new Promise((ok, mal) => {
    const s = document.createElement("script");
    s.src = JSZIP_CDN; s.onload = () => ok(window.JSZip); s.onerror = () => mal(new Error("No se pudo cargar JSZip (sin conexión)."));
    document.head.appendChild(s);
  });
}

// La plantilla Word se baja una vez por página (la vista preliminar la usa en cada cambio).
const plantillas = new Map();
function plantillaBytes(url) {
  if (!plantillas.has(url)) {
    plantillas.set(url, fetch(url).then((r) => { if (!r.ok) throw new Error("No se encontró la plantilla Word de Absolute."); return r.arrayBuffer(); })
      .catch((e) => { plantillas.delete(url); throw e; }));
  }
  return plantillas.get(url);
}

// Lee un logo (data URL) y lo deja en PNG con sus medidas.
async function logoPng(dataUrl) {
  const img = new Image();
  img.src = dataUrl;
  await img.decode();
  const cv = document.createElement("canvas");
  cv.width = img.naturalWidth; cv.height = img.naturalHeight;
  cv.getContext("2d").drawImage(img, 0, 0);
  const blob = await new Promise((r) => cv.toBlob(r, "image/png"));
  return { bytes: new Uint8Array(await blob.arrayBuffer()), ancho: img.naturalWidth, alto: img.naturalHeight };
}

export async function generarWord(cot, { cliente = null, cfg, equipo = [] } = {}) {
  const JSZip = await cargarJSZip();
  const zip = await JSZip.loadAsync(await plantillaBytes(cfg.plantillaWord || "/cotizaciones/plantilla-absolute.docx"));
  const datos = valoresWord(cot, { cfg, equipo });

  let logo = null;
  if (cliente?.logo) {
    try {
      const l = await logoPng(cliente.logo);
      zip.file("word/media/logo-cliente.png", l.bytes);
      const relsPath = "word/_rels/document.xml.rels";
      let rels = await zip.file(relsPath).async("string");
      const rid = "rIdLogoCliente";
      if (!rels.includes(rid)) rels = rels.replace("</Relationships>", `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo-cliente.png"/></Relationships>`);
      zip.file(relsPath, rels);
      let ct = await zip.file("[Content_Types].xml").async("string");
      if (!/Extension="png"/i.test(ct)) ct = ct.replace("<Types ", "<Types ").replace(/(<Types[^>]*>)/, `$1<Default Extension="png" ContentType="image/png"/>`);
      zip.file("[Content_Types].xml", ct);
      const [cx, cy] = medidaLogo(l.ancho, l.alto);
      logo = { rid, cx, cy };
    } catch (e) { console.warn("No se pudo poner el logo del cliente", e); }
  }

  const doc = await zip.file("word/document.xml").async("string");
  zip.file("word/document.xml", rellenarDocumento(doc, datos, logo));
  for (const f of Object.keys(zip.files).filter((n) => /^word\/(header|footer)\d*\.xml$/.test(n))) {
    zip.file(f, reemplazar(unirCorridas(await zip.file(f).async("string")), datos.vals));
  }
  return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
}

// Sin tildes ni símbolos: algunos navegadores descartan el nombre si trae caracteres especiales.
export const nombreArchivo = (c) => `Oferta_${c.numero || "borrador"}_Rev${c.revision ?? 0}_${String(c.titulo || "")}`
  .normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^A-Za-z0-9 _.-]+/g, "").replace(/\s+/g, "_").slice(0, 90) + ".docx";
