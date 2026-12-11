// Genera el Word de una cotización con el formato de las ofertas técnico-económicas de Absolute.
//
// Parte de /cotizaciones/plantilla-absolute.docx (estilos, encabezado, pie y tablas de una oferta real)
// y reemplaza sus marcadores. La plantilla se puede cambiar en Word sin tocar el código:
//   {{NUMERO}} {{REV}} {{FECHA}} {{PROYECTO}} {{ATENCION}} {{PREPARADA}} {{APROBADA}} {{LOGO_CLIENTE}}
//   {{#SECCIONES}} … {{/SECCIONES}}   con párrafos muestra {{S.TITULO}} {{S.TEXTO}} {{S.VINETA}} {{S.SUBTITULO}}
//                                     (las secciones con tabla o imágenes agregan, después del texto, una tabla con el
//                                     formato de la tabla de hitos o las imágenes centradas con su título)
//   {{#HITOS}} … {{/HITOS}}           bloque que se quita si no hay hitos; fila {{H.N}} {{H.NOMBRE}} {{H.INICIO}} {{H.DURACION}} {{H.PAGO}}
//   fila de ítems {{I.N}} {{I.DESC}} {{I.PU}} {{I.CANT}} {{I.TOTAL}}, {{TOTAL_NETO}} {{OBSERVACIONES}}
//   {{V.SERV}} {{V.MAT}} {{V.EQ}} {{V.TOTAL}} {{VALIDEZ}} {{DURACION}} {{CONDICIONES}} {{PAGO}} {{IVA_TXT}}
//   {{EMP_RAZON}} {{EMP_RUT}} {{EMP_DIR}} {{EMP_GIRO}} {{TELEFONOS}} {{CORREOS}}
// Un marcador cuyo valor tiene varias líneas repite su párrafo, una vez por línea.
//
// Las funciones sobre XML son puras (se prueban con node --test); generarWord usa JSZip en el navegador.

import { calcular, fmtMonto, totalItem, itemCuenta, porCategoria, plazoHitos, textoSeccion, monedaDe, tipoSeccion, filasConTexto, IMG_ANCHO } from "./datos.js?v=14";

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
  let out = "", idImg = 9100;
  for (const s of secciones) {
    out += p("TITULO", s.titulo) + vacio;
    let previo = null;
    for (const b of bloquesTexto(s.texto)) {
      if (b.tipo === "vineta") out += p("VINETA", b.texto);
      else { if (previo === "vineta") out += vacio; out += b.tipo === "subtitulo" ? p("SUBTITULO", b.texto) : p("TEXTO", b.texto) + vacio; }
      previo = b.tipo;
    }
    if (previo === "vineta") out += vacio;
    if (s.tabla) out += xmlTabla(s.tabla) + vacio;
    for (const im of s.imagenes || []) out += xmlImagenSeccion(im, ++idImg) + vacio;
  }
  return out;
}

// ---------- tablas de las secciones ----------
// Mismo formato que las tablas de hitos y de precios de la plantilla Absolute: ancho completo (10710 dxa), barra
// celeste (00B0F0), fila de título en negrita, encabezados en mayúsculas, Arial 10, bordes negros de 1 pt y filas
// de 0,64 cm. Las columnas de texto largo van alineadas a la izquierda; el resto, centradas. Las tres primeras filas
// se repiten si la tabla pasa de página.
const TBL = { ancho: 10710, colN: 700 };
const RPR = (b) => `<w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Times New Roman" w:hAnsi="Arial" w:cs="Arial"/>${b ? "<w:b/><w:bCs/>" : ""}<w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="es-CL" w:eastAsia="es-CL"/></w:rPr>`;
const BORDES = `<w:tcBorders>${["top", "left", "bottom", "right"].map((k) => `<w:${k} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join("")}</w:tcBorders>`;
const pCelda = (t, { centro = true, negrita = false } = {}) => `<w:p><w:pPr><w:widowControl/><w:autoSpaceDE/><w:autoSpaceDN/>${centro ? `<w:jc w:val="center"/>` : ""}${RPR(negrita)}</w:pPr>`
  + String(t ?? "").split(/\r?\n/).map((l, i) => (l || i ? `<w:r>${RPR(negrita)}${i ? "<w:br/>" : ""}<w:t xml:space="preserve">${escXml(l)}</w:t></w:r>` : "")).join("") + "</w:p>";
const tc = (ancho, contenido, { fill = "FFFFFF", span = 0 } = {}) => `<w:tc><w:tcPr><w:tcW w:w="${ancho}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ""}${BORDES}`
  + `<w:shd w:val="clear" w:color="000000" w:fill="${fill}"/><w:vAlign w:val="center"/></w:tcPr>${contenido}</w:tc>`;
const tr = (celdas, enc = false) => `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="360"/>${enc ? "<w:tblHeader/>" : ""}</w:trPr>${celdas}</w:tr>`;
const largoCol = (t, j) => Math.max(String(t.encabezados[j] ?? "").length, ...t.filas.map((f) => String(f[j] ?? "").length));

// Ancho de cada columna (dxa), según lo largo de su texto; la columna N° es angosta.
export function anchosColumnas(t) {
  const n = t.encabezados.length, fija = t.numerada ? TBL.colN : 0;
  const largo = t.encabezados.map((_, j) => (t.numerada && j === 0 ? 0 : Math.min(40, Math.max(6, largoCol(t, j)))));
  const suma = largo.reduce((a, b) => a + b, 0) || 1, resto = TBL.ancho - fija;
  const w = largo.map((l, j) => (t.numerada && j === 0 ? fija : Math.round((resto * l) / suma)));
  w[n - 1] += TBL.ancho - w.reduce((a, b) => a + b, 0);
  return w;
}
// t = { titulo, encabezados: [...], filas: [[...]], numerada } (ya con la columna N° si corresponde).
export function xmlTabla(t) {
  if (!t?.encabezados?.length) return "";
  const w = anchosColumnas(t), n = w.length;
  const izq = t.encabezados.map((_, j) => !(t.numerada && j === 0) && t.filas.some((f) => String(f[j] ?? "").length > 25));
  return `<w:tbl><w:tblPr><w:tblW w:w="${TBL.ancho}" w:type="dxa"/><w:tblLayout w:type="fixed"/>`
    + `<w:tblCellMar><w:top w:w="15" w:type="dxa"/><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar>`
    + `<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>`
    + `<w:tblGrid>${w.map((x) => `<w:gridCol w:w="${x}"/>`).join("")}</w:tblGrid>`
    + tr(tc(TBL.ancho, pCelda(""), { fill: "00B0F0", span: n }), true)
    + (String(t.titulo || "").trim() ? tr(tc(TBL.ancho, pCelda(String(t.titulo).trim().toLocaleUpperCase("es-CL"), { negrita: true }), { span: n }), true) : "")
    + tr(t.encabezados.map((h, j) => tc(w[j], pCelda(String(h ?? "").toLocaleUpperCase("es-CL")))).join(""), true)
    + t.filas.map((f) => tr(t.encabezados.map((_, j) => tc(w[j], pCelda(f[j], { centro: !izq[j] }))).join(""))).join("")
    + `</w:tbl>`;
}

// ---------- imágenes de las secciones ----------
const EMU_CM = 360000, DXA_CM = 567, ALTO_MAX_CM = 20;
// Tamaño en EMU: el ancho elegido (cm), sin pasar de 20 cm de alto ni deformar la imagen.
export function medidaImagen(im) {
  let cm = Math.min(IMG_ANCHO.max, Math.max(IMG_ANCHO.min, Number(im.anchoCm) || IMG_ANCHO.defecto));
  const r = Number(im.alto) > 0 && Number(im.ancho) > 0 ? im.alto / im.ancho : 0.75;
  if (cm * r > ALTO_MAX_CM) cm = ALTO_MAX_CM / r;
  return [Math.round(cm * EMU_CM), Math.round(cm * r * EMU_CM)];
}
// Imagen centrada; con borde va dentro de una tabla de una celda del mismo ancho, con línea negra de 1/2 pt
// (así se ve igual en Word y en la vista preliminar). Debajo, el título si tiene.
export function xmlImagenSeccion(im, id = 9100) {
  const pp = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0"/><w:jc w:val="center"/></w:pPr>`;
  let x;
  if (!im.rid) {
    x = `<w:p>${pp}<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">${escXml(`[Imagen no disponible: ${im.nombre || "sin nombre"}]`)}</w:t></w:r></w:p>`;
  } else {
    // Letra mínima en el párrafo de la imagen: así no queda un espacio entre la imagen y el borde de abajo.
    const chico = `<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`;
    const [cx, cy] = medidaImagen(im);
    const dibujo = `<w:p>${pp.replace("</w:pPr>", `${chico}</w:pPr>`)}${xmlImagen(im.rid, cx, cy, id, im.nombre || `Imagen ${id}`).replace("<w:r><w:drawing>", `<w:r>${chico}<w:drawing>`)}</w:p>`;
    if (im.borde === false) x = dibujo;
    else {
      const w = Math.round(cx / (EMU_CM / DXA_CM)), b = (k) => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
      x = `<w:tbl><w:tblPr><w:tblW w:w="${w}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${["top", "left", "bottom", "right"].map(b).join("")}</w:tblBorders>`
        + `<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>`
        + `<w:tblLook w:val="0000"/></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/></w:tblGrid>`
        + `<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${dibujo}</w:tc></w:tr></w:tbl>`;
    }
  }
  if (String(im.titulo || "").trim()) {
    x += `<w:p><w:pPr><w:pStyle w:val="Estilo1"/><w:keepLines/><w:spacing w:before="80"/><w:ind w:left="0" w:right="0"/><w:jc w:val="center"/></w:pPr>`
      + `<w:r><w:rPr><w:i/><w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">${escXml(im.titulo.trim())}</w:t></w:r></w:p>`;
  }
  return x;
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
    secciones: (c.secciones || []).filter((s) => s.obligatoria || s.incluida !== false).map((s) => seccionWord(s, c)),
  };
}

// Sección lista para el Word: texto y, según su tipo, la tabla (sin filas vacías, con N° si se pidió) o las imágenes.
export function seccionWord(s, c) {
  const out = { titulo: s.titulo, texto: textoSeccion(s.texto, c), tabla: null, imagenes: [] };
  const t = tipoSeccion(s);
  if (t === "tabla" && s.tabla?.columnas?.length) {
    const tx = (v) => textoSeccion(v, c), filas = filasConTexto(s.tabla).map((f) => s.tabla.columnas.map((_, j) => tx(f[j])));
    const numerada = s.tabla.numerar !== false;
    out.tabla = {
      numerada, titulo: tx(s.tabla.titulo || s.titulo || ""),
      encabezados: [...(numerada ? ["N°"] : []), ...s.tabla.columnas.map(tx)],
      filas: filas.map((f, i) => [...(numerada ? [String(i + 1)] : []), ...f]),
    };
  }
  if (t === "imagen") {
    out.imagenes = (s.imagenes || []).filter((im) => im.archivo).map((im) => ({
      ref: im, nombre: im.nombre || "", titulo: textoSeccion(im.titulo, c), anchoCm: im.anchoCm, borde: im.borde !== false, ancho: im.ancho, alto: im.alto,
    }));
  }
  return out;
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

// imagen(ref): devuelve el Blob de una imagen de sección (ref = la imagen guardada en la sección). Sin ella, o si
// falla, en el Word queda el aviso "[Imagen no disponible]".
export async function generarWord(cot, { cliente = null, cfg, equipo = [], imagen = null } = {}) {
  const JSZip = await cargarJSZip();
  const zip = await JSZip.loadAsync(await plantillaBytes(cfg.plantillaWord || "/cotizaciones/plantilla-absolute.docx"));
  const datos = valoresWord(cot, { cfg, equipo });
  const relsPath = "word/_rels/document.xml.rels";
  let rels = await zip.file(relsPath).async("string");
  let ct = await zip.file("[Content_Types].xml").async("string");
  const agregarMedia = (archivo, bytes, rid, ext, tipo) => {
    zip.file(`word/media/${archivo}`, bytes);
    if (!rels.includes(`Id="${rid}"`)) rels = rels.replace("</Relationships>", `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${archivo}"/></Relationships>`);
    if (!new RegExp(`Extension="${ext}"`, "i").test(ct)) ct = ct.replace(/(<Types[^>]*>)/, `$1<Default Extension="${ext}" ContentType="${tipo}"/>`);
  };

  let logo = null;
  if (cliente?.logo) {
    try {
      const l = await logoPng(cliente.logo);
      agregarMedia("logo-cliente.png", l.bytes, "rIdLogoCliente", "png", "image/png");
      const [cx, cy] = medidaLogo(l.ancho, l.alto);
      logo = { rid: "rIdLogoCliente", cx, cy };
    } catch (e) { console.warn("No se pudo poner el logo del cliente", e); }
  }

  let n = 0;
  const imgs = datos.secciones.flatMap((s) => s.imagenes);
  await Promise.all(imgs.map(async (im) => {
    if (!imagen) return;
    try {
      const blob = await imagen(im.ref);
      const png = /png/i.test(blob.type), ext = png ? "png" : "jpg", k = ++n;
      agregarMedia(`seccion-${k}.${ext}`, new Uint8Array(await blob.arrayBuffer()), `rIdSecImg${k}`, ext, png ? "image/png" : "image/jpeg");
      im.rid = `rIdSecImg${k}`;
    } catch (e) { console.warn("No se pudo poner la imagen", im.nombre, e); }
  }));
  zip.file(relsPath, rels);
  zip.file("[Content_Types].xml", ct);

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
