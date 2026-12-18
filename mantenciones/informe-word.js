// Generador del informe mensual en Word a partir de un informe anterior (pedido de Ignacio, 2026-12-16).
//
// La "plantilla" es el .docx de un informe ya emitido (p. ej. el de abril 2026). Se conserva todo lo que no cambia
// de un mes a otro: estilos, logos, encabezado, pie, portada, introducción y "FIN DOCUMENTO". Se cambia:
//   - el N° de informe (el de la base pasa a ser el "documento anterior") y el período ("ABRIL 2026" → "MAYO 2026");
//   - la fecha y las iniciales de las filas "Revisión" (portada y pie);
//   - las actividades: se borra lo que había bajo "Actividades realizadas" y se escriben las nuevas, con sus fotos
//     y pies "Ilustración N" (campo SEQ, como los pone Word);
//   - el índice y la tabla de ilustraciones: quedan con los títulos nuevos y marcados para que Word los actualice
//     (números de página) al abrir el documento.
// Todo es texto XML: funciona igual en el navegador y en node (pruebas). JSZip lo pone quien llama.

const escXml = (s) => String(s ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const desXml = (s) => String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
const RE_T = /(<w:t(?:\s[^>]*)?>)([^<]*)(<\/w:t>)/g;
// Párrafos "hoja" (sin otro párrafo adentro): los cuadros de texto de la portada traen párrafos dentro de párrafos.
const RE_P_HOJA = /<w:p(?:\s[^>]*)?>(?:(?!<w:p[\s>])[\s\S])*?<\/w:p>/g;
const RE_TR = /<w:tr(?:\s[^>]*)?>(?:(?!<w:tr[\s>])[\s\S])*?<\/w:tr>/g;
const RE_TC = /<w:tc(?:\s[^>]*)?>[\s\S]*?<\/w:tc>/g;
export const textoXml = (xml) => desXml((String(xml).match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, "")).join(""));

export const MESES_MAY = ["ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"];
const sinTildes = (s) => String(s).normalize("NFD").replace(/[̀-ͯ]/g, "");

// ---------- reemplazo de texto aunque Word lo haya partido en varias corridas ----------
// reglas: [[RegExp global, (coincidencia, ...grupos) → texto nuevo]]. Lo nuevo queda en la primera corrida que
// tocaba la coincidencia (con su formato); a las demás se les quita su parte.
export function reemplazarTexto(xml, reglas) {
  return xml.replace(RE_P_HOJA, (p) => {
    const trozos = [];
    p.replace(RE_T, (m, a, t, b, off) => { trozos.push({ off, largo: m.length, a, b, t: desXml(t) }); return m; });
    if (!trozos.length) return p;
    let cambio = false;
    for (const [re, fn] of reglas) {
      const total = trozos.map((x) => x.t).join("");
      const hits = [...total.matchAll(new RegExp(re.source, re.flags.includes("g") ? re.flags : re.flags + "g"))];
      for (const h of hits.reverse()) {
        const nuevo = typeof fn === "function" ? fn(...h) : fn;
        if (nuevo === h[0]) continue;
        const ini = h.index, fin = h.index + h[0].length, inicios = [];
        let pos = 0, puesto = false;
        for (const x of trozos) { inicios.push(pos); pos += x.t.length; }
        trozos.forEach((x, i) => {
          const a0 = inicios[i], a1 = a0 + x.t.length;
          if (a1 <= ini || a0 >= fin) return;
          x.t = x.t.slice(0, Math.max(ini, a0) - a0) + (puesto ? "" : nuevo) + x.t.slice(Math.min(fin, a1) - a0);
          puesto = true;
        });
        cambio = true;
      }
    }
    if (!cambio) return p;
    let out = "", ult = 0;
    for (const x of trozos) {
      const a = /xml:space=/.test(x.a) ? x.a : x.a.replace(/^<w:t/, '<w:t xml:space="preserve"');
      out += p.slice(ult, x.off) + a + escXml(x.t) + x.b; ult = x.off + x.largo;
    }
    return out + p.slice(ult);
  });
}

// Deja en la celda sólo `texto` (en la primera corrida con texto; las demás quedan vacías).
function textoCelda(tc, texto) {
  let primero = true;
  return tc.replace(RE_T, (m, a, t, b) => {
    const s = primero ? escXml(texto) : ""; primero = false;
    return (/xml:space=/.test(a) ? a : a.replace(/^<w:t/, '<w:t xml:space="preserve"')) + s + b;
  });
}
const RE_FECHA = /^\s*\d{1,2}\s*[/-]\s*\d{1,2}\s*[/-]\s*\d{2,4}\s*$/;
// Filas de revisión (portada y pie): las que empiezan con una fecha. Columnas: Fecha, Emitido para, Prep., Rev., Apro., N°, Rev.
export function fijarFilasRevision(xml, { fecha = "", prep = "", rev = "", apro = "" } = {}) {
  return xml.replace(RE_TR, (tr) => {
    const celdas = tr.match(RE_TC) || [];
    if (celdas.length < 5 || !RE_FECHA.test(textoXml(celdas[0]))) return tr;
    const nuevos = [fecha, null, prep, rev, apro];
    let out = tr;
    celdas.forEach((c, i) => { if (nuevos[i]) out = out.replace(c, textoCelda(c, nuevos[i])); });
    return out;
  });
}

// Tablas de revisiones (portada con "Observaciones" y pie): filas = revisiones de la más nueva a la más antigua,
// { fecha, emitido, prep, rev, apro, numero, revision, obs } (lo que no venga queda como estaba).
//   - Portada: las filas con N° de revisión (1, 2…) se reemplazan por `filas`; las de letra (A = revisión interna)
//     quedan al final con la fecha e iniciales de la revisión más antigua.
//   - Pie (sin "Observaciones"): una fila, la revisión vigente.
const RE_TBL = /<w:tbl>(?:(?!<w:tbl>)[\s\S])*?<\/w:tbl>/g;
export function aplicarRevisiones(xml, filas = []) {
  if (!filas.length) return xml;
  const celdasDe = (tr) => tr.match(RE_TC) || [];
  const llenar = (tr, f) => {
    let out = tr;
    const vals = [f.fecha, f.emitido, f.prep, f.rev, f.apro, f.numero, f.revision, f.obs];
    celdasDe(tr).forEach((c, i) => { if (vals[i]) out = out.replace(c, textoCelda(c, String(vals[i]))); });
    return out;
  };
  return xml.replace(RE_TBL, (tbl) => {
    const fechas = [...tbl.matchAll(RE_TR)].filter((m) => { const c = celdasDe(m[0]); return c.length >= 5 && RE_FECHA.test(textoXml(c[0])); });
    if (!fechas.length) return tbl;
    let nuevas;
    if (celdasDe(fechas[0][0]).length < 8) nuevas = [llenar(fechas[0][0], filas[0]), ...fechas.slice(1).map((m) => m[0])];
    else {
      const revDe = (tr) => textoXml(celdasDe(tr)[6] || "").trim();
      const numericas = fechas.filter((m) => !/^[A-Z]$/i.test(revDe(m[0])));
      const letras = fechas.filter((m) => !numericas.includes(m));
      const molde = (numericas[0] || fechas[0])[0], ult = filas[filas.length - 1];
      nuevas = [...filas.map((f, i) => llenar(i < numericas.length ? numericas[i][0] : molde, f)),
        ...letras.map((m) => llenar(m[0], { fecha: ult.fecha, prep: ult.prep, rev: ult.rev, apro: ult.apro }))];
    }
    const ini = fechas[0].index, fin = fechas.at(-1).index + fechas.at(-1)[0].length;
    return tbl.slice(0, ini) + nuevas.join("") + tbl.slice(fin);
  });
}
// "042401_INFMAN_024 REV.2" → "2"; sin revisión → "".
export const revisionDe = (numero) => (/REV\.?\s*(\w+)\s*$/i.exec(String(numero || "")) || [])[1]?.toUpperCase() || "";
// Siguiente revisión: 1 → 2, A → B.
export const siguienteRevision = (r) => (/^\d+$/.test(r) ? String(Number(r) + 1) : /^[A-Y]$/i.test(r) ? String.fromCharCode(r.toUpperCase().charCodeAt(0) + 1) : "2");

// ---------- lectura de la base ----------
const estiloPorNombre = (styles, nombre) => {
  const m = new RegExp(`<w:style\\b[^>]*w:styleId="([^"]+)"[^>]*>(?:(?!</w:style>)[\\s\\S])*?<w:name w:val="${nombre}"/>`, "i").exec(styles);
  return m ? m[1] : "";
};
export function estilosBase(styles) {
  return {
    h1: estiloPorNombre(styles, "heading 1") || "Ttulo1", h2: estiloPorNombre(styles, "heading 2") || "Ttulo2",
    pie: estiloPorNombre(styles, "caption") || "Descripcin",
  };
}
const estiloDe = (p) => (/<w:pStyle w:val="([^"]+)"/.exec(p) || [])[1] || "";
const RE_INFORME = /\b(\d+[_-][A-Z]+[_-]\d+)\b/g;

// Qué informe es la base: N°, documento anterior, período y cuántas actividades e ilustraciones tiene.
export function analizarBase(documentXml, styles = "") {
  const est = estilosBase(styles), parrafos = documentXml.match(RE_P_HOJA) || [];
  const texto = parrafos.map(textoXml).join("\n");
  const per = /Periodo\s+([A-ZÁÉÍÓÚa-záéíóú]+)\s+(\d{4})/i.exec(texto);
  const mes = per ? MESES_MAY.indexOf(sinTildes(per[1]).toUpperCase()) + 1 : 0;
  const numDoc = /N[uú]mero\s+Documento\s*:\s*(\d+[_-][A-Z]+[_-]\d+)/i.exec(texto);
  const iAnt = texto.search(/DOCUMENTO\s+ANTERIOR/i);
  const ant = iAnt >= 0 ? new RegExp(RE_INFORME.source).exec(texto.slice(iAnt)) : null;
  const seq = /SEQ\s+(\S+)/.exec(documentXml);
  return {
    numero: numDoc ? numDoc[1].toUpperCase() : "", anterior: ant ? ant[1].toUpperCase() : "",
    periodo: per && mes ? `${per[2]}-${String(mes).padStart(2, "0")}` : "",
    actividades: parrafos.filter((p) => estiloDe(p) === est.h2).length,
    ilustraciones: (documentXml.match(/SEQ\s+\S+/g) || []).length,
    etiquetaFigura: seq ? seq[1] : "Ilustración",
    tieneActividades: parrafos.some((p) => estiloDe(p) === est.h1 && /actividades/i.test(textoXml(p))),
  };
}

// ---------- piezas nuevas ----------
const EMU_CM = 360000;
const ANCHO = { 1: 15, 2: 8 }, ALTO = { 1: 11, 2: 7 };
export function medidaFoto(f, columnas = 1) {
  const r = Number(f.alto) > 0 && Number(f.ancho) > 0 ? f.alto / f.ancho : 0.75;
  let cm = ANCHO[columnas] || ANCHO[1];
  if (cm * r > (ALTO[columnas] || ALTO[1])) cm = (ALTO[columnas] || ALTO[1]) / r;
  return [Math.round(cm * EMU_CM), Math.round(cm * r * EMU_CM)];
}
const imagen = (rid, cx, cy, id, nombre) => `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>`
  + `<wp:docPr id="${id}" name="${escXml(nombre)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>`
  + `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
  + `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${escXml(nombre)}"/><pic:cNvPicPr/></pic:nvPicPr>`
  + `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
  + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`
  + `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const run = (t, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${escXml(t)}</w:t></w:r>`;
const parrafo = (t, ppr = `<w:jc w:val="both"/>`, rpr = "") => `<w:p><w:pPr>${ppr}</w:pPr>${run(t, rpr)}</w:p>`;

// ---------- formato de la plantilla ----------
// Las actividades nuevas copian la letra, el tamaño y el color de las de la plantilla: para cada tipo de párrafo
// (frase del área, título del trabajo, texto y pie de foto) se toma el formato más usado en la plantilla, también el
// que está puesto a mano en el párrafo y no en el estilo.
const sinCambios = (x) => x.replace(/<w:(?:pPrChange|rPrChange)\b[\s\S]*?<\/w:(?:pPrChange|rPrChange)>/g, "").replace(/<w:(?:rsid\w*|proofErr|lastRenderedPageBreak)\b[^>]*\/>/g, "");
function pprDe(p) {
  const m = /<w:pPr>([\s\S]*?)<\/w:pPr>/.exec(p);
  // Sin saltos de sección ni numeración de listas sueltas.
  return m ? sinCambios(m[1]).replace(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g, "").replace(/<w:framePr\b[^>]*\/>/g, "") : "";
}
// Formato del primer texto del párrafo (sin las corridas de campos).
function rprDe(p) {
  const sinPpr = p.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, "");
  for (const r of sinPpr.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g) || []) {
    if (!/<w:t(?:\s[^>]*)?>[^<]*\S/.test(r)) continue;
    const m = /<w:rPr>([\s\S]*?)<\/w:rPr>/.exec(r);
    return m ? sinCambios(m[1]).replace(/<w:(?:noProof|webHidden)\/>/g, "") : "";
  }
  return null;
}
// El más usado, contando cada párrafo por su largo (los párrafos largos son el texto de verdad).
// <w:jc> va en su lugar dentro de <w:pPr> (antes de outlineLvl y del formato de la marca de párrafo).
function conJustificado(ppr) {
  if (/<w:jc /.test(ppr)) return ppr;
  const m = /<w:(?:textDirection|textAlignment|textboxTightWrap|outlineLvl|divId|cnfStyle|rPr)\b/.exec(ppr);
  return m ? `${ppr.slice(0, m.index)}<w:jc w:val="both"/>${ppr.slice(m.index)}` : `${ppr}<w:jc w:val="both"/>`;
}
const masUsado = (lista) => {
  const n = new Map(); for (const [x, peso] of lista) n.set(x, (n.get(x) || 0) + peso);
  return [...n.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
};
export function formatoBase(seccionXml, est) {
  // Sin tablas (su texto suele ir más chico) ni párrafos de imágenes.
  let sx = seccionXml, antes;
  do { antes = sx; sx = sx.replace(/<w:tbl>(?:(?!<w:tbl>)[\s\S])*?<\/w:tbl>/g, ""); } while (sx !== antes);
  const ps = (sx.match(RE_P_HOJA) || []).filter((p) => !/<w:drawing|<w:pict/.test(p));
  const muestra = (filtro) => {
    const xs = ps.filter(filtro).map((p) => [pprDe(p), rprDe(p), Math.max(1, textoXml(p).trim().length)]).filter(([, r]) => r !== null);
    if (!xs.length) return null;
    return { ppr: masUsado(xs.map(([p, , w]) => [p, w])), rpr: masUsado(xs.map(([, r, w]) => [r, w])) };
  };
  const conTexto = (p) => textoXml(p).trim().length > 0;
  const intro = (p) => /^\s*Se\s+detalla/i.test(textoXml(p));
  return {
    intro: muestra((p) => intro(p)),
    h2: muestra((p) => estiloDe(p) === est.h2 && conTexto(p)),
    pie: muestra((p) => estiloDe(p) === est.pie && conTexto(p)),
    texto: muestra((p) => ![est.h1, est.h2, est.pie].includes(estiloDe(p)) && conTexto(p) && !intro(p) && !/<w:fldChar|<w:numPr>/.test(p)),
  };
}
export const lineasTexto = (t) => String(t || "").split(/\r?\n/).map((l) => l.trim()).filter(Boolean);

function pieFigura(est, etiqueta, n, texto, f = null) {
  const ppr = f ? (/<w:pStyle /.test(f.ppr) ? f.ppr : `<w:pStyle w:val="${est.pie}"/>${f.ppr}`) : `<w:pStyle w:val="${est.pie}"/><w:jc w:val="center"/>`;
  const rpr = f?.rpr || "", rprCampo = `<w:rPr>${rpr}${/<w:noProof\/>/.test(rpr) ? "" : "<w:noProof/>"}</w:rPr>`;
  return `<w:p><w:pPr>${ppr}</w:pPr>${run(`${etiqueta} `, rpr)}`
    + `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:instrText xml:space="preserve"> SEQ ${etiqueta} \\* ARABIC </w:instrText></w:r>`
    + `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rprCampo}<w:t>${n}</w:t></w:r><w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:fldChar w:fldCharType="end"/></w:r>`
    + (String(texto || "").trim() ? run(` ${String(texto).trim()}`, rpr) : "") + `</w:p>`;
}
const pImagen = (x) => `<w:p><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0"/><w:jc w:val="center"/></w:pPr>${x}</w:p>`;

// actividades: [{ area, titulo, texto, columnas: 1|2, fotos: [{ rid, ancho, alto, pie }] }] (rid ya puesto).
// Devuelve { xml, titulos: [{ nivel, texto }], figuras: ["Ilustración 1 …"] }.
export function xmlActividades(actividades, { est, etiqueta = "Ilustración", numCapitulo = 2, idBase = 7000, fmt = {} } = {}) {
  let xml = "", n = 0, id = idBase, areaAnt = null, k = 0;
  const titulos = [], figuras = [];
  for (const a of actividades) {
    const area = String(a.area || "").trim();
    if (area && area !== areaAnt) xml += parrafo(`Se detallan actividades realizadas en área ${area}`, fmt.intro ? fmt.intro.ppr : "", fmt.intro?.rpr || "");
    areaAnt = area || areaAnt;
    k++;
    const titulo = String(a.titulo || "").trim() || `Actividad ${k}`;
    const h2ppr = fmt.h2 && /<w:pStyle /.test(fmt.h2.ppr) ? fmt.h2.ppr : `<w:pStyle w:val="${est.h2}"/>`;
    xml += `<w:p><w:pPr>${h2ppr}</w:pPr>${run(titulo, fmt.h2?.rpr || "")}</w:p>`;
    titulos.push({ nivel: 2, texto: `${numCapitulo}.${k} ${titulo}` });
    // El texto va justificado salvo que la plantilla diga otra alineación.
    const tppr = fmt.texto ? conJustificado(fmt.texto.ppr) : undefined;
    for (const l of lineasTexto(a.texto)) xml += parrafo(l, tppr, fmt.texto?.rpr || "");
    const fotos = (a.fotos || []).filter((f) => f.rid);
    const cols = Number(a.columnas) === 2 && fotos.length > 1 ? 2 : 1;
    const pieDe = (f) => { n++; figuras.push(`${etiqueta} ${n}${f.pie ? ` ${String(f.pie).trim()}` : ""}`); return pieFigura(est, etiqueta, n, f.pie, fmt.pie); };
    const dib = (f) => { const [cx, cy] = medidaFoto(f, cols); id++; return imagen(f.rid, cx, cy, id, f.nombre || `Foto ${id}`); };
    if (cols === 1) {
      for (const f of fotos) xml += pImagen(dib(f)) + pieDe(f);
    } else {
      // Dos por fila: tabla sin bordes de dos columnas, cada celda con su foto y su pie.
      const w = 5000, celda = (f) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>${f ? pImagen(dib(f)) + pieDe(f) : "<w:p/>"}</w:tc>`;
      let filas = "";
      for (let i = 0; i < fotos.length; i += 2) filas += `<w:tr><w:trPr><w:cantSplit/></w:trPr>${celda(fotos[i])}${celda(fotos[i + 1])}</w:tr>`;
      xml += `<w:tbl><w:tblPr><w:tblW w:w="${w * 2}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>`
        + ["top", "left", "bottom", "right", "insideH", "insideV"].map((b) => `<w:${b} w:val="nil"/>`).join("")
        + `</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/><w:gridCol w:w="${w}"/></w:tblGrid>${filas}</w:tbl><w:p/>`;
    }
  }
  return { xml, titulos, figuras };
}

// ---------- índices ----------
// Ubica un campo (TOC) por su instrucción: [inicio del párrafo donde empieza, fin del párrafo donde termina].
function rangoCampo(xml, reInstr) {
  const m = reInstr.exec(xml);
  if (!m) return null;
  const ini = xml.lastIndexOf('w:fldCharType="begin"', m.index);
  if (ini < 0) return null;
  const re = /w:fldCharType="(begin|end)"/g; re.lastIndex = ini;
  let prof = 0, fin = -1, x;
  while ((x = re.exec(xml))) { prof += x[1] === "begin" ? 1 : -1; if (prof === 0) { fin = x.index; break; } }
  if (fin < 0) return null;
  const pIni = Math.max(xml.lastIndexOf("<w:p ", ini), xml.lastIndexOf("<w:p>", ini));
  const pFin = xml.indexOf("</w:p>", fin) + 6;
  return pIni >= 0 && pFin > 5 ? [pIni, pFin] : null;
}
// Reescribe un índice con las entradas dadas (sin número de página) y lo marca para que Word lo actualice.
export function reescribirIndice(xml, reInstr, entradas) {
  const r = rangoCampo(xml, reInstr);
  if (!r) return xml;
  const viejo = xml.slice(r[0], r[1]);
  const instr = (/<w:instrText[^>]*>([^<]*TOC[^<]*)<\/w:instrText>/.exec(viejo) || [])[1] || " TOC ";
  const pprs = (viejo.match(/<w:pPr>[\s\S]*?<\/w:pPr>/g) || []);
  const pprNivel = (nivel) => {
    const est = pprs.find((p) => new RegExp(`w:val="[^"]*${nivel}"`).test(p) && /pStyle/.test(p));
    return (est || pprs[0] || "").replace(/<w:rPr>[\s\S]*?<\/w:rPr>/, "");
  };
  const ini = `<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
  const fin = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const lista = entradas.length ? entradas : [{ nivel: 1, texto: "" }];
  const nuevo = lista.map((e, i) => `<w:p>${pprNivel(e.nivel || 1)}${i === 0 ? ini : ""}${run(e.texto)}${i === lista.length - 1 ? fin : ""}</w:p>`).join("");
  return xml.slice(0, r[0]) + nuevo + xml.slice(r[1]);
}

// Marcadores sueltos (al borrar contenido pueden quedar un inicio sin fin o al revés): Word los tolera mal.
export function limpiarMarcadores(xml) {
  const ini = new Set([...xml.matchAll(/<w:bookmarkStart\b[^>]*w:id="(\d+)"/g)].map((m) => m[1]));
  const fin = new Set([...xml.matchAll(/<w:bookmarkEnd\b[^>]*w:id="(\d+)"/g)].map((m) => m[1]));
  return xml.replace(/<w:bookmarkStart\b[^>]*w:id="(\d+)"[^>]*\/>/g, (m, i) => (fin.has(i) ? m : ""))
    .replace(/<w:bookmarkEnd\b[^>]*w:id="(\d+)"[^>]*\/>/g, (m, i) => (ini.has(i) ? m : ""));
}

// Lista de áreas de la introducción ("Se contemplan las siguientes áreas:" y debajo un párrafo corto por área):
// se reemplaza por las áreas del informe, con el formato del primer párrafo de la lista. Un párrafo de lista es corto
// (hasta 6 palabras); el que sigue ("Anexado también se analizan…") no se toca.
export function reemplazarListaAreas(xml, areas, est = {}) {
  const lista = areas.map((a) => String(a || "").trim()).filter(Boolean);
  if (!lista.length) return xml;
  const hojas = [...xml.matchAll(RE_P_HOJA)];
  const i = hojas.findIndex((h) => /(?:^|\s)[áa]reas?\s*:\s*$/i.test(textoXml(h[0]).trim()));
  if (i < 0) return xml;
  const viejos = [];
  for (let j = i + 1; j < hojas.length && viejos.length < 15; j++) {
    const p = hojas[j][0], t = textoXml(p).trim();
    if (!t || t.length > 70 || t.split(/\s+/).length > 6 || [est.h1, est.h2].includes(estiloDe(p)) || p.includes("<w:drawing")) break;
    if (viejos.length && hojas[j].index !== viejos.at(-1).index + viejos.at(-1)[0].length) break; // sólo párrafos seguidos
    viejos.push(hojas[j]);
  }
  if (!viejos.length) return xml;
  const molde = viejos[0][0], ini = molde.match(/^<w:p(?:\s[^>]*)?>/)[0], ppr = (molde.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [""])[0];
  const rpr = ((molde.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g) || []).find((r) => /<w:t[\s>]/.test(r)) || "").match(/<w:rPr>[\s\S]*?<\/w:rPr>/)?.[0] || "";
  const nuevos = lista.map((a) => `${ini}${ppr}<w:r>${rpr}<w:t xml:space="preserve">${escXml(a)}</w:t></w:r></w:p>`).join("");
  const fin = viejos.at(-1).index + viejos.at(-1)[0].length;
  return xml.slice(0, viejos[0].index) + nuevos + xml.slice(fin);
}

// Actividades en el orden de sus áreas (las áreas en el orden dado; dentro de cada una, el orden en que vienen).
export function ordenarPorArea(actividades, areas = []) {
  const orden = [...areas.map((a) => String(a).trim()), ...actividades.map((a) => String(a.area || "").trim())];
  const pos = (a) => orden.indexOf(String(a.area || "").trim());
  return actividades.map((a, i) => [a, i]).sort((x, y) => pos(x[0]) - pos(y[0]) || x[1] - y[1]).map((x) => x[0]);
}

// ---------- documento completo ----------
// datos: { numero, periodo ("2026-05"), fecha ("28/05/2026"), prep, rev, apro, actividades }.
// base: resultado de analizarBase. Devuelve el document.xml nuevo y los títulos.
export function armarDocumento(documentXml, styles, datos, base = analizarBase(documentXml, styles)) {
  const est = estilosBase(styles);
  let x = documentXml;
  // 1. Cortar las actividades de la base: desde después de "Actividades realizadas" hasta el siguiente título 1,
  //    "FIN DOCUMENTO" o el final del cuerpo.
  const hojas = [...x.matchAll(RE_P_HOJA)];
  const hAct = hojas.find((h) => estiloDe(h[0]) === est.h1 && /actividades/i.test(textoXml(h[0])));
  if (!hAct) throw new Error("La plantilla no tiene el título \"Actividades realizadas\" (estilo Título 1).");
  const desde = hAct.index + hAct[0].length;
  const tope = hojas.find((h) => h.index > desde && ((estiloDe(h[0]) === est.h1) || /^\s*FIN DOCUMENTO\s*$/i.test(textoXml(h[0]))));
  let hasta = tope ? tope.index : x.lastIndexOf("<w:sectPr");
  // Si el corte cae dentro de una tabla o cuadro de texto, se mueve al inicio del bloque de primer nivel.
  const cuerpoIni = x.indexOf("<w:body>") + 8;
  const nivel = (pos) => { const s = x.slice(cuerpoIni, pos); return (s.match(/<w:tbl>/g) || []).length - (s.match(/<\/w:tbl>/g) || []).length; };
  while (hasta > desde && nivel(hasta) > 0) hasta = x.lastIndexOf("<w:tbl>", hasta - 1);
  const numCapitulo = hojas.filter((h) => h.index <= hAct.index && estiloDe(h[0]) === est.h1).length || 2;
  const actividades = ordenarPorArea(datos.actividades || [], datos.areas || []);
  const fmt = formatoBase(x.slice(desde, hasta), est);
  const act = xmlActividades(actividades, { est, etiqueta: base.etiquetaFigura, numCapitulo, fmt });
  x = x.slice(0, desde) + act.xml + x.slice(hasta);

  // 2. Índice y tabla de ilustraciones.
  const titulos1 = (x.match(RE_P_HOJA) || []).filter((p) => estiloDe(p) === est.h1).map(textoXml).map((t, i) => ({ nivel: 1, texto: `${i + 1} ${t.trim()}` }));
  const indice = [];
  for (const t of titulos1) { indice.push(t); if (Number(t.texto.split(" ")[0]) === numCapitulo) indice.push(...act.titulos); }
  x = reescribirIndice(x, /TOC\s+\\o/, indice);
  x = reescribirIndice(x, /TOC\s[^<]*\\c\s+&quot;|TOC\s[^<]*\\c\s+"/, act.figuras.map((f) => ({ nivel: 1, texto: f })));

  // 3. Áreas de la introducción: las que tienen trabajos este mes.
  x = reemplazarListaAreas(x, [...new Set(actividades.map((a) => String(a.area || "").trim()).filter(Boolean))], est);
  // 4. N° de informe, documento anterior, período y filas de revisión.
  x = reemplazosComunes(x, datos, base);
  return { xml: limpiarMarcadores(x), titulos: act.titulos, figuras: act.figuras };
}

export function reemplazosComunes(xml, datos, base) {
  const reglas = [];
  const nuevo = String(datos.numero || "").replace(/\s*REV\.?\s*\w+$/i, "").toUpperCase();
  if (base.numero && nuevo && nuevo !== base.numero) {
    // El documento anterior es el número nuevo menos uno (la base puede ser un informe más antiguo).
    const m = /^(.*[_-])(\d+)$/.exec(nuevo);
    const anterior = m && Number(m[2]) > 1 ? `${m[1]}${String(Number(m[2]) - 1).padStart(m[2].length, "0")}` : base.numero;
    const mapa = { [base.numero]: nuevo };
    if (base.anterior && base.anterior !== base.numero) mapa[base.anterior] = anterior;
    const claves = Object.keys(mapa).sort((a, b) => b.length - a.length).map((k) => k.replace(/[_-]/g, "[_-]"));
    reglas.push([new RegExp(claves.join("|"), "gi"), (m) => mapa[m.toUpperCase().replace(/-/g, "_")] ?? m]);
  }
  if (base.periodo && datos.periodo && datos.periodo !== base.periodo) {
    const [ya, ma] = base.periodo.split("-").map(Number), [yn, mn] = datos.periodo.split("-").map(Number);
    const mesB = MESES_MAY[ma - 1], mesN = MESES_MAY[mn - 1];
    const forma = (orig, m) => (orig === orig.toUpperCase() ? m : orig[0] === orig[0].toUpperCase() ? m[0] + m.slice(1).toLowerCase() : m.toLowerCase());
    reglas.push([new RegExp(`\\b(${mesB})(\\s+(?:del?\\s+(?:año\\s+)?)?)${ya}\\b`, "gi"), (m, mes, medio) => `${forma(mes, mesN)}${medio}${yn}`]);
  }
  // La revisión que sigue al N° nuevo ("… REV.1" → "… REV.2"); el documento anterior conserva la suya.
  const rev = revisionDe(datos.numero);
  if (nuevo && rev) reglas.push([new RegExp(`(${nuevo.replace(/[_-]/g, "[_-]")})(\\s*REV\\.?\\s*)(\\w+)`, "gi"), (m, n, sep) => `${n}${sep}${rev}`]);
  let x = reglas.length ? reemplazarTexto(xml, reglas) : xml;
  const filas = datos.revisiones?.length ? datos.revisiones : [{ fecha: datos.fecha, prep: datos.prep, rev: datos.rev, apro: datos.apro, revision: rev }];
  if (filas.some((f) => f.fecha || f.prep || f.rev || f.apro)) x = aplicarRevisiones(x, filas);
  return x;
}

// Pide a Word que actualice los campos (índices, N° de ilustración) al abrir el documento.
export function marcarActualizarCampos(settings) {
  if (/<w:updateFields\b/.test(settings)) return settings.replace(/<w:updateFields\b[^>]*\/>/, '<w:updateFields w:val="true"/>');
  const antes = ["<w:hdrShapeDefaults", "<w:footnotePr", "<w:endnotePr", "<w:compat", "<w:docVars", "<w:rsids", "<m:mathPr", "<w:attachedSchema",
    "<w:themeFontLang", "<w:clrSchemeMapping", "<w:doNotIncludeSubdocsInStats", "<w:doNotAutoCompressPictures", "<w:forceUpgrade", "<w:captions",
    "<w:readModeInkLockDown", "<w:smartTagType", "<sl:schemaLibrary", "<w:shapeDefaults", "<w:doNotEmbedSmartTags", "<w:decimalSymbol", "<w:listSeparator"];
  const pos = antes.map((t) => settings.indexOf(t)).filter((i) => i >= 0);
  const i = pos.length ? Math.min(...pos) : settings.lastIndexOf("</w:settings>");
  return settings.slice(0, i) + '<w:updateFields w:val="true"/>' + settings.slice(i);
}

// ---------- con JSZip ----------
const IMG_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
// zip: JSZip ya cargado con la base. fotos: Map ref → { bytes (Uint8Array), tipo ("image/jpeg"|"image/png") }.
// Las actividades traen fotos [{ ref, ancho, alto, pie }]. Devuelve { titulos, figuras } y deja el zip listo.
export async function armarInforme(zip, datos, fotos = new Map()) {
  const leer = async (n) => (zip.file(n) ? zip.file(n).async("string") : "");
  const [doc, styles, settings, relsTxt, ctTxt] = await Promise.all(["word/document.xml", "word/styles.xml", "word/settings.xml",
    "word/_rels/document.xml.rels", "[Content_Types].xml"].map(leer));
  if (!doc) throw new Error("El archivo de plantilla no es un documento Word (.docx).");
  const base = analizarBase(doc, styles);
  let rels = relsTxt, ct = ctTxt, k = 0;
  const sello = Date.now().toString(36); // nombres nuevos: la base puede ser un informe hecho con este mismo generador
  const actividades = (datos.actividades || []).map((a) => ({
    ...a,
    fotos: (a.fotos || []).map((f) => {
      const b = fotos.get(f.ref);
      if (!b) return { ...f, rid: "" };
      const png = /png/i.test(b.tipo || ""), ext = png ? "png" : "jpeg", n = ++k, rid = `rIdInf${sello}F${n}`;
      zip.file(`word/media/inf-${sello}-${n}.${ext}`, b.bytes);
      rels = rels.replace("</Relationships>", `<Relationship Id="${rid}" Type="${IMG_REL}" Target="media/inf-${sello}-${n}.${ext}"/></Relationships>`);
      if (!new RegExp(`Extension="${ext}"`, "i").test(ct)) ct = ct.replace(/(<Types[^>]*>)/, `$1<Default Extension="${ext}" ContentType="image/${ext}"/>`);
      return { ...f, rid };
    }),
  }));
  const r = armarDocumento(doc, styles, { ...datos, actividades }, base);
  // Imágenes de la base que ya no se usan (las fotos del mes anterior): fuera, para no arrastrar megas.
  const usados = new Set([...r.xml.matchAll(/r:(?:embed|id|link)="([^"]+)"/g)].map((m) => m[1]));
  const otrosRels = (await Promise.all(Object.keys(zip.files).filter((n) => /^word\/_rels\/(?!document\.xml\.rels).+\.rels$/.test(n)).map(leer))).join("");
  rels = rels.replace(/<Relationship\b[^>]*\/>/g, (rel) => {
    const id = (/Id="([^"]+)"/.exec(rel) || [])[1], tipo = (/Type="([^"]+)"/.exec(rel) || [])[1], dest = (/Target="([^"]+)"/.exec(rel) || [])[1] || "";
    if (tipo !== IMG_REL || usados.has(id) || /TargetMode="External"/.test(rel)) return rel;
    const archivo = dest.split("/").pop();
    if (!otrosRels.includes(archivo) && !rels.replace(rel, "").includes(`Target="${dest}"`)) zip.remove(`word/${dest.replace(/^\/?word\//, "")}`);
    return "";
  });
  zip.file("word/document.xml", r.xml);
  zip.file("word/_rels/document.xml.rels", rels);
  zip.file("[Content_Types].xml", ct);
  if (settings) zip.file("word/settings.xml", marcarActualizarCampos(settings));
  for (const n of Object.keys(zip.files).filter((f) => /^word\/(header|footer)\d*\.xml$/.test(f))) zip.file(n, reemplazosComunes(await leer(n), datos, base));
  return { base, titulos: r.titulos, figuras: r.figuras };
}

// Nombre de archivo del informe ("042401_INFMAN_024 REV.1" → "042401_INFMAN_024 REV.1.docx").
export const nombreInforme = (numero, ext = "docx") => `${String(numero || "Informe").replace(/[\\/:*?"<>|#%]+/g, "-").trim()}.${ext}`;
// "2026-05-28" → "28/05/2026" (como viene en la portada).
export const fechaDMA = (iso) => { const [y, m, d] = String(iso || "").slice(0, 10).split("-"); return y && m && d ? `${d}/${m}/${y}` : ""; };
