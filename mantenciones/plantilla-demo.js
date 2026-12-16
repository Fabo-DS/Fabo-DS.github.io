// Plantilla Word ficticia para la demostración (?demo=1) y las pruebas: tiene la misma forma que un informe mensual
// real (portada con N° y período, documento anterior, tabla de revisiones, índice, tabla de ilustraciones,
// introducción, "Actividades realizadas", FIN DOCUMENTO, encabezado y pie con la fila de revisión), con datos inventados.
const NS = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `
  + `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" `
  + `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`;
const p = (t, { estilo = "", jc = "", b = false } = {}) => `<w:p><w:pPr>${estilo ? `<w:pStyle w:val="${estilo}"/>` : ""}${jc ? `<w:jc w:val="${jc}"/>` : ""}</w:pPr>`
  + (t ? `<w:r>${b ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t xml:space="preserve">${t}</w:t></w:r>` : "") + `</w:p>`;
// Partido en varias corridas a propósito, como lo deja Word.
const pPartido = (trozos, jc = "center") => `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr>${trozos.map((t) => `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`).join("")}</w:p>`;
const celda = (t) => `<w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p></w:tc>`;
const fila = (cs) => `<w:tr>${cs.map(celda).join("")}</w:tr>`;
const tabla = (filas) => `<w:tbl><w:tblPr><w:tblW w:w="9800" w:type="dxa"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((k) => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join("")}</w:tblBorders></w:tblPr>`
  + `<w:tblGrid>${filas[0].map(() => `<w:gridCol w:w="1400"/>`).join("")}</w:tblGrid>${filas.map(fila).join("")}</w:tbl>`;
const campo = (instr, entradas, estilo) => entradas.map((e, i) => `<w:p><w:pPr><w:pStyle w:val="${estilo}"/></w:pPr>`
  + (i === 0 ? `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">${instr}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>` : "")
  + `<w:r><w:t xml:space="preserve">${e}</w:t></w:r>${i === entradas.length - 1 ? `<w:r><w:fldChar w:fldCharType="end"/></w:r>` : ""}</w:p>`).join("");
const pie = (n, t) => `<w:p><w:pPr><w:pStyle w:val="Descripcion"/><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">Ilustración </w:t></w:r>`
  + `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SEQ Ilustración \\* ARABIC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`
  + `<w:r><w:t>${n}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> ${t}</w:t></w:r></w:p>`;
const REV = ["Fecha", "Emitido para", "Prep. por", "Rev. por", "Apro. por", "Nº Documento", "Rev."];

export const documento = () => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>`
  + pPartido(["INFORME MENSUAL"]) + pPartido(["SERVICIO DE MANTENCIÓN SISTEMAS DE CONTROL SIEMENS"]) + pPartido(["PLANTA NORTE (DEMO)"]) + p("")
  + pPartido(["Periodo ", "MAR", "ZO 2025"]) + pPartido(["CNT-DEMO-001"]) + pPartido(["Numero Documento: ", "100_INFMAN_0", "03", " REV.1"])
  + p("Firma cliente Minera Demo: ________________") + p("NUMERO DOCUMENTO ANTERIOR:", { b: true }) + p("100_INFMAN_002 REV.1")
  + tabla([[...REV, "Observaciones"], ["28/03/2025", "Revisión", "A.B", "C.D", "E.F", "100_INFMAN_003", "1", "Entrega Cliente"],
    ["27/03/2025", "Revisión", "A.B", "C.D", "E.F", "100_INFMAN_003", "A", "Revisión Interna"]])
  + p("Contenido", { estilo: "TOCHeading" })
  + campo(' TOC \\o "1-3" \\h \\z \\u ', ["1 Introducción", "2 Actividades realizadas", "2.1 Actividad de ejemplo"], "TDC1")
  + p("Tabla de Ilustraciones")
  + campo(' TOC \\h \\z \\c "Ilustración" ', ["Ilustración 1 Foto de ejemplo"], "TablaIlustraciones")
  + p("Introducción", { estilo: "Titulo1" })
  + p("Absolute Control da a conocer las actividades realizadas durante el mes de MARZO del año 2025. Se contemplan las siguientes áreas:", { jc: "both" })
  + p("Planta Norte Chancado", { jc: "both" }) + p("Planta Norte Filtros.", { jc: "both" })
  + p("Anexado también se exponen oportunidades de mejora.", { jc: "both" })
  + p("Actividades realizadas", { estilo: "Titulo1" })
  + p("Actividad de ejemplo", { estilo: "Titulo2" }) + p("Texto del mes anterior que se reemplaza.", { jc: "both" }) + pie(1, "Foto de ejemplo")
  + p("FIN DOCUMENTO", { jc: "center" })
  + `<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="12240" w:h="15840"/>`
  + `<w:pgMar w:top="1620" w:right="1080" w:bottom="1440" w:left="1080" w:header="426" w:footer="680" w:gutter="0"/></w:sectPr></w:body></w:document>`;

const estilo = (id, nombre, extra = "") => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${nombre}"/><w:basedOn w:val="Normal"/>${extra}</w:style>`;
export const estilos = () => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}>`
  + `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="20"/><w:lang w:val="es-CL"/></w:rPr></w:rPrDefault>`
  + `<w:pPrDefault><w:pPr><w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults>`
  + `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>`
  + estilo("Titulo1", "heading 1", `<w:pPr><w:keepNext/><w:spacing w:before="360" w:after="240"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr>`)
  + estilo("Titulo2", "heading 2", `<w:pPr><w:keepNext/><w:spacing w:before="160" w:after="200"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/></w:rPr>`)
  + estilo("Descripcion", "caption", `<w:rPr><w:i/><w:color w:val="0E2841"/><w:sz w:val="18"/></w:rPr>`)
  + estilo("TDC1", "toc 1") + estilo("TDC2", "toc 2", `<w:pPr><w:ind w:left="220"/></w:pPr>`) + estilo("TablaIlustraciones", "table of figures")
  + estilo("TOCHeading", "TOC Heading", `<w:rPr><w:color w:val="0F4C81"/><w:sz w:val="28"/></w:rPr>`) + `</w:styles>`;

const encabezado = () => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${NS}>`
  + pPartido(["INFORME MENSUAL SISTEMAS DE CONTROL SIEMENS · PLANTA NORTE (DEMO)"]) + pPartido(["100", "_", "INFMAN_0", "03", " REV.1"]) + `</w:hdr>`;
export const piePagina = () => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${NS}>`
  + tabla([REV, ["28/03/2025", "Revisión", "A.B", "C.D", "E.F", "100_INFMAN_003", "1"]]) + `</w:ftr>`;

// Devuelve el .docx (Uint8Array en node, Blob en el navegador). JSZip: la clase.
export async function plantillaDemo(JSZip, tipo = typeof Blob !== "undefined" && typeof window !== "undefined" ? "blob" : "uint8array") {
  const z = new JSZip();
  z.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`
    + `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>`
    + `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`
    + `<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`
    + `<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`);
  z.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  z.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rIdS" Type="${R}/styles" Target="styles.xml"/><Relationship Id="rIdT" Type="${R}/settings" Target="settings.xml"/>`
    + `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdF" Type="${R}/footer" Target="footer1.xml"/></Relationships>`);
  z.file("word/document.xml", documento());
  z.file("word/styles.xml", estilos());
  z.file("word/settings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}><w:defaultTabStop w:val="708"/><w:compat/></w:settings>`);
  z.file("word/header1.xml", encabezado());
  z.file("word/footer1.xml", piePagina());
  return z.generateAsync({ type: tipo, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
}
