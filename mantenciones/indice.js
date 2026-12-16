// Temas de un informe mensual leídos de su índice ("Contenido"), para mostrarlos en el mes de la bitácora.
//
//   Contenido
//   1  Introducción ............................ 3
//   2  Actividades realizadas .................. 3
//      2.1  Instalación de herramientas OPC UA Server en PC ...... 3
//      2.2  Servicio OpcUaServerWinCCPro ......................... 4
//   Tabla de Ilustraciones
//
// Se quedan los títulos de las actividades (los subtítulos, o los títulos sin subtítulos), sin los genéricos
// (introducción, actividades realizadas, conclusiones…). Si el PDF no trae índice, no hay temas: se escriben a mano.
//
// Parte pura (node --test mantenciones/tests/*.mjs): lineasDeItems, temasDeLineas.
// Navegador: leerPdf(blob) → { temas, texto } y temasDePdf(blob), con PDF.js (la misma versión que el visor PDF).

const PDFJS = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs";
const PDFJS_WORKER = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs";
const PAGINAS = 4; // el índice está al comienzo

// Ítems de texto de PDF.js ({ str, transform: [.., .., .., .., x, y] }) → líneas de texto, de arriba hacia abajo.
export function lineasDeItems(items) {
  const filas = [];
  for (const it of items || []) {
    if (!it.str) continue;
    const x = it.transform[4], y = it.transform[5];
    let f = filas.find((r) => Math.abs(r.y - y) <= 2.5);
    if (!f) { f = { y, partes: [] }; filas.push(f); }
    f.partes.push({ x, s: it.str });
  }
  return filas.sort((a, b) => b.y - a.y)
    .map((f) => f.partes.sort((a, b) => a.x - b.x).map((p) => p.s).join(" ").replace(/\s+/g, " ").trim()).filter(Boolean);
}

// Quita las líneas que se repiten en más de la mitad de las páginas (encabezado y pie: título del informe, planta,
// cuadro de revisión), para que no cuenten al sugerir palabras clave.
export function sinEncabezados(porPagina) {
  if (porPagina.length < 3) return porPagina;
  const veces = new Map();
  for (const p of porPagina) for (const l of new Set(p)) veces.set(l, (veces.get(l) || 0) + 1);
  return porPagina.map((p) => p.filter((l) => veces.get(l) <= porPagina.length / 2));
}

const norm = (s) => String(s || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").trim();
const GENERICOS = /^(introduccion|actividades( realizadas)?|trabajos realizados|conclusion(es)?|recomendaciones|observaciones|anexos?|objetivos?|alcances?|resumen|indice|contenido|referencias|glosario)$/;
// "2.1 Instalación de herramientas OPC UA Server en PC ........ 3" → { num: "2.1", titulo }
const ENTRADA = /^(\d+(?:\s?\.\s?\d+)*)\.?\s+(.+?)\s*(?:\.\s?){3,}\s*\.?\s*(\d+)$/;
const ENTRADA_SIN_PUNTOS = /^(\d+(?:\.\d+)*)\.?\s+(.+?)\s+(\d{1,3})$/;

// Líneas de las primeras páginas → títulos de los temas tratados.
export function temasDeLineas(lineas) {
  const i0 = lineas.findIndex((l) => /^(contenido|indice|tabla de contenidos?)$/.test(norm(l)));
  if (i0 < 0) return [];
  const entradas = [];
  for (const l of lineas.slice(i0 + 1)) {
    const n = norm(l);
    if (/^(tabla de ilustraciones|indice de (figuras|ilustraciones|tablas)|lista de (figuras|tablas))/.test(n) || /^ilustracion \d/.test(n)) break;
    const m = ENTRADA.exec(l) || ENTRADA_SIN_PUNTOS.exec(l);
    if (!m) continue;
    const num = m[1].replace(/\s/g, ""), titulo = m[2].replace(/\s+/g, " ").replace(/[.\s]+$/, "").trim();
    if (titulo) entradas.push({ num, nivel: num.split(".").length, titulo });
  }
  // Un título con subtítulos se reemplaza por ellos; los genéricos se quitan.
  const conHijos = new Set(entradas.filter((e) => e.nivel > 1).map((e) => e.num.split(".").slice(0, -1).join(".")));
  return [...new Set(entradas.filter((e) => !conHijos.has(e.num) && !GENERICOS.test(norm(e.titulo))).map((e) => e.titulo))];
}

let pdfjsP = null;
async function pdfjs() {
  pdfjsP ||= import(PDFJS).then((m) => { m.GlobalWorkerOptions.workerSrc = PDFJS_WORKER; return m; });
  return pdfjsP;
}
// Blob o File de un PDF → { temas, texto } (temas: títulos del índice; texto: todas las páginas, hasta 60, para
// sugerir palabras clave). Si no se pudo leer: { temas: [], texto: "" }.
export async function leerPdf(blob, { paginas = 60 } = {}) {
  try {
    const lib = await pdfjs();
    const doc = await lib.getDocument({ data: new Uint8Array(await blob.arrayBuffer()) }).promise;
    const porPagina = [];
    for (let i = 1; i <= Math.min(paginas, doc.numPages); i++) porPagina.push(lineasDeItems((await (await doc.getPage(i)).getTextContent()).items));
    doc.destroy?.();
    return { temas: temasDeLineas(porPagina.slice(0, PAGINAS).flat()), texto: sinEncabezados(porPagina).map((l) => l.join("\n")).join("\n\n") };
  } catch (e) {
    console.warn("No se pudo leer el PDF", e);
    return { temas: [], texto: "" };
  }
}
export async function temasDePdf(blob) { return (await leerPdf(blob, { paginas: PAGINAS })).temas; }
