// Lee una boleta o factura en el navegador (no hay servidor): XML del SII, PDF con texto o foto/escaneo con OCR.
// Las librerías se cargan sólo al usarlas, de jsDelivr con versión fija:
//   - pdf.js 4.10.38 (la misma del visor PDF) para el texto de los PDF y para pasar a imagen los escaneados.
//   - Tesseract.js 5.1.1 con el idioma español para las fotos (la primera vez baja unos 10 MB; luego queda en caché).
import { leerXmlDte, esXmlDte, leerTextoDocumento } from "./lector.js?v=1";

const PDFJS = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs";
const PDFJS_WORKER = "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs";
const TESSERACT = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";

let pdfjsP = null;
function pdfjs() {
  if (!pdfjsP) pdfjsP = import(PDFJS).then((m) => { m.GlobalWorkerOptions.workerSrc = PDFJS_WORKER; return m; }).catch((e) => { pdfjsP = null; throw e; });
  return pdfjsP;
}
let tessP = null;
function tesseract() {
  if (window.Tesseract) return Promise.resolve(window.Tesseract);
  if (!tessP) tessP = new Promise((ok, mal) => {
    const s = document.createElement("script");
    s.src = TESSERACT; s.async = true; s.crossOrigin = "anonymous";
    s.onload = () => ok(window.Tesseract);
    s.onerror = () => { tessP = null; mal(new Error("No se pudo cargar el lector de fotos (¿sin conexión?).")); };
    document.head.appendChild(s);
  });
  return tessP;
}

export const tipoArchivo = (file) => {
  const n = (file?.name || "").toLowerCase(), t = file?.type || "";
  if (/\.xml$/.test(n) || /xml/.test(t)) return "xml";
  if (/\.pdf$/.test(n) || t === "application/pdf") return "pdf";
  if (/^image\//.test(t) || /\.(jpe?g|png|webp|heic|heif|bmp|gif|tiff?)$/.test(n)) return "imagen";
  return "";
};

// Texto de un PDF con líneas reconstruidas por posición (pdf.js entrega trozos sueltos).
async function textoPdf(pdf, maxPaginas = 3) {
  const out = [];
  for (let p = 1; p <= Math.min(pdf.numPages, maxPaginas); p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const trozos = tc.items.filter((it) => it.str && it.str.trim()).map((it) => ({ s: it.str, x: it.transform[4], y: it.transform[5], w: it.width || 0, h: Math.abs(it.transform[3]) || 8 }));
    trozos.sort((a, b) => b.y - a.y || a.x - b.x);
    const lineas = [];
    for (const t of trozos) {
      const l = lineas.find((x) => Math.abs(x.y - t.y) <= Math.max(2, Math.min(x.h, t.h) * 0.45));
      if (l) l.t.push(t); else lineas.push({ y: t.y, h: t.h, t: [t] });
    }
    lineas.sort((a, b) => b.y - a.y);
    for (const l of lineas) {
      l.t.sort((a, b) => a.x - b.x);
      let s = "", fin = null;
      for (const t of l.t) {
        // Separación grande entre trozos = otra columna: se marca con 3 espacios.
        if (fin !== null) s += t.x - fin > t.h * 1.2 ? "   " : t.x - fin > t.h * 0.15 ? " " : "";
        s += t.s; fin = t.x + t.w;
      }
      out.push(s.trim());
    }
  }
  return out.join("\n");
}

// Imagen lista para el OCR: girada según la foto, a un tamaño razonable y en grises.
async function prepararImagen(fuente) {
  let bmp;
  try { bmp = await createImageBitmap(fuente, { imageOrientation: "from-image" }); }
  catch {
    bmp = await new Promise((ok, mal) => { const img = new Image(); img.onload = () => ok(img); img.onerror = () => mal(new Error("No pude abrir la imagen (prueba con JPG o PNG).")); img.src = URL.createObjectURL(fuente); });
  }
  const w0 = bmp.width, h0 = bmp.height, largo = Math.max(w0, h0);
  const esc = largo > 2600 ? 2600 / largo : largo < 1400 ? 1400 / largo : 1;
  const c = document.createElement("canvas");
  c.width = Math.round(w0 * esc); c.height = Math.round(h0 * esc);
  const ctx = c.getContext("2d", { willReadFrequently: true });
  ctx.drawImage(bmp, 0, 0, c.width, c.height);
  const d = ctx.getImageData(0, 0, c.width, c.height), px = d.data;
  for (let i = 0; i < px.length; i += 4) { const g = 0.299 * px[i] + 0.587 * px[i + 1] + 0.114 * px[i + 2]; px[i] = px[i + 1] = px[i + 2] = g; }
  ctx.putImageData(d, 0, 0);
  return c;
}

async function ocr(imagenes, progreso) {
  progreso("Cargando el lector de fotos…");
  const T = await tesseract();
  const worker = await T.createWorker("spa", 1, {
    logger: (m) => { if (m.status === "recognizing text") progreso(`Leyendo el texto… ${Math.round((m.progress || 0) * 100)} %`); else if (/loading|initializ/.test(m.status || "")) progreso("Preparando el lector de fotos…"); },
  });
  try {
    await worker.setParameters({ preserve_interword_spaces: "1" });
    const textos = [];
    for (const img of imagenes) { const r = await worker.recognize(img); textos.push(r.data.text || ""); }
    return textos.join("\n");
  } finally { await worker.terminate().catch(() => {}); }
}

// Lee un archivo y devuelve lo encontrado (ver lector.js) más { fuente: "xml" | "pdf" | "ocr", texto }.
export async function leerArchivo(file, { rutPropio = "", progreso = () => {} } = {}) {
  const tipo = tipoArchivo(file);
  if (tipo === "xml") {
    progreso("Leyendo el XML…");
    const buf = await file.arrayBuffer();
    let txt = new TextDecoder("utf-8").decode(buf);
    if (/encoding=["']ISO-8859-1|encoding=["']latin1|encoding=["']windows-1252/i.test(txt.slice(0, 200))) txt = new TextDecoder("windows-1252").decode(buf);
    if (!esXmlDte(txt)) throw new Error("El XML no parece una factura o boleta electrónica del SII.");
    return { ...leerXmlDte(txt), fuente: "xml" };
  }
  if (tipo === "pdf") {
    progreso("Leyendo el PDF…");
    const lib = await pdfjs();
    const pdf = await lib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
    const texto = await textoPdf(pdf);
    if ((texto.match(/[a-z0-9]/gi) || []).length >= 40) return { ...leerTextoDocumento(texto, { rutPropio }), fuente: "pdf", texto };
    // PDF escaneado (sólo imagen): se pasan las primeras páginas a imagen y se leen con OCR.
    const imgs = [];
    for (let p = 1; p <= Math.min(pdf.numPages, 2); p++) {
      const page = await pdf.getPage(p);
      const vp = page.getViewport({ scale: 1 });
      const vp2 = page.getViewport({ scale: Math.min(3, 2200 / Math.max(vp.width, vp.height)) });
      const c = document.createElement("canvas"); c.width = Math.round(vp2.width); c.height = Math.round(vp2.height);
      await page.render({ canvasContext: c.getContext("2d"), viewport: vp2 }).promise;
      imgs.push(c);
    }
    const t2 = await ocr(imgs, progreso);
    return { ...leerTextoDocumento(t2, { rutPropio }), fuente: "ocr", texto: t2 };
  }
  if (tipo === "imagen") {
    progreso("Preparando la foto…");
    const img = await prepararImagen(file);
    const texto = await ocr([img], progreso);
    return { ...leerTextoDocumento(texto, { rutPropio }), fuente: "ocr", texto };
  }
  throw new Error("Sólo se leen PDF, fotos (JPG, PNG) o el XML de la factura electrónica.");
}
