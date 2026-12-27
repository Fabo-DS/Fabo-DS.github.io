// Botón "Agregar" del explorador: archivos nuevos de Office en blanco y fotos con marca de agua.
//
//   blankDocx() / blankXlsx()        File de Word / Excel vacío y válido (ZIP sin comprimir, sin librerías).
//   initialsOf("Fabián Díaz")         "FD" (sin tildes, para el nombre del archivo).
//   photoName(fecha, "FD")            "FOTO_2026-11-30_20-49-05_FD.jpg"
//   snipName(fecha, "FD", "TO")       "RECORTE_2026-12-26_23-40-05_FD_TO.png" (recorte de pantalla: persona y proyecto)
//   stampPhoto(file, { fecha, iniciales, proyecto })  File JPEG con la marca de agua "Absolute Control" y la fecha.
//
// Todo es lógica del navegador; blankDocx/blankXlsx/initialsOf/photoName también corren en Node (pruebas).

// ---------- ZIP mínimo (método "store") ----------
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
export function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

// entries: [[ruta, texto | Uint8Array]] → Uint8Array con el .zip
export function zipStore(entries, date = new Date()) {
  const enc = new TextEncoder();
  const dosTime = (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1);
  const dosDate = ((Math.max(date.getFullYear(), 1980) - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate();
  const locals = [], centrals = [];
  let offset = 0;
  for (const [path, text] of entries) {
    const name = enc.encode(path), data = typeof text === "string" ? enc.encode(text) : text, crc = crc32(data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
    lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true);
    lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
    locals.push(new Uint8Array(lh.buffer), name, data);
    const ch = new DataView(new ArrayBuffer(46));
    ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true);
    ch.setUint16(10, 0, true); ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true);
    ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true);
    ch.setUint32(42, offset, true);
    centrals.push(new Uint8Array(ch.buffer), name);
    offset += 30 + name.length + data.length;
  }
  const cdSize = centrals.reduce((s, a) => s + a.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
  end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
  const parts = [...locals, ...centrals, new Uint8Array(end.buffer)];
  const out = new Uint8Array(parts.reduce((s, a) => s + a.length, 0));
  let p = 0; for (const a of parts) { out.set(a, p); p += a.length; }
  return out;
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006";
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export function blankDocxBytes() {
  return zipStore([
    ["[Content_Types].xml", `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
    ["_rels/.rels", `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ["word/document.xml", `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1417" w:right="1701" w:bottom="1417" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`],
  ]);
}

export function blankXlsxBytes() {
  return zipStore([
    ["[Content_Types].xml", `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`],
    ["_rels/.rels", `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ["xl/workbook.xml", `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="Hoja1" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ["xl/_rels/workbook.xml.rels", `${XML}<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`],
    ["xl/worksheets/sheet1.xml", `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`],
    ["xl/styles.xml", `${XML}<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
  ]);
}

export const blankDocx = (name = "Documento nuevo.docx") => new File([blankDocxBytes()], name, { type: DOCX_MIME });
export const blankXlsx = (name = "Libro nuevo.xlsx") => new File([blankXlsxBytes()], name, { type: XLSX_MIME });

// ---------- fotos ----------
const strip = (s) => String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "");
// Iniciales de quien saca la foto: primera letra del nombre y del primer apellido (o del correo).
export function initialsOf(name, email = "") {
  const words = strip(name).split(/\s+/).filter((w) => /^[A-Za-z]/.test(w));
  let ini = words.length >= 2 ? words[0][0] + words[1][0] : words[0]?.slice(0, 2) || "";
  if (!ini) {
    const user = strip(email).split("@")[0].split(/[._-]+/).filter(Boolean);
    ini = user.length >= 2 ? user[0][0] + user[1][0] : (user[0] || "").slice(0, 2);
  }
  return (ini || "XX").toUpperCase().replace(/[^A-Z]/g, "X");
}
const pad = (n) => String(n).padStart(2, "0");
export const stampDate = (d) => `${pad(d.getDate())}-${pad(d.getMonth() + 1)}-${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
const nameDate = (d) =>
  `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}_${pad(d.getHours())}-${pad(d.getMinutes())}-${pad(d.getSeconds())}`;
export const photoName = (d, ini) => `FOTO_${nameDate(d)}_${ini}.jpg`;
// proyecto: iniciales del proyecto; vacío en "Toda la biblioteca" (no hay proyecto).
export const snipName = (d, ini, proyecto = "") =>
  `RECORTE_${[nameDate(d), ini, strip(proyecto).toUpperCase().replace(/[^A-Z0-9-]/g, "")].filter(Boolean).join("_")}.png`;

const MAX_SIDE = 4096;
async function loadImage(file) {
  // createImageBitmap respeta la orientación EXIF (foto vertical del celular).
  if (globalThis.createImageBitmap) {
    try { return await createImageBitmap(file, { imageOrientation: "from-image" }); } catch { /* HEIC u otro: se intenta con <img> */ }
  }
  const url = URL.createObjectURL(file);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    return img;
  } finally { setTimeout(() => URL.revokeObjectURL(url), 1000); }
}

// Isotipo de la empresa (/config/logo.svg) como imagen para el canvas. Se le pone ancho y alto al SVG
// porque algunos navegadores no dibujan en canvas un SVG que solo trae viewBox. Si no carga (sin
// conexión y sin caché), la foto sale igual, solo con el texto.
let logoPromise = null;
function loadLogo() {
  if (!logoPromise) {
    logoPromise = (async () => {
      const src = globalThis.ABSOLUTE_MARCA?.logo || "/config/logo.svg";
      const res = await fetch(src);
      if (!res.ok) throw new Error(`logo ${res.status}`);
      let svg = await res.text();
      if (!/<svg[^>]*\swidth=/.test(svg)) svg = svg.replace(/<svg\b/, '<svg width="512" height="512"');
      const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
      try {
        const img = new Image();
        img.src = url;
        await img.decode();
        return img;
      } finally { setTimeout(() => URL.revokeObjectURL(url), 1000); }
    })().catch(() => { logoPromise = null; return null; });
  }
  return logoPromise;
}

// Dibuja la foto con texto abajo a la izquierda: logo, "Absolute Control", fecha y hora, iniciales y proyecto.
export async function stampPhoto(file, { fecha = new Date(), iniciales = "XX", proyecto = "" } = {}) {
  const img = await loadImage(file);
  const w0 = img.width, h0 = img.height, k = Math.min(1, MAX_SIDE / Math.max(w0, h0));
  const w = Math.round(w0 * k), h = Math.round(h0 * k);
  const cv = document.createElement("canvas");
  cv.width = w; cv.height = h;
  const g = cv.getContext("2d");
  g.drawImage(img, 0, 0, w, h);
  img.close?.();
  const u = Math.max(14, Math.round(Math.min(w, h) * 0.035)); // tamaño de letra según la foto
  const pad = Math.round(u * 0.7), bandH = Math.round(u * 2.9);
  g.textBaseline = "alphabetic";
  g.shadowColor = "rgba(0,0,0,.85)"; g.shadowBlur = Math.round(u / 3); g.shadowOffsetX = g.shadowOffsetY = Math.max(1, Math.round(u / 12));
  // Logo a la izquierda del texto: cuadro blanco redondeado (como en la cabecera) del alto de las dos líneas.
  let x = pad;
  const logo = await loadLogo();
  if (logo) {
    const top = h - bandH + pad * 0.55, size = Math.round(h - pad * 0.55 - top);
    const r = Math.round(size * 0.18), m = Math.round(size * 0.1);
    g.fillStyle = "#fff";
    g.beginPath();
    if (g.roundRect) g.roundRect(pad, top, size, size, r); else g.rect(pad, top, size, size);
    g.fill();
    g.shadowColor = "transparent";
    g.drawImage(logo, pad + m, top + m, size - 2 * m, size - 2 * m);
    g.shadowColor = "rgba(0,0,0,.85)";
    x = pad + size + Math.round(u * 0.5);
  }
  g.fillStyle = "#fff";
  g.font = `700 ${u}px system-ui, -apple-system, "Segoe UI", Roboto, sans-serif`;
  g.fillText("Absolute Control", x, h - bandH + pad + u * 0.85);
  g.font = `500 ${Math.round(u * 0.78)}px system-ui, -apple-system, "Segoe UI", Roboto, sans-serif`;
  const sub = [stampDate(fecha), iniciales, proyecto].filter(Boolean).join("  ·  ");
  g.fillText(sub, x, h - pad * 0.8);
  const blob = await new Promise((res, rej) => cv.toBlob((b) => (b ? res(b) : rej(new Error("No se pudo procesar la foto"))), "image/jpeg", 0.9));
  return new File([blob], photoName(fecha, iniciales), { type: "image/jpeg", lastModified: fecha.getTime() });
}
