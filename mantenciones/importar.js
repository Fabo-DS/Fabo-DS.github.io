// Importa la bitácora técnica en Excel (una hoja por año) a la lista BitacoraMantencion.
//
// Formato de la planilla (Bitácora técnica de mantención):
//   Encabezado: "Número de contrato :" | "Administrador de Contrato :" | "Nombre de servicio :" y la planta.
//   Fila de títulos con "Fecha", "Palabras claves", "Número de Informe" y, a la derecha, "Area" y "Descripción" de
//   "Trabajos realizados". Debajo, un bloque de filas por mes (la fecha se repite en cada fila del bloque):
//     - Palabras claves: una por fila.
//     - Número de informe: en la primera fila del mes.
//     - Trabajos: cada uno empieza en la fila con su número ("1.-", "2-") y su área; su descripción sigue en las
//       filas de abajo hasta el próximo número.
//     - Cualquier https://… del mes se guarda como enlace de interés.
//   Las columnas de "Pre planificación" (sólo numeración) no se importan. Hojas sin esa fila de títulos se ignoran.
//
// Parte pura (node --test mantenciones/tests/*.mjs): leerHojas, bitacoraDeHoja, bitacoraDeLibro, prepararImportacion.
import { textosCompartidos, celdasDeHoja } from "../finanzas/importar.js";
import { periodoValido, claveInforme } from "./datos.js";

// ---------- lectura del .xlsx (todas las hojas) ----------
const ent = (s) => String(s).replace(/&(lt|gt|amp|quot|apos);/g, (m, e) => ({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" }[e]));
export async function leerHojas(bytes, JSZip) {
  const zip = await JSZip.loadAsync(bytes);
  const leer = async (p) => (zip.file(p) ? zip.file(p).async("string") : "");
  const wb = await leer("xl/workbook.xml");
  if (!wb) throw new Error("El archivo no es un libro de Excel (.xlsx).");
  const rels = await leer("xl/_rels/workbook.xml.rels");
  const destino = Object.fromEntries([...rels.matchAll(/<Relationship\s[^>]*>/g)].map((m) => [(/Id="([^"]+)"/.exec(m[0]) || [])[1], (/Target="([^"]+)"/.exec(m[0]) || [])[1]]));
  const compartidos = textosCompartidos(await leer("xl/sharedStrings.xml"));
  const out = [];
  for (const m of wb.matchAll(/<sheet\s[^>]*>/g)) {
    const nombre = ent((/name="([^"]*)"/.exec(m[0]) || [])[1] || "").trim(), rid = (/r:id="([^"]+)"/.exec(m[0]) || [])[1];
    const ruta = String(destino[rid] || "").replace(/^\/?xl\//, "").replace(/^\//, "");
    if (!ruta) continue;
    const xml = await leer(`xl/${ruta}`);
    // Los hipervínculos de celda (relaciones de la hoja) también traen enlaces de interés.
    const relsHoja = await leer(`xl/${ruta.replace(/([^/]+)$/, "_rels/$1.rels")}`);
    const urls = Object.fromEntries([...relsHoja.matchAll(/<Relationship\s[^>]*>/g)].filter((r) => /TargetMode="External"/.test(r[0]))
      .map((r) => [(/Id="([^"]+)"/.exec(r[0]) || [])[1], ent((/Target="([^"]+)"/.exec(r[0]) || [])[1] || "")]));
    const filas = celdasDeHoja(xml, compartidos);
    for (const h of xml.matchAll(/<hyperlink\s[^>]*>/g)) {
      const ref = /ref="([A-Z]+)(\d+)/.exec(h[0]), id = (/r:id="([^"]+)"/.exec(h[0]) || [])[1];
      if (ref && urls[id]) (filas[Number(ref[2])] ||= {}).__enlaces = [...((filas[Number(ref[2])] || {}).__enlaces || []), urls[id]];
    }
    out.push({ nombre, filas });
  }
  return out;
}

// ---------- interpretación ----------
const norm = (s) => String(s ?? "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/\s+/g, " ").trim();
const limpio = (s) => String(s ?? "").replace(/\s+/g, " ").trim();
// Fecha de Excel (número de serie, "2025-01-01", "01-01-2025" o "01/2025") → "2025-01".
export function periodoDe(v) {
  if (typeof v === "number" && v > 20000 && v < 80000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}`;
  }
  const s = String(v ?? "").trim();
  let m = /^(\d{4})-(\d{1,2})/.exec(s); if (m) return `${m[1]}-${m[2].padStart(2, "0")}`;
  m = /^(?:\d{1,2}[-/.])?(\d{1,2})[-/.](\d{4})/.exec(s); if (m) return `${m[2]}-${m[1].padStart(2, "0")}`;
  return "";
}
const esNumeracion = (v) => /^\d+\s*[.-]+\s*-?$/.test(String(v ?? "").trim());
const URL_RE = /https?:\/\/[^\s"'<>]+/gi;

// Filas de una hoja ({ [fila]: { [col]: valor } }) → { encabezado: { contrato, cliente, servicio, planta }, registros }
// o null si la hoja no es de bitácora.
export function bitacoraDeHoja(filas) {
  const nums = Object.keys(filas).map(Number).sort((a, b) => a - b);
  const encabezado = { contrato: "", cliente: "", servicio: "", planta: "" };
  let cab = null, col = null;
  const valorDerecha = (f, c) => Object.entries(f).filter(([k]) => Number(k) > c && k !== "__enlaces").sort((a, b) => a[0] - b[0]).map(([, v]) => v)[0];
  for (const n of nums) {
    const f = filas[n];
    for (const [c, v] of Object.entries(f)) {
      if (c === "__enlaces") continue;
      const k = norm(v);
      if (/^numero de contrato/.test(k)) encabezado.contrato ||= limpio(valorDerecha(f, Number(c)));
      else if (/^administrador de contrato/.test(k)) encabezado.cliente ||= limpio(valorDerecha(f, Number(c)));
      else if (/^nombre de servicio/.test(k)) encabezado.servicio ||= limpio(valorDerecha(f, Number(c)));
      else if (/^planta\b/.test(k)) encabezado.planta ||= limpio(v);
    }
    const m = {};
    for (const [c, v] of Object.entries(f)) {
      if (c === "__enlaces") continue;
      const k = norm(v), i = Number(c);
      if (k === "fecha") m.fecha ??= i;
      else if (/^palabras? clave/.test(k)) m.palabras ??= i;
      else if (/^(numero|n) de informe|^informe$/.test(k)) m.informe ??= i;
      else if (/^link|^enlace/.test(k)) m.enlace ??= i;
      else if (/^area$/.test(k)) (m.areas ||= []).push(i);
      else if (/^descripc/.test(k)) (m.descs ||= []).push(i);
    }
    if (m.fecha != null && m.palabras != null && m.informe != null) { cab = n; col = m; break; }
  }
  if (cab == null) return null;
  // "Trabajos realizados" es el último par Área / Descripción (el primero es la pre planificación).
  const area = (col.areas || []).filter((c) => c > col.informe).pop() ?? null;
  const numCol = (col.descs || []).filter((c) => area == null || c > area)[0] ?? (area != null ? area + 1 : null);
  const meses = new Map();
  let actual = null;
  for (const n of nums) {
    if (n <= cab) continue;
    const f = filas[n], periodo = periodoDe(f[col.fecha]);
    if (!periodoValido(periodo)) continue;
    let r = meses.get(periodo);
    if (!r) { r = { periodo, informe: "", palabras: [], trabajos: [], enlaces: [] }; meses.set(periodo, r); actual = null; }
    const pal = limpio(f[col.palabras]);
    if (pal && !r.palabras.includes(pal)) r.palabras.push(pal);
    const inf = limpio(f[col.informe]);
    if (inf && !r.informe) r.informe = inf;
    // Trabajos: columnas desde el área hasta antes de la de enlaces.
    const desde = area ?? numCol, hasta = col.enlace ?? Infinity;
    const celdas = Object.entries(f).filter(([c]) => c !== "__enlaces" && Number(c) >= desde && Number(c) < hasta).sort((a, b) => a[0] - b[0]);
    const ar = area != null ? limpio(f[area]) : "";
    const marca = numCol != null && esNumeracion(f[numCol]);
    const texto = celdas.filter(([c]) => Number(c) !== area && !(Number(c) === numCol && marca)).map(([, v]) => limpio(v)).filter(Boolean).join(" ");
    if (marca || (ar && texto)) { actual = { area: ar, descripcion: texto }; r.trabajos.push(actual); }
    else if (texto) {
      if (actual && actual === r.trabajos[r.trabajos.length - 1]) actual.descripcion = limpio(`${actual.descripcion} ${texto}`);
      else { actual = { area: ar, descripcion: texto }; r.trabajos.push(actual); }
    }
    else if (ar && actual) actual.area ||= ar;
    const enl = [...(f.__enlaces || []), ...Object.values(f).flatMap((v) => (typeof v === "string" ? v.match(URL_RE) || [] : []))];
    // Sólo direcciones completas: los enlaces relativos de la planilla (a otra biblioteca de SharePoint) no abren desde aquí.
    for (const u of enl) if (/^https?:\/\//i.test(u) && !r.enlaces.includes(u)) r.enlaces.push(u);
  }
  const registros = [...meses.values()].map((r) => ({ ...r, trabajos: r.trabajos.filter((t) => t.descripcion) }))
    .filter((r) => r.informe || r.palabras.length || r.trabajos.length);
  return { encabezado, registros };
}

// Todas las hojas del libro → { encabezado, registros, hojas: [nombres usados] }. Si un mes aparece en dos hojas,
// vale la primera.
export function bitacoraDeLibro(hojas) {
  const out = { encabezado: { contrato: "", cliente: "", servicio: "", planta: "" }, registros: [], hojas: [] };
  for (const h of hojas) {
    const b = bitacoraDeHoja(h.filas);
    if (!b || !b.registros.length) continue;
    out.hojas.push(h.nombre);
    for (const [k, v] of Object.entries(b.encabezado)) out.encabezado[k] ||= v;
    for (const r of b.registros) if (!out.registros.some((x) => x.periodo === r.periodo)) out.registros.push(r);
  }
  out.registros.sort((a, b) => a.periodo.localeCompare(b.periodo));
  return out;
}

// Qué pasa con cada mes al importar en un contrato: nuevo, se actualiza (ya existe ese mes: se reemplazan palabras,
// trabajos y N° de informe, se conserva el PDF) o igual (sin cambios).
//   → { nuevos: [registro], actualizar: [registro con id], iguales: [registro] }
const firma = (r) => JSON.stringify([r.informe || "", r.palabras || [], (r.trabajos || []).map((t) => [t.area, t.descripcion]), r.enlaces || []]);
export function prepararImportacion(leidos, existentes, contrato) {
  const out = { nuevos: [], actualizar: [], iguales: [] };
  for (const r of leidos) {
    const ya = existentes.find((x) => x.contrato === contrato.codigo && x.periodo === r.periodo);
    const nuevo = { ...r, contrato: contrato.codigo, sitio: contrato.sitio };
    if (!ya) out.nuevos.push({ ...nuevo, archivo: null });
    else if (firma(ya) === firma(nuevo)) out.iguales.push(ya);
    else out.actualizar.push({ ...ya, informe: nuevo.informe || ya.informe, palabras: nuevo.palabras, trabajos: nuevo.trabajos,
      enlaces: [...new Set([...(ya.enlaces || []), ...nuevo.enlaces])] });
  }
  // Un N° de informe repetido dentro del contrato (dos meses con el mismo) no se puede guardar: se avisa en la vista.
  const vistos = new Map();
  for (const r of [...existentes.filter((x) => x.contrato === contrato.codigo && !out.actualizar.some((a) => a.id === x.id)), ...out.nuevos, ...out.actualizar]) {
    if (!r.informe) continue;
    const k = claveInforme(r.informe);
    if (vistos.has(k) && vistos.get(k) !== r.periodo) r.informeRepetido = vistos.get(k);
    else vistos.set(k, r.periodo);
  }
  return out;
}
