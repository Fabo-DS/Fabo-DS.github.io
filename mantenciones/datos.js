// Mantenciones para clientes (/mantenciones/): bitácora técnica e informes mensuales de los servicios de mantención
// de sistemas de control (pedido de Ignacio, 2026-12-15). Los clientes entran sólo a consultar.
//
// Datos en sitios de SharePoint propios (ver /config/mantenciones.js), nunca en Tovaku ni en Administración, porque
// entran invitados de fuera. Por cada sitio:
//   ContratosMantencion   un contrato por fila (código, cliente, servicio, planta)
//   BitacoraMantencion    un registro por contrato y mes: N° de informe, palabras clave, trabajos por área y el PDF
//   Biblioteca del sitio  "Informes de mantención/<contrato>/<informe>.pdf"
//
// Parte pura (node --test mantenciones/tests/*.mjs):
//   mantencionesConfig, permisosMantenciones, etiquetaPeriodo, validarContrato, validarRegistro, buscarRegistros,
//   areasDe, aniosDe, claveInforme, informeDeArchivo, siguienteInforme, registroPorInforme, contratoDeItem,
//   contratoACampos, registroDeItem, registroACampos.
// Parte SharePoint: MantencionesStore. Demo: MockMantencionesStore.

import { SpList, ROLES } from "../sharepoint/roles.js";
import { normNombre } from "../clientes/datos.js";

export { normNombre };
export const MANTENCIONES_DEFAULTS = {
  hostname: "abscontrolcl.sharepoint.com",
  sitios: ["/sites/Mantenciones"],
  listas: { contratos: "ContratosMantencion", bitacora: "BitacoraMantencion" },
  carpeta: "Informes de mantención",
};
export function mantencionesConfig() {
  const w = typeof window !== "undefined" ? window : {};
  const c = w.ABSOLUTE_MANTENCIONES || {};
  const sitios = (Array.isArray(c.sitios) ? c.sitios : c.sitio ? [c.sitio] : MANTENCIONES_DEFAULTS.sitios)
    .map((s) => String(s || "").trim()).filter(Boolean);
  return { hostname: c.hostname || MANTENCIONES_DEFAULTS.hostname, sitios, listas: { ...MANTENCIONES_DEFAULTS.listas, ...(c.listas || {}) },
    carpeta: c.carpeta || MANTENCIONES_DEFAULTS.carpeta };
}

// ---------- acceso ----------
// Lo que cada uno VE lo decide SharePoint: sólo aparecen los sitios que puede leer (el cliente, el de su contrato).
// Esto ordena los botones: el equipo de Absolute registrado en Gestión de usuarios (ingenieros, jefes y
// administradores) carga meses e informes; jefes y administradores eliminan; sólo un administrador crea las listas.
// Quien no está registrado (el cliente invitado) o es Visita, sólo consulta.
export function permisosMantenciones(me) {
  const r = me?.registered ? me.role : null;
  const editar = [ROLES.INGENIERO, ROLES.JEFE, ROLES.ADMIN].includes(r);
  return { ver: true, editar, eliminar: r === ROLES.JEFE || r === ROLES.ADMIN, crearListas: r === ROLES.ADMIN, interno: !!me?.registered };
}

// ---------- periodos ----------
export const MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
export const periodoValido = (p) => /^\d{4}-(0[1-9]|1[0-2])$/.test(String(p || ""));
export const etiquetaPeriodo = (p) => (periodoValido(p) ? `${MESES[Number(p.slice(5, 7)) - 1]} ${p.slice(0, 4)}` : String(p || ""));

// ---------- informes ----------
// "042401_INFMAN_021 REV.1" → "042401_INFMAN_021" (la revisión no cuenta para reconocer el informe).
export function claveInforme(s) {
  const m = /(\d+[_-][A-Z]+[_-]\d+)/i.exec(String(s || ""));
  return m ? m[1].toUpperCase().replace(/-/g, "_") : normNombre(s).replace(/\s*rev\.?\s*\w+$/, "").trim();
}
// Nombre de un PDF → N° de informe ("042401_INFMAN_021 REV.1.pdf" → "042401_INFMAN_021 REV.1"), o "" si no lo trae.
export function informeDeArchivo(nombre) {
  const m = /(\d+[_-][A-Z]+[_-]\d+)(?:[\s_-]*REV\.?\s*([0-9A-Z]+))?/i.exec(String(nombre || "").replace(/\.pdf$/i, ""));
  return m ? `${m[1].toUpperCase()}${m[2] ? ` REV.${m[2].toUpperCase()}` : ""}` : "";
}
// N° del informe que sigue al último del contrato (mismo prefijo, número + 1, misma revisión).
export function siguienteInforme(registros, contrato) {
  const ultimo = registros.filter((r) => r.contrato === contrato && r.informe).sort((a, b) => b.periodo.localeCompare(a.periodo))[0];
  const m = /^(.*[_-])(\d+)((?:\s*REV\.?\s*\w+)?)$/i.exec(String(ultimo?.informe || "").trim());
  return m ? `${m[1]}${String(Number(m[2]) + 1).padStart(m[2].length, "0")}${m[3]}` : "";
}
export const registroPorInforme = (registros, contrato, informe) => {
  const k = claveInforme(informe);
  return k ? registros.find((r) => r.contrato === contrato && r.informe && claveInforme(r.informe) === k) || null : null;
};
export const siguientePeriodo = (p) => {
  if (!periodoValido(p)) return "";
  const y = Number(p.slice(0, 4)), m = Number(p.slice(5, 7));
  return m === 12 ? `${y + 1}-01` : `${y}-${String(m + 1).padStart(2, "0")}`;
};

// ---------- contratos ----------
export const contratoVacio = () => ({ id: "", sitio: "", codigo: "", cliente: "", servicio: "", planta: "", notas: "", plantilla: null });
export function validarContrato(c, todos = []) {
  const codigo = String(c.codigo || "").trim().toUpperCase();
  if (!codigo) throw new Error("Falta el código del contrato (ej. CNT-123).");
  if (/[\\/:*?"<>|#%]/.test(codigo)) throw new Error("El código no puede llevar \\ / : * ? \" < > | # %.");
  if (todos.some((x) => x.id !== c.id && x.codigo === codigo)) throw new Error(`Ya existe el contrato ${codigo}.`);
  if (!String(c.cliente || "").trim()) throw new Error("Falta el cliente.");
  return { ...c, codigo, cliente: String(c.cliente).trim(), servicio: String(c.servicio || "").trim(), planta: String(c.planta || "").trim(),
    notas: String(c.notas || "").trim() };
}

// ---------- registros (un mes de un contrato) ----------
//   { id, sitio, contrato, periodo: "2025-01", informe, temas: [títulos del índice del informe], palabras: [..],
//     trabajos: [{ area, descripcion }], enlaces: [url],
//     archivo: { driveId, itemId, nombre, webUrl, tamano } | null, modificado, modificadoPor }
export const parseLista = (x) => [...new Set((Array.isArray(x) ? x : String(x || "").split(/[\n;]/)).map((s) => String(s).trim()).filter(Boolean))];
export function validarRegistro(r, todos = []) {
  if (!r.contrato) throw new Error("Elige el contrato.");
  if (!periodoValido(r.periodo)) throw new Error("Elige el mes (año y mes).");
  const otro = todos.find((x) => x.id !== r.id && x.contrato === r.contrato && x.periodo === r.periodo);
  if (otro) throw new Error(`Ya hay un registro de ${etiquetaPeriodo(r.periodo)} en este contrato: edítalo.`);
  const informe = String(r.informe || "").trim();
  const repetido = informe && todos.find((x) => x.id !== r.id && x.contrato === r.contrato && x.informe && claveInforme(x.informe) === claveInforme(informe));
  if (repetido) throw new Error(`El informe ${informe} ya está en ${etiquetaPeriodo(repetido.periodo)}.`);
  const trabajos = (r.trabajos || []).map((t) => ({ area: String(t.area || "").trim(), descripcion: String(t.descripcion || "").trim() })).filter((t) => t.descripcion);
  const enlaces = parseLista(r.enlaces).map((u) => (/^https?:\/\//i.test(u) ? u : `https://${u}`));
  const palabras = parseLista(r.palabras), temas = parseLista(r.temas);
  if (!palabras.length && !trabajos.length && !temas.length && !r.archivo) throw new Error("Agrega palabras clave, algún trabajo realizado o el informe en PDF.");
  return { ...r, informe, temas, palabras, trabajos, enlaces, archivo: r.archivo || null };
}

// ---------- búsqueda ----------
const terminos = (q) => normNombre(q).split(/\s+/).filter(Boolean);
// La palabra buscada debe estar al comienzo de una palabra del texto: "ua" encuentra "OPC UA" pero no "guardar".
const ALFANUM = /[a-z0-9ñ]/;
export function empiezaPalabra(texto, w) {
  for (let i = texto.indexOf(w); i >= 0; i = texto.indexOf(w, i + 1)) if (i === 0 || !ALFANUM.test(texto[i - 1])) return true;
  return false;
}
const textoRegistro = (r, contrato) => [r.informe, etiquetaPeriodo(r.periodo), r.periodo, ...(r.temas || []), ...(r.palabras || []),
  ...(r.trabajos || []).flatMap((t) => [t.area, t.descripcion]), contrato?.planta].join(" ");
// Registros que cumplen los filtros, del mes más nuevo al más antiguo. Cada palabra buscada debe aparecer en el mes
// (en sus palabras clave, trabajos, áreas, N° de informe o el nombre del mes). Marca qué trabajos y palabras coinciden.
//   → [{ registro, trabajos: [índices], palabras: [índices], temas: [índices] }]
export function buscarRegistros(registros, { q = "", contrato = "", anio = "", area = "" } = {}, contratos = []) {
  const t = terminos(q);
  const conA = (x) => t.some((w) => empiezaPalabra(normNombre(x), w));
  return registros
    .filter((r) => (!contrato || r.contrato === contrato) && (!anio || r.periodo.startsWith(anio))
      && (!area || (r.trabajos || []).some((x) => areasTrabajo(x).includes(areasTrabajo({ area })[0]))))
    .filter((r) => { const s = normNombre(textoRegistro(r, contratos.find((c) => c.codigo === r.contrato))); return t.every((w) => empiezaPalabra(s, w)); })
    .sort((a, b) => b.periodo.localeCompare(a.periodo) || a.contrato.localeCompare(b.contrato))
    .map((r) => ({
      registro: r,
      trabajos: t.length ? (r.trabajos || []).map((x, i) => (conA(`${x.area} ${x.descripcion}`) ? i : -1)).filter((i) => i >= 0) : [],
      palabras: t.length ? (r.palabras || []).map((x, i) => (conA(x) ? i : -1)).filter((i) => i >= 0) : [],
      temas: t.length ? (r.temas || []).map((x, i) => (conA(x) ? i : -1)).filter((i) => i >= 0) : [],
    }));
}
// Áreas de un trabajo: "DLC/TRIPP" cuenta como DLC y TRIPP; "P.S.J" y "psj" son la misma (PSJ).
export const areasTrabajo = (t) => String(t?.area || "").split(/\s*[/,]\s*/).map((s) => s.replace(/[.\s]+/g, "").toUpperCase()).filter(Boolean);
// Áreas que aparecen en los trabajos.
export const areasDe = (registros) => [...new Set(registros.flatMap((r) => (r.trabajos || []).flatMap(areasTrabajo)))].sort((a, b) => a.localeCompare(b, "es"));
export const aniosDe = (registros) => [...new Set(registros.map((r) => r.periodo.slice(0, 4)).filter(Boolean))].sort().reverse();
// Historial para la vista gráfica: una fila por año con sus 12 meses, trabajos por área y totales.
// Con área elegida, sólo cuentan los trabajos de esa área.
//   → { anios: [{ anio, meses: [{ periodo, registro, trabajos, areas: { AREA: n }, pdf }] }], max,
//       totales: { meses, trabajos, informes, areas }, porArea: [{ area, n }] }
export function historial(registros, { contrato = "", area = "" } = {}) {
  const A = areasTrabajo({ area })[0] || "";
  const regs = registros.filter((r) => periodoValido(r.periodo) && (!contrato || r.contrato === contrato));
  const porMes = new Map(), porArea = new Map();
  for (const r of regs) {
    const m = porMes.get(r.periodo) || { periodo: r.periodo, registros: [], trabajos: 0, areas: {}, pdf: false };
    m.registros.push(r); m.pdf ||= !!r.archivo;
    for (const t of r.trabajos || []) {
      const as = areasTrabajo(t);
      if (A && !as.includes(A)) continue;
      m.trabajos++;
      for (const a of as.length ? as : ["SIN ÁREA"]) { m.areas[a] = (m.areas[a] || 0) + 1; porArea.set(a, (porArea.get(a) || 0) + 1); }
    }
    porMes.set(r.periodo, m);
  }
  const conDatos = [...porMes.values()].filter((m) => !A || m.trabajos);
  const anios = [...new Set(regs.map((r) => r.periodo.slice(0, 4)))].sort();
  return {
    anios: anios.map((anio) => ({ anio, meses: Array.from({ length: 12 }, (_, i) => {
      const periodo = `${anio}-${String(i + 1).padStart(2, "0")}`, m = porMes.get(periodo);
      return m && (!A || m.trabajos) ? { periodo, registro: m.registros[0], trabajos: m.trabajos, areas: m.areas, pdf: m.pdf }
        : { periodo, registro: null, trabajos: 0, areas: {}, pdf: false };
    }) })),
    max: Math.max(0, ...conDatos.map((m) => m.trabajos)),
    totales: { meses: conDatos.length, trabajos: conDatos.reduce((s, m) => s + m.trabajos, 0), informes: conDatos.filter((m) => m.pdf).length, areas: porArea.size },
    porArea: [...porArea].map(([area, n]) => ({ area, n })).sort((a, b) => b.n - a.n || a.area.localeCompare(b.area, "es")),
  };
}

// Resumen de un contrato: meses registrados, informes con PDF, primer y último mes.
export function resumenContrato(registros, codigo) {
  const p = registros.filter((r) => r.contrato === codigo).sort((a, b) => a.periodo.localeCompare(b.periodo));
  return { meses: p.length, conPdf: p.filter((r) => r.archivo).length, desde: p[0]?.periodo || "", hasta: p[p.length - 1]?.periodo || "",
    trabajos: p.reduce((s, r) => s + (r.trabajos || []).length, 0) };
}

// ---------- SharePoint ----------
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };
export const COLS_CONTRATOS = ["Cliente", "Servicio", "Planta", { name: "Datos", multi: true }];
export const contratoDeItem = (it, sitio = "") => {
  const f = it.fields || {}, d = parse(f.Datos, {});
  return { id: it.id, sitio, codigo: String(f.Title || "").toUpperCase(), cliente: f.Cliente || "", servicio: f.Servicio || "", planta: f.Planta || "",
    notas: d.notas || "", plantilla: d.plantilla || null };
};
export const contratoACampos = (c) => ({ Title: c.codigo, Cliente: c.cliente || "", Servicio: (c.servicio || "").slice(0, 255), Planta: (c.planta || "").slice(0, 255),
  Datos: JSON.stringify({ notas: c.notas || "", plantilla: c.plantilla || null }) });

export const COLS_BITACORA = ["Contrato", "Periodo", "Informe", { name: "PalabrasClave", multi: true }, "Areas", { name: "Datos", multi: true }];
export const registroDeItem = (it, sitio = "") => {
  const f = it.fields || {}, d = parse(f.Datos, {});
  return { id: it.id, sitio, contrato: String(f.Contrato || "").toUpperCase(), periodo: f.Periodo || "", informe: f.Informe || "",
    temas: d.temas || [], palabras: d.palabras || parseLista(f.PalabrasClave), trabajos: d.trabajos || [], enlaces: d.enlaces || [], archivo: d.archivo || null,
    modificado: it.lastModifiedDateTime || "", modificadoPor: it.lastModifiedBy?.user?.displayName || "" };
};
export const registroACampos = (r) => ({
  Title: r.informe || `${r.contrato} ${r.periodo}`, Contrato: r.contrato, Periodo: r.periodo, Informe: r.informe || "",
  PalabrasClave: (r.palabras || []).join("; "), Areas: areasDe([r]).join(", ").slice(0, 255),
  Datos: JSON.stringify({ temas: r.temas || [], palabras: r.palabras || [], trabajos: r.trabajos || [], enlaces: r.enlaces || [], archivo: r.archivo || null }),
});

const nombres = (cols) => cols.map((c) => c.name || c);
const multis = (cols) => cols.filter((c) => c.multi).map((c) => c.name);
const nombreArchivo = (s) => String(s || "").replace(/[\\/:*?"<>|#%]+/g, "-").replace(/\s+/g, " ").trim();
const rutaGraph = (p) => p.split("/").map(encodeURIComponent).join("/");
const SIMPLE_MAX = 4 * 1024 * 1024;
const TROZO = 320 * 1024 * 16;

// graph(url, opts) → JSON (lanza error con .status). blob(url) → Blob. Las dos con el token del usuario.
export class MantencionesStore {
  constructor(graph, blob, cfg = mantencionesConfig()) {
    this.cfg = cfg; this.graph = graph; this.blob = blob; this.errores = {};
    this.sitios = cfg.sitios.map((sitio) => ({
      sitio,
      contratos: new SpList(graph, cfg.hostname, sitio, cfg.listas.contratos, nombres(COLS_CONTRATOS), multis(COLS_CONTRATOS)),
      bitacora: new SpList(graph, cfg.hostname, sitio, cfg.listas.bitacora, nombres(COLS_BITACORA), multis(COLS_BITACORA)),
    }));
  }
  _s(sitio) { const s = this.sitios.find((x) => x.sitio === sitio); if (!s) throw new Error(`El sitio ${sitio} no está en /config/mantenciones.js.`); return s; }
  // [{ sitio, contratos, bitacora: "ok" | "missing" | "sin-acceso" | "error", error }]
  // "sin-acceso": el sitio no existe para este usuario (403/404). Para un cliente es lo normal en los sitios de otros.
  async estado() {
    return Promise.all(this.sitios.map(async (s) => {
      const out = { sitio: s.sitio, contratos: "error", bitacora: "error", error: "" };
      try {
        await Promise.all([s.contratos.list(), s.bitacora.list()]);
        out.contratos = s.contratos.status; out.bitacora = s.bitacora.status;
      } catch (e) {
        const sin = e.status === 403 || e.status === 404 || e.status === 401;
        out.contratos = out.bitacora = sin ? "sin-acceso" : "error";
        out.error = sin ? "" : e.message;
      }
      return out;
    }));
  }
  async crearListas(sitio) { const s = this._s(sitio); await s.contratos.create(); await s.bitacora.create(); }
  async contratos() {
    const out = [];
    for (const s of this.sitios) if (s.contratos.status === "ok") out.push(...(await s.contratos.items((it) => contratoDeItem(it, s.sitio))));
    return out.sort((a, b) => a.cliente.localeCompare(b.cliente, "es") || a.codigo.localeCompare(b.codigo));
  }
  async registros() {
    const out = [];
    for (const s of this.sitios) if (s.bitacora.status === "ok") out.push(...(await s.bitacora.items((it) => registroDeItem(it, s.sitio))));
    return out;
  }
  async guardarContrato(c) {
    const s = this._s(c.sitio || this.sitios[0].sitio), f = contratoACampos(c);
    if (c.id) { await s.contratos.patch(c.id, f); return { ...c, sitio: s.sitio }; }
    const r = await s.contratos.add(f); return { ...c, id: r.id, sitio: s.sitio };
  }
  async guardarRegistro(r) {
    const s = this._s(r.sitio), f = registroACampos(r), ahora = new Date().toISOString();
    if (r.id) { await s.bitacora.patch(r.id, f); return { ...r, modificado: ahora }; }
    const x = await s.bitacora.add(f); return { ...r, id: x.id, modificado: ahora };
  }
  quitarRegistro(r) { return this._s(r.sitio).bitacora.remove(r.id); }
  quitarContrato(c) { return this._s(c.sitio).contratos.remove(c.id); }
  // Sube un archivo a "<carpeta>/<contrato>/<ruta>" de la biblioteca del sitio (reemplaza si ya existe).
  async subirArchivo(sitio, contrato, ruta, file, onProgress = () => {}) {
    const s = this._s(sitio), siteId = await s.contratos.site();
    const drive = await this.graph(`/sites/${siteId}/drive?$select=id`);
    const rel = rutaGraph([this.cfg.carpeta, nombreArchivo(contrato), ...String(ruta).split("/").map(nombreArchivo)].join("/"));
    const base = `/drives/${drive.id}/root:/${rel}:`;
    let it;
    if (file.size <= SIMPLE_MAX) {
      it = await this.graph(`${base}/content?@microsoft.graph.conflictBehavior=replace`, { method: "PUT", headers: { "Content-Type": file.type || "application/octet-stream" }, body: file });
    } else {
      const ses = await this.graph(`${base}/createUploadSession`, { method: "POST", headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "replace" } }) });
      for (let i = 0; i < file.size; i += TROZO) {
        const fin = Math.min(i + TROZO, file.size);
        const res = await fetch(ses.uploadUrl, { method: "PUT", headers: { "Content-Range": `bytes ${i}-${fin - 1}/${file.size}` }, body: file.slice(i, fin) });
        if (!res.ok) throw new Error(`No se pudo subir ${file.name || ruta} (HTTP ${res.status}).`);
        if (fin === file.size) it = await res.json();
        onProgress(fin / file.size);
      }
    }
    onProgress(1);
    return { driveId: it.parentReference?.driveId || drive.id, itemId: it.id, nombre: it.name, webUrl: it.webUrl || "", tamano: it.size || file.size };
  }
  // Sube el PDF a "<carpeta>/<contrato>/<nombre>".
  subirInforme(sitio, contrato, file, nombre = file.name, onProgress = () => {}) { return this.subirArchivo(sitio, contrato, nombre, file, onProgress); }
  // Contenido de un archivo por su ruta dentro de la carpeta del contrato, o null si no existe.
  async leerRuta(sitio, contrato, ruta) {
    const s = this._s(sitio), siteId = await s.contratos.site();
    const rel = rutaGraph([this.cfg.carpeta, nombreArchivo(contrato), ...String(ruta).split("/").map(nombreArchivo)].join("/"));
    try { return await this.blob(`/sites/${siteId}/drive/root:/${rel}:/content`); }
    catch (e) { if (e.status === 404 || /404/.test(e.message)) return null; throw e; }
  }
  // Word guardado en SharePoint → PDF (conversión de Microsoft 365).
  convertirPdf(archivo) { return this.blob(`/drives/${archivo.driveId}/items/${archivo.itemId}/content?format=pdf`); }
  archivo(ref) { return this.blob(`/drives/${ref.driveId}/items/${ref.itemId}/content`); }
  pdf(archivo) { return this.blob(`/drives/${archivo.driveId}/items/${archivo.itemId}/content`); }
}

export class MockMantencionesStore {
  constructor({ contratos = [], registros = [], pdf = null, archivos = {} } = {}, sitios = ["demo"]) {
    this.d = structuredClone({ contratos, registros }); this.sitios = sitios.map((sitio) => ({ sitio })); this._pdf = pdf;
    this._archivos = new Map(Object.entries(archivos)); // itemId → Blob o () => Promise<Blob>
    this._rutas = new Map(); // "contrato/ruta" → itemId
    let n = 900; this._id = () => String(++n);
  }
  async estado() { return this.sitios.map((s) => ({ sitio: s.sitio, contratos: "ok", bitacora: "ok", error: "" })); }
  async crearListas() {}
  async contratos() { return structuredClone(this.d.contratos).sort((a, b) => a.cliente.localeCompare(b.cliente, "es")); }
  async registros() { return structuredClone(this.d.registros); }
  _put(k, x) { const v = { ...structuredClone(x), id: x.id || this._id() }; this.d[k] = this.d[k].filter((y) => y.id !== v.id).concat(v); return structuredClone(v); }
  async guardarContrato(c) { return this._put("contratos", { ...c, sitio: c.sitio || this.sitios[0].sitio }); }
  async guardarRegistro(r) { return this._put("registros", { ...r, modificado: new Date().toISOString() }); }
  async quitarRegistro(r) { this.d.registros = this.d.registros.filter((x) => x.id !== r.id); }
  async quitarContrato(c) { this.d.contratos = this.d.contratos.filter((x) => x.id !== c.id); }
  async subirArchivo(sitio, contrato, ruta, file, onProgress = () => {}) {
    onProgress(1);
    const itemId = this._id(); this._archivos.set(itemId, file); this._rutas.set(`${contrato}/${ruta}`, itemId);
    return { driveId: "demo", itemId, nombre: String(ruta).split("/").pop(), webUrl: "", tamano: file.size || 0 };
  }
  async leerRuta(sitio, contrato, ruta) { const id = this._rutas.get(`${contrato}/${ruta}`); return id ? this.archivo({ itemId: id }) : null; }
  async archivo(ref) {
    const a = this._archivos.get(ref.itemId);
    if (!a) throw new Error("En la demostración no está ese archivo.");
    return typeof a === "function" ? a() : a;
  }
  // La demostración no convierte Word a PDF: entrega un PDF simple con los títulos (si quien la usa lo pone).
  async convertirPdf(archivo) {
    if (this._convertir) return this._convertir(await this.archivo(archivo), archivo);
    throw new Error("La demostración no convierte Word a PDF.");
  }
  async subirInforme(sitio, contrato, file, nombre = file.name, onProgress = () => {}) {
    onProgress(1);
    const url = typeof URL !== "undefined" && URL.createObjectURL && typeof Blob !== "undefined" && file instanceof Blob ? URL.createObjectURL(file) : "";
    return { driveId: "demo", itemId: this._id(), nombre, webUrl: "", tamano: file.size || 0, demoUrl: url };
  }
  async pdf(archivo) {
    if (archivo.demoUrl) return (await fetch(archivo.demoUrl)).blob();
    if (this._pdf) return this._pdf(archivo);
    throw new Error("En la demostración no hay PDF para este informe.");
  }
}
