// Documentos guardados en el equipo para usarlos sin conexión (tablet en obra).
//
// Lo usan el explorador (/sharepoint/) y el portal (/plataforma/). Guarda en Cache
// Storage "absolute-offline", la misma caché que consulta el service worker (/sw.js):
//  - el contenido de cada archivo, con la URL de Graph .../items/{id}/content como clave,
//    así el visor y el explorador lo reciben de vuelta aunque no haya red;
//  - los listados de las carpetas guardadas, para poder recorrerlas sin red;
//  - un índice (qué se guardó, cuándo y qué versión), para marcar en la lista lo que
//    está en el equipo y detectar lo desactualizado.
// Los PDF se entregan además al visor (iframe oculto) para que guarde sus comentarios.
// Todo se borra al cerrar sesión (el service worker vacía "absolute-offline").

export const CACHE = "absolute-offline";
const GRAPH = "https://graph.microsoft.com/v1.0";
const INDICE = new URL("/__sin-conexion__/indice.json", location.origin).href;
const VISOR = "/visor-pdf/";
const PENDIENTES = "visor.pendientes"; // cola de comentarios del visor (localStorage)

export const claveContenido = (driveId, itemId) =>
  `${GRAPH}/drives/${driveId}/items/${itemId}/content`;
const k = (driveId, itemId) => `${driveId}:${itemId}`;
const driveDe = (lib) => lib.drive?.id || "demo"; // la biblioteca de demostración no tiene id
const esPdf = (nombre) => /\.pdf$/i.test(nombre || "");
const disponible = () => typeof caches !== "undefined";

// Sin el service worker nada de esto funciona sin red: se registra aunque se haya
// entrado directo a esta página (sin pasar por el portal). Registrar dos veces no hace daño.
if ("serviceWorker" in navigator && !navigator.serviceWorker.controller) {
  navigator.serviceWorker.register("/sw.js", { scope: "/" }).catch((e) => console.warn("Service worker:", e.message));
}

// ---------- Índice ----------

let cola = Promise.resolve(); // serializa las escrituras del índice
let cacheIndice = null;
const oyentes = new Set();

/** Llama a fn cada vez que cambia lo guardado. Devuelve la función para dejar de oír. */
export function alCambiar(fn) { oyentes.add(fn); return () => oyentes.delete(fn); }
const avisar = () => oyentes.forEach((fn) => { try { fn(); } catch (e) { console.warn(e); } });
// Otras pestañas (explorador, portal, visor) se enteran por BroadcastChannel.
const canal = (() => { try { return new BroadcastChannel("absolute-sin-conexion"); } catch { return null; } })();
if (canal) canal.onmessage = () => { cacheIndice = null; avisar(); };

export async function indice() {
  if (cacheIndice) return cacheIndice;
  const vacio = { archivos: {}, carpetas: {} };
  if (!disponible()) return vacio;
  try {
    const r = await (await caches.open(CACHE)).match(INDICE);
    cacheIndice = r ? { ...vacio, ...(await r.json()) } : vacio;
  } catch { cacheIndice = vacio; }
  return cacheIndice;
}

function cambiarIndice(fn) {
  cola = cola.then(async () => {
    cacheIndice = null;
    const ix = await indice();
    fn(ix);
    const c = await caches.open(CACHE);
    await c.put(INDICE, new Response(JSON.stringify(ix), { headers: { "Content-Type": "application/json" } }));
    cacheIndice = ix;
  });
  return cola.then(() => { avisar(); canal?.postMessage("cambio"); });
}

/**
 * Estado de un archivo o carpeta de la lista:
 *  null              → no está en el equipo
 *  "local"           → guardado y al día
 *  "desactualizado"  → guardado, pero en SharePoint hay una versión más nueva
 */
export function estado(ix, driveId, it) {
  if (!ix || !driveId || !it) return null;
  if (it.isFolder) return ix.carpetas[k(driveId, it.id)] ? "local" : null;
  const e = ix.archivos[k(driveId, it.id)];
  if (!e) return null;
  if (it.modified && e.modified && new Date(it.modified) > new Date(e.modified)) return "desactualizado";
  return "local";
}

/** ¿La carpeta (o alguna de la ruta) está guardada? Devuelve su entrada o null. */
export function carpetaGuardada(ix, driveId, ids) {
  for (const id of [...ids].reverse()) {
    const e = id && ix?.carpetas[k(driveId, id)];
    if (e) return e;
  }
  return null;
}

export function resumen(ix) {
  const archivos = Object.values(ix?.archivos || {});
  return {
    archivos: archivos.length,
    carpetas: Object.keys(ix?.carpetas || {}).length,
    bytes: archivos.reduce((s, a) => s + (a.size || 0), 0),
  };
}

export function lista(ix) {
  return Object.values(ix?.archivos || {}).sort((a, b) => (b.guardado || "").localeCompare(a.guardado || ""));
}

// ---------- Guardar y quitar ----------

/**
 * Guarda un archivo en el equipo. lib = GraphLibrary del explorador (o la de demo).
 * opts.carpetaId: carpeta guardada que lo trajo (para quitarlo junto con ella).
 */
export async function guardarArchivo(lib, it, { carpetaId = null, ruta = "" } = {}) {
  if (!disponible()) throw new Error("Este navegador no permite guardar archivos sin conexión.");
  const driveId = driveDe(lib);
  const blob = await lib.fileBlob(it.id);
  const tipo = blob.type || it.mimeType || "application/octet-stream";
  const guardado = new Date().toISOString();
  const c = await caches.open(CACHE);
  await c.put(claveContenido(driveId, it.id), new Response(blob, {
    headers: { "Content-Type": tipo, "Content-Length": String(blob.size), "X-Absolute-Guardado": guardado },
  }));
  // El visor guarda su propia copia con los comentarios (para abrirlo y comentar sin red).
  if (esPdf(it.name) && !lib.demo) {
    await precargarVisor({ drive: driveId, item: it.id, datos: await blob.arrayBuffer(), nombre: it.name, modificado: it.modified })
      .catch((e) => console.warn("El visor no pudo guardar los comentarios:", e.message));
  }
  await cambiarIndice((ix) => {
    const prev = ix.archivos[k(driveId, it.id)];
    ix.archivos[k(driveId, it.id)] = {
      driveId, itemId: it.id, name: it.name, size: blob.size || it.size || 0, mimeType: tipo,
      modified: it.modified || null, guardado, ruta: ruta || it.parentPath || prev?.ruta || "",
      // Un archivo guardado a mano no se pierde al quitar la carpeta.
      carpetaId: prev && !prev.carpetaId ? null : carpetaId,
    };
  });
}

/**
 * Guarda una carpeta completa (con subcarpetas). Devuelve { archivos, fallidos }.
 * onProgress({ hechos, total, actual }) se llama a medida que avanza.
 * Los listados que pide quedan guardados para recorrer la carpeta sin red.
 */
export async function guardarCarpeta(lib, carpeta, { onProgress = () => {}, ruta = "", cancelado = () => false } = {}) {
  const driveId = driveDe(lib);
  const listados = new Set();
  const c = await caches.open(CACHE);
  const antes = lib.alResponder;
  // Cada respuesta de Graph que llegue mientras se recorre la carpeta se guarda tal cual.
  lib.alResponder = (url, res) => { listados.add(url); return c.put(new Request(url), res); };
  const archivos = [];
  try {
    const pendientes = [{ id: carpeta.id, ruta: ruta || carpeta.name }];
    while (pendientes.length) {
      if (cancelado()) break;
      const f = pendientes.shift();
      onProgress({ hechos: 0, total: 0, actual: f.ruta, fase: "listando" });
      const hijos = await lib.listChildren(f.id);
      for (const h of hijos) {
        if (h.isFolder) pendientes.push({ id: h.id, ruta: `${f.ruta}/${h.name}` });
        else archivos.push({ ...h, _ruta: f.ruta });
      }
    }
  } finally { lib.alResponder = antes; }

  const ix = await indice();
  let hechos = 0; const fallidos = [];
  for (const a of archivos) {
    if (cancelado()) break;
    onProgress({ hechos, total: archivos.length, actual: a.name, fase: "bajando" });
    if (estado(ix, driveId, a) !== "local") {
      try { await guardarArchivo(lib, a, { carpetaId: carpeta.id, ruta: a._ruta }); }
      catch (e) { fallidos.push({ nombre: a.name, error: e.message }); }
    }
    hechos++;
  }
  onProgress({ hechos, total: archivos.length, actual: "", fase: "listo" });
  await cambiarIndice((ix2) => {
    ix2.carpetas[k(driveId, carpeta.id)] = {
      driveId, itemId: carpeta.id, name: carpeta.name, ruta: ruta || carpeta.name,
      guardado: new Date().toISOString(), archivos: archivos.length, listados: [...listados],
    };
  });
  return { archivos: archivos.length, fallidos };
}

/** Quita del equipo un archivo o una carpeta (con los archivos que trajo). */
export async function quitar(driveId, itemId) {
  if (!disponible()) return;
  const c = await caches.open(CACHE);
  const ix = await indice();
  const carpeta = ix.carpetas[k(driveId, itemId)];
  const borrar = carpeta
    ? Object.values(ix.archivos).filter((a) => a.carpetaId === itemId)
    : [ix.archivos[k(driveId, itemId)]].filter(Boolean);
  for (const a of borrar) await c.delete(claveContenido(a.driveId, a.itemId));
  for (const url of carpeta?.listados || []) await c.delete(url);
  await cambiarIndice((ix2) => {
    for (const a of borrar) delete ix2.archivos[k(a.driveId, a.itemId)];
    delete ix2.carpetas[k(driveId, itemId)];
  });
}

export async function quitarTodo() {
  if (!disponible()) return;
  await caches.delete(CACHE);
  cacheIndice = null;
  avisar(); canal?.postMessage("cambio");
}

/** Contenido guardado de un archivo (Blob) o null. */
export async function abrirGuardado(driveId, itemId) {
  if (!disponible()) return null;
  const r = await (await caches.open(CACHE)).match(claveContenido(driveId, itemId));
  return r ? r.blob() : null;
}

// ---------- Comentarios pendientes ----------

/** Comentarios hechos sin conexión que aún no llegan a SharePoint (cola del visor). */
export function comentariosPendientes() {
  try { return (JSON.parse(localStorage.getItem(PENDIENTES) || "[]") || []).length; } catch { return 0; }
}

/** Pide al visor (iframe oculto) que envíe los comentarios pendientes. Devuelve cuántos quedan. */
export function sincronizarComentarios() {
  if (!comentariosPendientes() || !navigator.onLine) return Promise.resolve(comentariosPendientes());
  return conVisor({ tipo: "sincronizar" }).then((r) => r.quedan ?? comentariosPendientes());
}

// ---------- Visor oculto ----------
// Un único iframe del visor en modo "trabajo": recibe pedidos por postMessage y responde.

let frame = null, listo = null, n = 0;
const espera = new Map();

function visorOculto() {
  if (listo) return listo;
  listo = new Promise((resolve, reject) => {
    frame = document.createElement("iframe");
    frame.hidden = true; frame.setAttribute("aria-hidden", "true"); frame.tabIndex = -1;
    frame.src = `${VISOR}?trabajo=1&embed=1`;
    const t = setTimeout(() => reject(new Error("El visor no respondió")), 30000);
    window.addEventListener("message", (e) => {
      if (e.origin !== location.origin || e.source !== frame.contentWindow) return;
      const d = e.data || {};
      if (d.tipo === "visor-listo") { clearTimeout(t); resolve(); return; }
      const p = espera.get(d.id);
      if (!p) return;
      espera.delete(d.id);
      d.error ? p.reject(new Error(d.error)) : p.resolve(d);
    });
    document.body.appendChild(frame);
  });
  listo.catch(() => { frame?.remove(); frame = null; listo = null; });
  return listo;
}

async function conVisor(msg, transfer = [], ms = 120000) {
  await visorOculto();
  const id = ++n;
  return new Promise((resolve, reject) => {
    const t = setTimeout(() => { espera.delete(id); reject(new Error("El visor tardó demasiado")); }, ms);
    espera.set(id, { resolve: (v) => { clearTimeout(t); resolve(v); }, reject: (e) => { clearTimeout(t); reject(e); } });
    frame.contentWindow.postMessage({ ...msg, id }, location.origin, transfer);
  });
}

function precargarVisor({ drive, item, datos, nombre, modificado }) {
  return conVisor({ tipo: "precargar", drive, item, datos, nombre, modificado }, datos ? [datos] : []);
}

// ---------- Utilidades ----------

export function formatoBytes(b) {
  if (!b) return "0 B";
  const u = ["B", "KB", "MB", "GB"]; let i = 0;
  while (b >= 1024 && i < u.length - 1) { b /= 1024; i++; }
  return `${b.toFixed(i ? 1 : 0)} ${u[i]}`;
}

/** Pide al navegador que no borre lo guardado aunque falte espacio. */
export function pedirPersistencia() {
  try { return navigator.storage?.persist?.() ?? Promise.resolve(false); } catch { return Promise.resolve(false); }
}

export async function espacio() {
  try { return await navigator.storage?.estimate?.() || null; } catch { return null; }
}
