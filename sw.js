/*
 * Service worker de la plataforma documental Absolute (app instalable / PWA).
 *
 * Vive en la raíz del sitio para controlar TODAS las páginas del origen:
 * /plataforma/ (portal), /sharepoint/ (explorador) y /visor-pdf/ (visor).
 * GitHub Pages no permite la cabecera Service-Worker-Allowed, por eso no puede
 * vivir dentro de /plataforma/.
 *
 * Estrategias:
 *  - Páginas (navegación): red primero (máx. 4 s) → copia guardada → offline.html.
 *  - Archivos de /plataforma/assets/ (con hash): caché primero.
 *  - Resto de archivos estáticos del sitio (sin hash): red primero revalidando
 *    con el servidor (máx. 4 s) → copia guardada. Así una publicación nueva se ve
 *    al recargar, sin mezclar archivos viejos y nuevos.
 *  - Librerías CDN (versiones fijas): devuelve la copia guardada y la actualiza
 *    en segundo plano.
 *  - Microsoft Graph GET de unidades/sitios (metadatos, carpetas, comentarios):
 *    red primero; sin conexión, la última respuesta guardada.
 *  - Contenido de documentos (/drives/{id}/items/{id}/content): red primero y se
 *    guarda una copia; se conservan los MAX_DOCUMENTOS más recientes.
 *  - "Guardar sin conexión" (explorador): archivos y listados de carpetas en
 *    "absolute-offline", sin límite; se usan sin red y se refrescan al pasar por aquí.
 *  - Nunca se guardan: inicio de sesión (login.microsoftonline.com), escrituras
 *    (POST/PATCH/DELETE) ni respuestas con error.
 *
 * Mensajes desde la app:
 *  - { tipo: "borrar-documentos" }  → borra documentos y metadatos guardados
 *    (se usa al cerrar sesión).
 *  - { tipo: "activar" }            → activa ya una versión nueva en espera.
 */

const VERSION = "v103";
const CACHE_SHELL = `absolute-shell-${VERSION}`;
const CACHE_ESTATICOS = `absolute-estaticos-${VERSION}`;
const CACHE_GRAPH = "absolute-graph"; // sin versión: sobrevive a actualizaciones
const CACHE_DOCUMENTOS = "absolute-documentos";
// Copia propia del visor PDF (visor-pdf/app.js); se borra junto con las nuestras al cerrar sesión.
const CACHE_VISOR = "visor-pdf-docs-v1";
// Lo que el usuario guardó a propósito con "Guardar sin conexión" (archivos y carpetas).
// No se recorta: solo se vacía al quitarlo o al cerrar sesión. Lo llena /compartido/sin-conexion.js.
const CACHE_OFFLINE = "absolute-offline";
const CACHES_PROPIOS = [CACHE_SHELL, CACHE_ESTATICOS, CACHE_GRAPH, CACHE_DOCUMENTOS, CACHE_OFFLINE];

const MAX_DOCUMENTOS = 30; // documentos recientes guardados
const MAX_BYTES_DOCUMENTO = 60 * 1024 * 1024; // no guarda archivos de más de 60 MB
const MAX_RESPUESTAS_GRAPH = 2000;
// Con señal débil ("hay red" pero no responde), pasado este tiempo se usa la copia guardada.
const TIEMPO_RED_GRAPH_MS = 8000;
const TIEMPO_RED_PAGINAS_MS = 4000;

const GRAPH_HOST = "graph.microsoft.com";
const CDN_HOSTS = ["cdn.jsdelivr.net", "unpkg.com", "cdnjs.cloudflare.com"];

// Shell mínimo; los archivos con hash del portal se leen de precache.json (lo
// genera Vite al compilar). Las páginas de otros módulos se intentan guardar
// pero no bloquean la instalación si todavía no existen en el sitio.
const SHELL = [
  "/plataforma/",
  "/plataforma/offline.html",
  "/plataforma/manifest.webmanifest",
  "/plataforma/icons/icon-192.png",
  "/plataforma/icons/icon-512.png",
  "/config/auth.js",
  "/config/tema.js",
];
const OPCIONALES = [
  "/sharepoint/explorador.html",
  "/sharepoint/app.js?v=45",
  "/compartido/visor-dxf.js?v=2",
  "/compartido/visor-dwg.js?v=1",
  "/sharepoint/auth.js",
  "/sharepoint/config.js",
  "/sharepoint/graph.js",
  "/sharepoint/tree.js",
  "/sharepoint/proyectos.js",
  "/sharepoint/roles.js",
  "/sharepoint/iso.js",
  "/sharepoint/carga.js",
  "/sharepoint/agregar.js",
  "/sharepoint/recorte.js",
  "/sharepoint/cola-subidas.js",
  "/sharepoint/permisos.js",
  "/sharepoint/compartir.js",
  "/sharepoint/actividad.js",
  "/sharepoint/sitio-admin.js",
  "/sharepoint/permisos-apps.js",
  "/sharepoint/plantillas.js",
  "/sharepoint/notas.js",
  "/sharepoint/nota-lienzo.js",
  "/sharepoint/nota-word.js",
  "/sharepoint/teams-transcripcion.js",
  "/usuarios/",
  "/usuarios/app.js?v=10",
  "/usuarios/styles.css?v=7",
  "/cotizaciones/",
  "/cotizaciones/app.js?v=18",
  "/cotizaciones/calculadoras.js?v=1",
  "/cotizaciones/calculos-precio.js?v=1",
  "/cotizaciones/styles.css?v=10",
  "/cotizaciones/datos.js?v=15",
  "/cotizaciones/word.js?v=15",
  "/cotizaciones/vista-previa.js?v=15",
  "/cotizaciones/demo.js?v=16",
  "/cotizaciones/datos.js",
  "/cotizaciones/word.js",
  "/cotizaciones/demo.js",
  "/cotizaciones/plantilla-absolute.docx",
  // Corrector ortográfico (diccionario es-CL, ~860 KB)
  "/compartido/ortografia/ortografia.js?v=1",
  "/compartido/ortografia/worker.js?v=1",
  "/compartido/ortografia/nspell.js?v=1",
  "/compartido/ortografia/es-CL.aff?v=1",
  "/compartido/ortografia/es-CL.dic?v=1",
  "/config/cotizaciones.js",
  "/centros-costo/",
  "/centros-costo/app.js?v=9",
  "/centros-costo/styles.css?v=2",
  "/centros-costo/lector.js?v=1",
  "/centros-costo/lector-archivos.js?v=1",
  "/centros-costo/datos.js",
  "/centros-costo/tipo-cambio.js",
  "/centros-costo/demo.js",
  "/clientes/",
  "/clientes/app.js?v=2",
  "/clientes/styles.css?v=1",
  "/clientes/datos.js",
  "/config/clientes.js",
  "/config/compartidos.js",
  "/proveedores/",
  "/proveedores/app.js?v=1",
  "/proveedores/styles.css?v=1",
  "/proveedores/datos.js",
  "/proveedores/demo.js",
  "/config/proveedores.js",
  "/mantenciones/",
  "/mantenciones/app.js?v=9",
  "/mantenciones/styles.css?v=10",
  "/mantenciones/informe.html",
  "/mantenciones/informe.js?v=6",
  "/mantenciones/informe-word.js",
  "/mantenciones/plantilla-demo.js",
  "/mantenciones/datos.js",
  "/mantenciones/importar.js",
  "/mantenciones/indice.js",
  "/mantenciones/sugerencias.js",
  "/mantenciones/demo.js",
  "/config/mantenciones.js",
  "/finanzas/",
  "/finanzas/app.js?v=5",
  "/finanzas/styles.css?v=4",
  "/finanzas/datos.js",
  "/finanzas/importar.js",
  "/finanzas/demo.js",
  "/finanzas/masivo.js",
  "/config/finanzas.js",
  "/compartido/excel.js",
  // Word de cotizaciones (cotizaciones/word.js)
  "https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js",
  // Vista preliminar del Word (cotizaciones/vista-previa.js)
  "https://cdn.jsdelivr.net/npm/docx-preview@0.3.7/dist/docx-preview.min.js",
  "/compartido/iconos.js",
  "/compartido/transcribir.js",
  "/compartido/sin-conexion.js",
  "/compartido/app-nativa.js",
  "/compartido/pdf-comentarios.js",
  "/config/sitio-admin.js",
  "/config/proyectos.js",
  "/config/roles.js",
  "/config/iso.js",
  "/config/marca.js",
  "/config/logo.svg",
  "/sharepoint/styles.css?v=40",
  "/visor-pdf/",
  "/visor-pdf/index.html",
  "/visor-pdf/app.js",
  "/visor-pdf/config.js",
  "/visor-pdf/styles.css",
  "/compartido/logo-carga.js",
  // Librerías que el visor carga de jsDelivr (versiones fijas, ver visor-pdf/index.html)
  "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs",
  "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs",
  "https://cdn.jsdelivr.net/npm/@azure/msal-browser@5.29.1/lib/msal-browser.min.js",
  // PDF "con comentarios" al descargar (compartido/pdf-comentarios.js)
  "https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.esm.min.js",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    (async () => {
      const cache = await caches.open(CACHE_SHELL);
      await cache.addAll(SHELL);
      try {
        const res = await fetch("/plataforma/precache.json", { cache: "no-store" });
        if (res.ok) {
          const archivos = await res.json();
          await cache.addAll(archivos.map((a) => "/plataforma/" + a));
        }
      } catch (e) {
        console.warn("[sw] precache.json no disponible", e);
      }
      await Promise.all(
        OPCIONALES.map((url) => cache.add(url).catch(() => undefined))
      );
    })()
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    (async () => {
      const nombres = await caches.keys();
      await Promise.all(
        nombres
          .filter((n) => n.startsWith("absolute-") && !CACHES_PROPIOS.includes(n))
          .map((n) => caches.delete(n))
      );
      if (self.registration.navigationPreload) {
        // Las páginas se piden con cache: "no-cache"; la precarga no permite elegirlo.
        await self.registration.navigationPreload.disable().catch(() => {});
      }
      await self.clients.claim();
    })()
  );
});

self.addEventListener("message", (event) => {
  const tipo = event.data && event.data.tipo;
  if (tipo === "activar") {
    self.skipWaiting();
  } else if (tipo === "borrar-documentos") {
    event.waitUntil(
      Promise.all([CACHE_DOCUMENTOS, CACHE_GRAPH, CACHE_VISOR, CACHE_OFFLINE].map((c) => caches.delete(c))).then(() =>
        event.source && event.source.postMessage({ tipo: "documentos-borrados" })
      )
    );
  }
});

self.addEventListener("fetch", (event) => {
  const req = event.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);

  if (url.hostname === GRAPH_HOST) {
    if (esContenidoDocumento(url)) return event.respondWith(documento(event));
    if (esGraphCacheable(url)) return event.respondWith(redPrimeroGraph(req));
    return; // /me y demás: siempre a la red
  }

  if (CDN_HOSTS.includes(url.hostname)) {
    return event.respondWith(guardadoYActualiza(event, CACHE_ESTATICOS));
  }

  if (url.origin !== self.location.origin) return; // login.microsoftonline.com, etc.

  if (req.mode === "navigate") return event.respondWith(pagina(event));
  if (url.pathname.startsWith("/plataforma/assets/")) return event.respondWith(cachePrimero(req));
  if (url.pathname === "/plataforma/precache.json" || url.pathname === "/sw.js") return;
  event.respondWith(redPrimeroEstatico(event));
});

// ---------- Páginas ----------

async function pagina(event) {
  const req = event.request;
  try {
    // cache: "no-cache" revalida con el servidor y evita la caché HTTP del navegador
    // (GitHub Pages manda max-age=600), que mostraba la versión anterior tras publicar.
    const res = await conTiempoLimite(fetch(req, { cache: "no-cache" }), TIEMPO_RED_PAGINAS_MS);
    if (res && res.ok) {
      const copia = res.clone();
      caches.open(CACHE_SHELL).then((c) => c.put(claveDePagina(req.url), copia));
      return res;
    }
    if (res) return res;
  } catch (_) {
    /* sin conexión o lenta: usa la copia guardada */
  }
  const cache = await caches.open(CACHE_SHELL);
  const guardada = await cache.match(claveDePagina(req.url));
  if (guardada) return guardada;
  if (new URL(req.url).pathname.startsWith("/plataforma/")) {
    const portal = await cache.match("/plataforma/");
    if (portal) return portal;
  }
  return (await cache.match("/plataforma/offline.html")) || Response.error();
}

// Las páginas se guardan sin query ni hash (el visor usa ?drive=&item=, y el
// login de Microsoft vuelve con parámetros): una copia por ruta.
function claveDePagina(href) {
  const u = new URL(href);
  return u.origin + u.pathname;
}

function conTiempoLimite(promesa, ms) {
  return new Promise((resolve, reject) => {
    const t = setTimeout(() => reject(new Error("tiempo agotado")), ms);
    promesa.then(
      (v) => { clearTimeout(t); resolve(v); },
      (e) => { clearTimeout(t); reject(e); }
    );
  });
}

// ---------- Estáticos ----------

async function cachePrimero(req) {
  const cache = await caches.open(CACHE_SHELL);
  const guardada = await cache.match(req);
  if (guardada) return guardada;
  const res = await fetch(req);
  if (res.ok) cache.put(req, res.clone());
  return res;
}

async function redPrimeroEstatico(event) {
  const req = event.request;
  const cache = await caches.open(CACHE_ESTATICOS);
  try {
    const res = await conTiempoLimite(fetch(req, { cache: "no-cache" }), TIEMPO_RED_PAGINAS_MS);
    if (res.ok && res.type === "basic") event.waitUntil(cache.put(req, res.clone()));
    if (res.ok) return res;
    const guardada = await caches.match(req);
    return guardada || res;
  } catch (e) {
    const guardada = await caches.match(req);
    if (guardada) return guardada;
    throw e;
  }
}

async function guardadoYActualiza(event, nombreCache) {
  const req = event.request;
  const cache = await caches.open(nombreCache);
  const guardada = (await cache.match(req, { ignoreSearch: false })) ||
    (await caches.match(req)); // puede estar en el shell
  const red = fetch(req)
    .then((res) => {
      if (res.ok && (res.type === "basic" || res.type === "cors")) cache.put(req, res.clone());
      return res;
    })
    .catch(() => null);
  if (guardada) {
    event.waitUntil(red);
    return guardada;
  }
  return (await red) || Response.error();
}

// ---------- Microsoft Graph ----------

function esContenidoDocumento(url) {
  return /^\/v1\.0\/drives\/[^/]+\/items\/[^/]+\/content$/.test(url.pathname);
}

function esGraphCacheable(url) {
  // Los permisos traen los enlaces compartidos con clientes: no se guardan en el equipo.
  return /^\/v1\.0\/(drives|sites)\//.test(url.pathname) && !/\/permissions$/.test(url.pathname);
}

// La clave no lleva la cabecera Authorization: es solo la URL.
function claveGraph(url) {
  return new Request(url, { method: "GET" });
}

async function redPrimeroGraph(req) {
  const cache = await caches.open(CACHE_GRAPH);
  const clave = claveGraph(req.url);
  const guardadaAntes = () => buscarGuardada(clave, CACHE_GRAPH);
  try {
    const red = fetch(req);
    // Si hay copia y la red tarda demasiado (señal débil), se usa la copia.
    const res = await carrera(red, TIEMPO_RED_GRAPH_MS, guardadaAntes);
    if (res.headers.has("X-Absolute-Sin-Conexion")) return res;
    if (res.ok) {
      await cache.delete(clave);
      await cache.put(clave, res.clone());
      await actualizarSiFijado(clave, res);
      recortar(CACHE_GRAPH, MAX_RESPUESTAS_GRAPH);
    }
    return res;
  } catch (e) {
    const guardada = await guardadaAntes();
    if (guardada) return guardada;
    throw e;
  }
}

// Busca primero en lo guardado a propósito (no se recorta) y luego en la caché indicada.
async function buscarGuardada(clave, nombreCache) {
  const fija = await (await caches.open(CACHE_OFFLINE)).match(clave);
  const r = fija || (await (await caches.open(nombreCache)).match(clave));
  return r ? marcarSinConexion(r) : null;
}

// Si la clave está entre lo guardado sin conexión, se refresca con la respuesta nueva.
async function actualizarSiFijado(clave, res) {
  const fijos = await caches.open(CACHE_OFFLINE);
  if (await fijos.match(clave)) await fijos.put(clave, res.clone());
}

// Devuelve la respuesta de red; si tarda más de ms y hay copia guardada, la copia.
function carrera(red, ms, copia) {
  return new Promise((resolve, reject) => {
    let listo = false;
    const t = setTimeout(async () => {
      const c = await copia().catch(() => null);
      if (c && !listo) { listo = true; resolve(c); }
    }, ms);
    red.then(
      (r) => { clearTimeout(t); if (!listo) { listo = true; resolve(r); } },
      (e) => { clearTimeout(t); if (!listo) { listo = true; reject(e); } }
    );
  });
}

async function documento(event) {
  const req = event.request;
  const cache = await caches.open(CACHE_DOCUMENTOS);
  const clave = claveGraph(req.url);
  try {
    // Graph responde 302 a una URL de descarga temporal de SharePoint; fetch la
    // sigue y aquí llega el archivo final.
    const res = await fetch(req);
    if (res.ok) {
      const tamano = Number(res.headers.get("content-length") || 0);
      if (!tamano || tamano <= MAX_BYTES_DOCUMENTO) {
        const copia = res.clone();
        event.waitUntil(
          (async () => {
            const blob = await copia.blob();
            if (blob.size > MAX_BYTES_DOCUMENTO) return;
            const headers = new Headers({
              "Content-Type": copia.headers.get("content-type") || "application/octet-stream",
              "Content-Length": String(blob.size),
              "X-Absolute-Guardado": new Date().toISOString(),
            });
            // borrar y volver a poner = queda al final (más reciente)
            await cache.delete(clave);
            await cache.put(clave, new Response(blob, { status: 200, headers }));
            await recortar(CACHE_DOCUMENTOS, MAX_DOCUMENTOS);
            // Si el archivo está guardado sin conexión, queda la versión recién bajada.
            const fijos = await caches.open(CACHE_OFFLINE);
            if (await fijos.match(clave)) await fijos.put(clave, new Response(blob, { status: 200, headers }));
          })()
        );
      }
    }
    return res;
  } catch (e) {
    const guardada = await buscarGuardada(clave, CACHE_DOCUMENTOS);
    if (guardada) return guardada;
    throw e;
  }
}

function marcarSinConexion(res) {
  const headers = new Headers(res.headers);
  headers.set("X-Absolute-Sin-Conexion", "1");
  return new Response(res.body, { status: res.status, statusText: res.statusText, headers });
}

// Las claves de Cache Storage conservan el orden de inserción: se borran las más antiguas.
async function recortar(nombreCache, maximo) {
  const cache = await caches.open(nombreCache);
  const claves = await cache.keys();
  const sobran = claves.length - maximo;
  for (let i = 0; i < sobran; i++) await cache.delete(claves[i]);
}
