/**
 * Funciones de la app instalable (PWA): service worker, instalación,
 * estado de conexión y documentos guardados sin conexión.
 * El service worker está en /sw.js (raíz del sitio).
 */
import { useEffect, useState, useSyncExternalStore } from "react";

const CACHE_DOCUMENTOS = "absolute-documentos";
const CACHE_GRAPH = "absolute-graph";
const CACHE_VISOR = "visor-pdf-docs-v1"; // copia propia del visor PDF
const VISOR_URL = "/visor-pdf/";

// ---------- Registro y actualizaciones ----------

let registro = null;
let hayActualizacion = false;
const oyentes = new Set();
const avisar = () => oyentes.forEach((fn) => fn());

export function registrarServiceWorker() {
  if (!("serviceWorker" in navigator)) return;
  // En desarrollo no se registra (evita servir módulos viejos); ?sw=1 lo fuerza.
  if (import.meta.env.DEV && !new URLSearchParams(location.search).has("sw")) return;

  window.addEventListener("load", async () => {
    try {
      registro = await navigator.serviceWorker.register("/sw.js", { scope: "/" });
      const vigilar = (sw) => {
        if (!sw) return;
        sw.addEventListener("statechange", () => {
          if (sw.state === "installed" && navigator.serviceWorker.controller) {
            hayActualizacion = true;
            avisar();
          }
        });
      };
      if (registro.waiting && navigator.serviceWorker.controller) {
        hayActualizacion = true;
        avisar();
      }
      registro.addEventListener("updatefound", () => vigilar(registro.installing));
      // Al volver a la app, comprueba si hay versión nueva.
      document.addEventListener("visibilitychange", () => {
        if (document.visibilityState === "visible") registro.update().catch(() => {});
      });
    } catch (e) {
      console.warn("No se pudo registrar el service worker", e);
    }
  });

  let recargando = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (recargando || !hayActualizacion) return;
    recargando = true;
    location.reload();
  });
}

export function useActualizacion() {
  const disponible = useSyncExternalStore(
    (fn) => (oyentes.add(fn), () => oyentes.delete(fn)),
    () => hayActualizacion
  );
  const aplicar = () => registro?.waiting?.postMessage({ tipo: "activar" });
  return { disponible, aplicar };
}

// ---------- Instalación ----------

let eventoInstalar = null;
window.addEventListener("beforeinstallprompt", (e) => {
  e.preventDefault(); // mostramos nuestro propio botón
  eventoInstalar = e;
  avisar();
});
window.addEventListener("appinstalled", () => {
  eventoInstalar = null;
  avisar();
});

export const esStandalone = () =>
  window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;

const esIOS = () =>
  /iphone|ipad|ipod/i.test(navigator.userAgent) ||
  (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);

/** Estado del botón "Instalar app": { modo: "instalada" | "boton" | "ios" | "no-disponible", instalar } */
export function useInstalacion() {
  const hayEvento = useSyncExternalStore(
    (fn) => (oyentes.add(fn), () => oyentes.delete(fn)),
    () => Boolean(eventoInstalar)
  );
  let modo = "no-disponible";
  if (esStandalone()) modo = "instalada";
  else if (hayEvento) modo = "boton";
  else if (esIOS()) modo = "ios";

  const instalar = async () => {
    if (!eventoInstalar) return;
    eventoInstalar.prompt();
    await eventoInstalar.userChoice.catch(() => null);
    eventoInstalar = null;
    avisar();
  };
  return { modo, instalar };
}

// ---------- Conexión ----------

export function useEnLinea() {
  return useSyncExternalStore(
    (fn) => {
      window.addEventListener("online", fn);
      window.addEventListener("offline", fn);
      return () => {
        window.removeEventListener("online", fn);
        window.removeEventListener("offline", fn);
      };
    },
    () => navigator.onLine
  );
}

// ---------- Documentos sin conexión ----------

const RE_CONTENIDO = /\/v1\.0\/drives\/([^/]+)\/items\/([^/]+)\/content$/;

/**
 * Lista los documentos que el service worker guardó al abrirlos (más reciente primero).
 * El nombre sale de la última respuesta de metadatos de Graph guardada para ese archivo.
 */
export async function listarDocumentosGuardados() {
  if (!("caches" in window)) return [];
  const [docs, graph] = await Promise.all([
    caches.open(CACHE_DOCUMENTOS),
    caches.open(CACHE_GRAPH),
  ]);
  const clavesGraph = await graph.keys();
  const claves = await docs.keys();
  const lista = await Promise.all(
    claves.map(async (req) => {
      const m = new URL(req.url).pathname.match(RE_CONTENIDO);
      if (!m) return null;
      const [, driveId, itemId] = m;
      const res = await docs.match(req);
      const meta = await buscarMetadatos(graph, clavesGraph, driveId, itemId);
      return {
        clave: req.url,
        driveId: decodeURIComponent(driveId),
        itemId: decodeURIComponent(itemId),
        nombre: meta?.name || "Documento sin nombre",
        tipo: res?.headers.get("content-type") || "",
        bytes: Number(res?.headers.get("content-length") || 0),
        guardado: res?.headers.get("x-absolute-guardado") || null,
        url: `${VISOR_URL}?drive=${driveId}&item=${itemId}`,
      };
    })
  );
  return lista.filter(Boolean).reverse();
}

async function buscarMetadatos(cache, claves, driveId, itemId) {
  const prefijo = `/v1.0/drives/${driveId}/items/${itemId}`;
  const req = claves.find((k) => new URL(k.url).pathname === prefijo);
  if (!req) return null;
  try {
    return await (await cache.match(req)).json();
  } catch {
    return null;
  }
}

export async function quitarDocumento(clave) {
  const docs = await caches.open(CACHE_DOCUMENTOS);
  await docs.delete(clave);
}

/** Borra documentos y respuestas de Graph guardadas (al cerrar sesión). */
export async function borrarDatosSinConexion() {
  if (!("caches" in window)) return;
  await Promise.all([CACHE_DOCUMENTOS, CACHE_GRAPH, CACHE_VISOR].map((c) => caches.delete(c)));
}

export async function espacioUsado() {
  if (!navigator.storage?.estimate) return null;
  const { usage, quota } = await navigator.storage.estimate();
  return { usado: usage || 0, cuota: quota || 0 };
}

/** Pide al navegador que no borre los datos guardados si falta espacio. */
export function pedirAlmacenamientoPersistente() {
  navigator.storage?.persist?.().catch(() => {});
}

export function useDocumentosGuardados() {
  const [estado, setEstado] = useState({ cargando: true, lista: [] });
  const recargar = () =>
    listarDocumentosGuardados()
      .then((lista) => setEstado({ cargando: false, lista }))
      .catch(() => setEstado({ cargando: false, lista: [] }));
  useEffect(() => {
    recargar();
  }, []);
  return { ...estado, recargar };
}

export function formatoBytes(n) {
  if (!n) return "";
  const u = ["B", "KB", "MB", "GB"];
  let i = 0;
  while (n >= 1024 && i < u.length - 1) {
    n /= 1024;
    i++;
  }
  return `${n.toFixed(i ? 1 : 0)} ${u[i]}`;
}
