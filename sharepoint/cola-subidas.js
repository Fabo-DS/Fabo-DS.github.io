// Cola de lo que se agrega sin señal (carpetas y fotos) para subirlo a SharePoint al volver la conexión.
//
// Cada elemento queda en IndexedDB (las fotos como Blob, sobreviven a cerrar la app o reiniciar el
// equipo) con un id local "local-…". Una carpeta pendiente se puede abrir y recibir fotos: sus hijos
// guardan el id local del padre y, al crearse la carpeta en SharePoint, pasan al id real.
//
//   agregar({ tipo: "carpeta"|"archivo", driveId, parentId, nombre, blob?, usuario, proyecto })
//   todos()                      → elementos en orden de creación
//   quitar(id)                   → descarta uno (y lo que esté dentro, si es carpeta)
//   sincronizar(lib, { usuario, onSubido }) → sube en orden; se detiene si se corta la señal
//   idReal(id)                   → id de SharePoint de una carpeta local ya subida (o el mismo id)
//   alCambiar(fn)                → aviso cuando cambia la cola (también desde otras pestañas)

const DB = "absolute-cola-subidas", STORE = "pendientes", MAPA = "explorador.ids-locales";
export const esLocal = (id) => typeof id === "string" && id.startsWith("local-");

let dbp = null;
function db() {
  dbp ||= new Promise((res, rej) => {
    const r = indexedDB.open(DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE, { keyPath: "id" });
    r.onsuccess = () => res(r.result);
    r.onerror = () => { dbp = null; rej(r.error); };
  });
  return dbp;
}
async function tx(modo, fn) {
  const d = await db();
  return new Promise((res, rej) => {
    const t = d.transaction(STORE, modo), st = t.objectStore(STORE);
    const r = fn(st); // si devuelve una petición, se entrega su resultado
    t.oncomplete = () => res(r instanceof IDBRequest ? r.result : undefined);
    t.onerror = t.onabort = () => rej(t.error || new Error("No se pudo guardar en el equipo"));
  });
}

// ---------- avisos de cambio ----------
const oyentes = new Set();
const canal = typeof BroadcastChannel !== "undefined" ? new BroadcastChannel("absolute-cola-subidas") : null;
canal?.addEventListener("message", () => oyentes.forEach((f) => f()));
function avisar() { oyentes.forEach((f) => f()); canal?.postMessage("cambio"); }
export function alCambiar(fn) { oyentes.add(fn); return () => oyentes.delete(fn); }

// ---------- operaciones ----------
const nuevoId = () => "local-" + (crypto.randomUUID?.() || Date.now().toString(36) + Math.random().toString(36).slice(2));

export async function agregar(e) {
  const el = {
    id: nuevoId(), tipo: e.tipo, driveId: e.driveId, parentId: e.parentId ?? null, nombre: e.nombre,
    blob: e.blob || null, mime: e.blob?.type || "", tam: e.blob?.size || 0,
    usuario: (e.usuario || "").toLowerCase(), autor: e.autor || "", proyecto: e.proyecto || "",
    creado: new Date().toISOString(), error: "",
  };
  await tx("readwrite", (st) => st.put(el));
  avisar();
  return el;
}

export async function todos() {
  try {
    const xs = await tx("readonly", (st) => st.getAll());
    return (xs || []).sort((a, b) => a.creado.localeCompare(b.creado));
  } catch { return []; }
}

export async function quitar(id) {
  const xs = await todos();
  const fuera = new Set([id]);
  for (let cambio = true; cambio;) { // lo que está dentro de una carpeta descartada también se descarta
    cambio = false;
    for (const x of xs) if (!fuera.has(x.id) && fuera.has(x.parentId)) { fuera.add(x.id); cambio = true; }
  }
  await tx("readwrite", (st) => { for (const k of fuera) st.delete(k); });
  avisar();
}

// Carpetas locales ya creadas en SharePoint: id local → id real (para rutas abiertas o en la URL).
function leerMapa() { try { return JSON.parse(localStorage.getItem(MAPA)) || {}; } catch { return {}; } }
function anotarMapa(local, real) {
  const m = leerMapa(); m[local] = real;
  const ks = Object.keys(m); if (ks.length > 200) delete m[ks[0]];
  try { localStorage.setItem(MAPA, JSON.stringify(m)); } catch { /* sin almacenamiento */ }
}
export const idReal = (id) => (esLocal(id) && leerMapa()[id]) || id;

// Error de red (reintentar más tarde) o de SharePoint (queda marcado en el elemento).
const esDeRed = (e) => e?.offline || e instanceof TypeError || e?.status === 429 || e?.status >= 500 || !navigator.onLine;

let enCurso = null;
// Sube la cola en orden. Sólo lo agregado por `usuario` (otra cuenta en el mismo equipo espera la suya).
// Devuelve { subidos, errores, ids: Map(local → real), pendientes }.
export function sincronizar(lib, { usuario = "", onSubido = () => {}, onProgreso = () => {} } = {}) {
  if (enCurso) return enCurso;
  const correr = async () => {
    const r = { subidos: 0, errores: 0, ids: new Map(), pendientes: 0 };
    const yo = usuario.toLowerCase();
    const xs = (await todos()).filter((x) => !yo || !x.usuario || x.usuario === yo);
    const total = xs.length;
    for (const x of xs) {
      if (!navigator.onLine) break;
      const padre = r.ids.get(x.parentId) || idReal(x.parentId);
      if (esLocal(padre)) { r.pendientes++; continue; } // su carpeta aún no se pudo crear
      onProgreso({ hechos: r.subidos, total, nombre: x.nombre });
      try {
        let hecho;
        if (x.tipo === "carpeta") {
          hecho = await lib.createFolderIn(x.driveId, padre, x.nombre);
          r.ids.set(x.id, hecho.id);
          anotarMapa(x.id, hecho.id);
        } else {
          const f = new File([x.blob], x.nombre, { type: x.mime || x.blob?.type || "application/octet-stream" });
          hecho = await lib.uploadTo(x.driveId, padre, f);
        }
        await tx("readwrite", (st) => st.delete(x.id));
        r.subidos++;
        try { onSubido(x, hecho); } catch { /* sólo métricas */ }
      } catch (e) {
        if (esDeRed(e)) { r.pendientes += 1; break; }
        r.errores++;
        const msg = e.status === 403 ? "Sin permiso para agregar en esta carpeta"
          : e.status === 404 ? "La carpeta de destino ya no existe en SharePoint" : e.message;
        await tx("readwrite", (st) => st.put({ ...x, error: msg }));
      }
    }
    r.pendientes = (await todos()).length;
    avisar();
    return r;
  };
  // Con varias pestañas abiertas, sólo una sube (evita duplicados).
  const conCandado = navigator.locks?.request
    ? navigator.locks.request("absolute-cola-subidas", { ifAvailable: true }, (lock) => (lock ? correr() : { subidos: 0, errores: 0, ids: new Map(), pendientes: -1 }))
    : correr();
  enCurso = Promise.resolve(conCandado).finally(() => { enCurso = null; });
  return enCurso;
}

// Quita la marca de error para volver a intentarlo.
export async function reintentar() {
  const xs = await todos();
  await tx("readwrite", (st) => { for (const x of xs) if (x.error) st.put({ ...x, error: "" }); });
  avisar();
}
