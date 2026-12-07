// Visor PDF con comentarios — Absolute (v2)
// PDF.js para mostrar el documento; comentarios en una lista de SharePoint
// (vía Microsoft Graph) o, sin configuración, en el navegador (modo local).
// v2: respuestas en hilo, resaltado de áreas, comentarios por versión del
// documento y copia en caché para abrir sin conexión (app móvil).
import * as pdfjsLib from "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs";
import { preguntarDescarga, deVersion, pdfConComentarios, nombreConComentarios, trazoSuave } from "../compartido/pdf-comentarios.js";
pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs";

const $ = (id) => document.getElementById(id);
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["Sites.ReadWrite.All"];          // leer/escribir ítems y archivos
const SCOPES_MANAGE = ["Sites.Manage.All"];      // solo para crear la lista o sus columnas
const TOKEN_TIMEOUT_MS = 8000;

// embed=1: el visor va dentro de la vista previa del explorador ("Ver"). Muestra el
// documento con sus comentarios, sin cabecera de navegación ni redirecciones de login.
const EMBED = new URLSearchParams(location.search).has("embed");
if (EMBED) document.documentElement.classList.add("embed");
// trabajo=1: iframe oculto que guarda PDF y comentarios o envía la cola (ver startWorker).
const WORKER = new URLSearchParams(location.search).has("trabajo") && window.parent !== window;
const newId = () => crypto.randomUUID?.() || Date.now().toString(36) + Math.random().toString(36).slice(2);
const safe = (fn, fallback = null) => { try { return fn(); } catch { return fallback; } };

// ---------- Configuración ----------
// Si existe ../config/auth.js (config compartida de la plataforma), sus valores
// de Entra ID tienen prioridad sobre los de config.js.
async function loadSharedAuthConfig() {
  await new Promise((resolve) => {
    const s = document.createElement("script");
    s.src = "../config/auth.js";
    s.onload = s.onerror = resolve;
    document.head.appendChild(s);
  });
  const shared = window.ABSOLUTE_AUTH_CONFIG || {};
  const cfg = { ...window.VISOR_CONFIG };
  if (shared.clientId) cfg.clientId = shared.clientId;
  if (shared.tenantId) cfg.tenantId = shared.tenantId;
  cfg.authority = shared.authority || `https://login.microsoftonline.com/${cfg.tenantId || "organizations"}`;
  return cfg;
}

// ---------- Autenticación (MSAL, flujo por redirección) ----------
function withTimeout(promise, ms, msg) {
  return Promise.race([promise, new Promise((_, rej) => setTimeout(() => rej(new Error(msg)), ms))]);
}

const auth = {
  msal: null,
  account: null,
  async init(cfg) {
    if (window.AbsoluteAuth) {                 // si la plataforma ya expone su login, se reutiliza
      this.account = window.AbsoluteAuth.getAccount();
      return;
    }
    if (!cfg.clientId || !window.msal) return;
    this.msal = new msal.PublicClientApplication({
      auth: { clientId: cfg.clientId, authority: cfg.authority, redirectUri: cfg.redirectUri },
      cache: { cacheLocation: "localStorage" }, // compartido con las demás páginas del sitio
    });
    await this.msal.initialize();
    const res = await this.msal.handleRedirectPromise();
    this.account = res?.account || this.msal.getActiveAccount() || this.msal.getAllAccounts()[0] || null;
    if (this.account) this.msal.setActiveAccount(this.account);
  },
  get enabled() { return !!(window.AbsoluteAuth || this.msal); },
  login() {
    if (window.AbsoluteAuth) return window.AbsoluteAuth.login();
    safe(() => sessionStorage.setItem("visor.return", location.search));
    return this.msal.loginRedirect({ scopes: SCOPES });
  },
  logout() {
    if (window.AbsoluteAuth) return window.AbsoluteAuth.logout();
    return this.msal.logoutRedirect({ account: this.account });
  },
  // interactive=false nunca redirige: sirve para intentar y, si falla, usar la caché.
  async token(scopes = SCOPES, { interactive = !EMBED } = {}) {
    if (WORKER) interactive = false;  // un iframe oculto nunca debe redirigir al login
    if (!navigator.onLine) { const e = new Error("Sin conexión"); e.offline = true; throw e; }
    if (window.AbsoluteAuth) {
      return withTimeout(window.AbsoluteAuth.getToken(scopes), TOKEN_TIMEOUT_MS, "No se pudo obtener el token");
    }
    try {
      const r = await withTimeout(this.msal.acquireTokenSilent({ scopes, account: this.account, redirectUri: location.origin + "/plataforma/" }),
        TOKEN_TIMEOUT_MS, "No se pudo obtener el token");
      return r.accessToken;
    } catch (e) {
      if (!interactive || !navigator.onLine) { e.noToken = true; throw e; }
      safe(() => sessionStorage.setItem("visor.return", location.search));
      await this.msal.acquireTokenRedirect({ scopes, account: this.account });
      throw e;
    }
  },
};

async function graph(path, { method = "GET", body, scopes, headers = {}, raw = false, interactive = true } = {}) {
  const token = await auth.token(scopes, { interactive });
  const res = await fetch(path.startsWith("http") ? path : GRAPH + path, {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(body ? { "Content-Type": "application/json" } : {}),
      ...headers,
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  if (!res.ok) {
    let msg = `${res.status} ${res.statusText}`;
    try { msg = (await res.json()).error?.message || msg; } catch {}
    const err = new Error(msg); err.status = res.status; throw err;
  }
  if (raw) return res;
  return res.status === 204 ? null : res.json();
}

// Lee la respuesta por partes para mostrar el avance real de la descarga.
async function readWithProgress(res, knownSize, onProgress) {
  const total = +res.headers.get("content-length") || knownSize || 0;
  if (!res.body?.getReader) return new Uint8Array(await res.arrayBuffer());
  const reader = res.body.getReader(), parts = [];
  let got = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    parts.push(value); got += value.length;
    onProgress?.(got, total);
  }
  const out = new Uint8Array(got);
  let o = 0; for (const p of parts) { out.set(p, o); o += p.length; }
  return out;
}

// ---------- Animación de carga (logo) ----------
// Mientras se pide un documento se ve el logo formándose en vez de "Abre un PDF para empezar".
const loader = {
  ui: null,
  get el() { return $("loader"); },
  show(text) {
    if (!window.AbsoluteLogoCarga) return;
    const el = this.el;
    this.ui = this.ui || window.__visorCarga || window.AbsoluteLogoCarga.crear(el);
    window.__visorCarga = this.ui;
    el.classList.remove("sale"); el.hidden = false;
    $("emptyState").hidden = true;
    $("viewer").scrollTop = 0;
    this.ui.reiniciar().texto(text || "Abriendo documento…").progreso(null);
  },
  // La descarga es el 90 % de la barra; abrir y dibujar la primera página, el resto.
  bytes(got, total) {
    if (!this.ui) return;
    const kb = (total || got) < 1048576;
    const fmt = (n) => (n / (kb ? 1024 : 1048576)).toLocaleString("es", { maximumFractionDigits: kb ? 0 : 1 });
    const u = kb ? "KB" : "MB";
    if (total > 0) this.ui.progreso(0.9 * Math.min(1, got / total), `${fmt(got)} de ${fmt(total)} ${u} · ${Math.round(100 * got / total)} %`);
    else this.ui.progreso(null, got ? `${fmt(got)} ${u}` : "");
  },
  step(text, v) { this.ui?.texto(text); if (v != null) this.ui?.progreso(v); },
  async done() {
    if (!this.ui || this.el.hidden) return;
    await this.ui.listo();
    this.el.classList.add("sale");
    setTimeout(() => { if (this.el.classList.contains("sale")) this.el.hidden = true; }, 260);
  },
  // Error: queda el logo apagado con el mensaje (si no había un documento abierto).
  fail(msg) {
    if (!this.ui || this.el.hidden) return;
    if (state.doc) { this.el.hidden = true; return; }
    this.ui.error(msg);
  },
};

// ---------- Caché sin conexión ----------
// Guarda el PDF y sus comentarios en Cache Storage (o en memoria si no hay),
// para que la app móvil pueda abrir la última copia sin red ni token.
const offline = {
  NAME: "visor-pdf-docs-v1",
  key: (kind, id) => new URL(`./__cache/${kind}/${encodeURIComponent(id)}`, location.href).href,
  async put(kind, id, body, meta = {}) {
    if (!("caches" in window)) return;
    try {
      const c = await caches.open(this.NAME);
      await c.put(this.key(kind, id), new Response(body, {
        headers: { "x-meta": encodeURIComponent(JSON.stringify({ ...meta, cachedAt: new Date().toISOString() })) },
      }));
    } catch (e) { console.warn("No se pudo guardar en caché", e); }
  },
  async get(kind, id) {
    if (!("caches" in window)) return null;
    try {
      const c = await caches.open(this.NAME);
      const r = await c.match(this.key(kind, id));
      if (!r) return null;
      const meta = JSON.parse(decodeURIComponent(r.headers.get("x-meta") || "%7B%7D"));
      return { meta, res: r };
    } catch { return null; }
  },
};

// ---------- Almacenes de comentarios ----------
// Forma común de un comentario:
// { id, docId, docName, version, parentId, page, x, y, w, h, text, status, author, created }
// x, y, w, h son fracciones (0–1) de la página, así no dependen del zoom.
// w/h > 0 indica un área resaltada; si no, es un marcador puntual.
// parentId indica que es una respuesta (no tiene posición propia).

// Trazo: [[x,y],…] o, con color o grosor elegidos, {"c":"#rrggbb","w":grosor,"p":[[x,y],…]}.
// Cuadro de texto: {"c":"#rrggbb","fs":tamaño} (tamaño de letra en milésimas del ancho de la página).
function parseTrazo(t) {
  const v = safe(() => JSON.parse(t || "null"));
  if (v && !Array.isArray(v)) return {
    points: v.p || null, color: /^#[0-9a-f]{6}$/i.test(v.c || "") ? v.c : null,
    width: Number.isFinite(+v.w) && +v.w > 0 && +v.w <= 100 ? +v.w : null,
    fontSize: Number.isFinite(+v.fs) && +v.fs > 0 && +v.fs <= 300 ? +v.fs : null,
  };
  return { points: v, color: null, width: null, fontSize: null };
}
function trazoJSON(c) {
  const extra = { ...(c.color ? { c: c.color } : {}), ...(c.width ? { w: c.width } : {}), ...(c.fontSize ? { fs: c.fontSize } : {}) };
  if (!Object.keys(extra).length) return c.points ? JSON.stringify(c.points) : null;
  return JSON.stringify({ ...extra, ...(c.points ? { p: c.points } : {}) });
}

class LocalStore {
  constructor() { this.kind = "local"; this.mem = []; }
  _all() { return safe(() => JSON.parse(localStorage.getItem("visor.comments") || "null"), null) || this.mem; }
  _save(a) { this.mem = a; safe(() => localStorage.setItem("visor.comments", JSON.stringify(a))); }
  async list(docId) { return this._all().filter((c) => c.docId === docId); }
  async add(c) {
    const item = { ...c, id: newId(), author: auth.account?.name || "Yo (local)", created: new Date().toISOString() };
    this._save([...this._all(), item]); return item;
  }
  async update(id, patch) {
    const a = this._all(); const i = a.findIndex((c) => c.id === id);
    a[i] = { ...a[i], ...patch }; this._save(a); return a[i];
  }
  async remove(id) { this._save(this._all().filter((c) => c.id !== id)); }
}

// Columnas de la lista de SharePoint (nombres internos).
// SUPUESTO: este esquema es una propuesta; se puede ajustar.
const SP_COLUMNS = [
  { name: "DocumentoId", text: {}, indexed: true },
  { name: "DocumentoNombre", text: {} },
  { name: "Pagina", number: {} },
  { name: "PosX", number: {} },
  { name: "PosY", number: {} },
  { name: "Comentario", text: { allowMultipleLines: true } },
  { name: "Estado", choice: { choices: ["Abierto", "Resuelto"] }, defaultValue: { value: "Abierto" } },
  // v2
  { name: "Ancho", number: {} },
  { name: "Alto", number: {} },
  { name: "ComentarioPadreId", text: {} },
  { name: "VersionDocumento", text: {} },
  // v3: formas de dibujo
  { name: "Forma", text: {} },
  { name: "Trazo", text: { allowMultipleLines: true } },
];

class SharePointStore {
  constructor(cfg) {
    this.kind = "sharepoint"; this.cfg = cfg;
    this.siteId = null; this.listId = null; this.columns = null;
  }
  async site() {
    if (!this.siteId) {
      const path = (this.cfg.sitePath || "").replace(/\/$/, "");
      const s = await graph(path ? `/sites/${this.cfg.siteHostname}:${path}` : `/sites/${this.cfg.siteHostname}`, { interactive: false });
      this.siteId = s.id;
    }
    return this.siteId;
  }
  async list_() {
    if (this.listId) return this.listId;
    const siteId = await this.site();
    const name = this.cfg.commentsListName.replace(/'/g, "''");
    const r = await graph(`/sites/${siteId}/lists?$filter=displayName eq '${name}'&$select=id,displayName`, { interactive: false });
    if (!r.value?.length) {
      // Graph sólo lista lo que el usuario puede ver: sin permiso en la lista, parece que no existiera.
      const err = new Error(`No se encontró la lista "${this.cfg.commentsListName}" o no tienes permiso para verla. ` +
        `Si eres administrador, créala; si no, pide al administrador que proteja "Gestión documental" en Gestión de usuarios › Acceso en SharePoint.`);
      err.code = "noList"; throw err;
    }
    this.listId = r.value[0].id;
    const cols = await graph(`/sites/${siteId}/lists/${this.listId}/columns?$select=name`, { interactive: false });
    this.columns = new Set(cols.value.map((c) => c.name));
    return this.listId;
  }
  missingColumns() { return this.columns ? SP_COLUMNS.filter((c) => !this.columns.has(c.name)) : []; }
  async addMissingColumns() {
    const siteId = await this.site(); const listId = await this.list_();
    for (const col of this.missingColumns()) {
      await graph(`/sites/${siteId}/lists/${listId}/columns`, { method: "POST", scopes: SCOPES_MANAGE, body: col });
      this.columns.add(col.name);
    }
  }
  async createList() {
    const siteId = await this.site();
    const l = await graph(`/sites/${siteId}/lists`, {
      method: "POST", scopes: SCOPES_MANAGE,
      body: { displayName: this.cfg.commentsListName, columns: SP_COLUMNS, list: { template: "genericList" } },
    });
    this.listId = l.id; this.columns = new Set(SP_COLUMNS.map((c) => c.name));
  }
  _map(it) {
    const f = it.fields || {};
    return {
      id: it.id, docId: f.DocumentoId, docName: f.DocumentoNombre,
      version: f.VersionDocumento || null, parentId: f.ComentarioPadreId || null,
      page: f.Pagina, x: f.PosX, y: f.PosY, w: f.Ancho || 0, h: f.Alto || 0,
      shape: f.Forma || null, ...parseTrazo(f.Trazo),
      text: f.Comentario, status: f.Estado || "Abierto",
      author: it.createdBy?.user?.displayName || "", created: it.createdDateTime, modified: it.lastModifiedDateTime,
    };
  }
  // Solo envía las columnas que existen, así una lista de la v1 sigue funcionando.
  _fields(obj) {
    const out = {};
    for (const [k, v] of Object.entries(obj)) if (v != null && (k === "Title" || !this.columns || this.columns.has(k))) out[k] = v;
    return out;
  }
  async list(docId) {
    const siteId = await this.site(); const listId = await this.list_();
    const id = docId.replace(/'/g, "''");
    let url = `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=500&$filter=fields/DocumentoId eq '${id}'`;
    const out = [];
    while (url) {
      // DocumentoId se crea indexada; el header cubre listas creadas a mano sin índice.
      const r = await graph(url, { interactive: false, headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" } });
      out.push(...r.value.map((it) => this._map(it)));
      url = r["@odata.nextLink"];
    }
    return out;
  }
  async add(c) {
    const siteId = await this.site(); const listId = await this.list_();
    if (c.parentId && !this.columns.has("ComentarioPadreId")) {
      const e = new Error("La lista no tiene la columna para respuestas."); e.code = "missingColumns"; throw e;
    }
    const it = await graph(`/sites/${siteId}/lists/${listId}/items`, {
      method: "POST",
      body: { fields: this._fields({
        Title: c.text.slice(0, 80), DocumentoId: c.docId, DocumentoNombre: c.docName,
        Pagina: c.page, PosX: c.x, PosY: c.y, Ancho: c.w || null, Alto: c.h || null,
        Forma: c.shape && c.shape !== "pin" ? c.shape : null, Trazo: trazoJSON(c),
        Comentario: c.text, Estado: "Abierto", ComentarioPadreId: c.parentId, VersionDocumento: c.version,
      }) },
    });
    return this._map(it);
  }
  async update(id, patch) {
    const siteId = await this.site(); const listId = await this.list_();
    const fields = {};
    if (patch.status) fields.Estado = patch.status;
    if (patch.text != null) { fields.Comentario = patch.text; fields.Title = patch.text.slice(0, 80); }
    if ("color" in patch || "fontSize" in patch) fields.Trazo = trazoJSON(patch);
    await graph(`/sites/${siteId}/lists/${listId}/items/${id}/fields`, { method: "PATCH", body: fields });
  }
  async remove(id) {
    const siteId = await this.site(); const listId = await this.list_();
    await graph(`/sites/${siteId}/lists/${listId}/items/${id}`, { method: "DELETE" });
  }
  // --- Documentos de la biblioteca ---
  async drive() {
    const siteId = await this.site();
    if (!this.cfg.libraryName) return graph(`/sites/${siteId}/drive`);
    const r = await graph(`/sites/${siteId}/drives`);
    const d = r.value.find((x) => x.name === this.cfg.libraryName);
    if (!d) throw new Error(`No existe la biblioteca "${this.cfg.libraryName}".`);
    return d;
  }
  async children(driveId, itemId) {
    const p = itemId ? `/drives/${driveId}/items/${itemId}/children` : `/drives/${driveId}/root/children`;
    const r = await graph(`${p}?$select=id,name,folder,file,size,lastModifiedDateTime,parentReference&$top=200`);
    return r.value;
  }
  // Versiones del archivo, de la más reciente a la más antigua. ids tipo "3.0".
  async versions(driveId, itemId) {
    try {
      const r = await graph(`/drives/${driveId}/items/${itemId}/versions?$select=id,lastModifiedDateTime,lastModifiedBy`, { interactive: false });
      return r.value.sort((a, b) => parseFloat(b.id) - parseFloat(a.id));
    } catch { return []; }   // bibliotecas sin control de versiones
  }
  // onProgress(recibidos, total, meta) se llama mientras llega el archivo (total puede ser 0 si no se sabe).
  async download(driveId, itemId, versionId, onProgress) {
    const meta = await graph(`/drives/${driveId}/items/${itemId}?$select=id,name,size,webUrl,lastModifiedDateTime`, { interactive: false });
    onProgress?.(0, versionId ? 0 : meta.size || 0, meta);
    const path = versionId
      ? `/drives/${driveId}/items/${itemId}/versions/${versionId}/content`
      : `/drives/${driveId}/items/${itemId}/content`;
    const res = await graph(path, { raw: true, interactive: false });
    return { meta, data: await readWithProgress(res, versionId ? 0 : meta.size, (r, t) => onProgress?.(r, t, meta)) };
  }
}

// ---------- Comentarios sin conexión ----------
// Sin red (o con la sesión caducada) los comentarios no se pierden: quedan en una cola
// en el equipo (localStorage "visor.pendientes") y se envían a SharePoint, en el mismo
// orden, cuando vuelve la señal. Mientras tanto se ven en el documento marcados como
// "Por enviar". La cola la vacía este visor (abierto o en un iframe oculto del explorador).
const OUTBOX_KEY = "visor.pendientes";
const IDMAP_KEY = "visor.pendientes.ids";   // id local -> id real ya enviado
const isLocalId = (id) => String(id).startsWith("local-");
// Error de red o de sesión: se puede reintentar más tarde.
const retryable = (e) => !!(e && (e.offline || e.noToken || e instanceof TypeError || !navigator.onLine ||
  /token|network|fetch|conexi/i.test(e.message || "")));

const outbox = {
  read: () => safe(() => JSON.parse(localStorage.getItem(OUTBOX_KEY) || "[]"), []) || [],
  write(a) { safe(() => localStorage.setItem(OUTBOX_KEY, JSON.stringify(a))); this.changed(); },
  ids: () => safe(() => JSON.parse(localStorage.getItem(IDMAP_KEY) || "{}"), {}) || {},
  saveIds(m) { safe(() => localStorage.setItem(IDMAP_KEY, JSON.stringify(m))); },
  count(docId) { return this.read().filter((o) => !docId || o.docId === docId).length; },
  push(op) { this.write([...this.read(), { ...op, oid: newId(), at: new Date().toISOString() }]); },
  changed() {
    safe(() => new BroadcastChannel("absolute-sin-conexion").postMessage("pendientes"));
    if (typeof renderPendingBadge === "function") renderPendingBadge();
  },
  // Aplica la cola sobre la lista que vino de SharePoint (o de la copia guardada).
  merge(docId, list) {
    let out = list.map((c) => ({ ...c }));
    for (const op of this.read().filter((o) => o.docId === docId)) {
      if (op.op === "add") { if (!out.some((c) => c.id === op.data.id)) out.push({ ...op.data, pending: true }); }
      else if (op.op === "update") out = out.map((c) => c.id === op.cid ? { ...c, ...op.patch, pending: true } : c);
      else if (op.op === "remove") out = out.filter((c) => c.id !== op.cid && c.parentId !== op.cid);
    }
    return out;
  },
  syncing: null,
  // Envía la cola. Para en el primer error de red; descarta lo que SharePoint ya no acepta
  // (p. ej. un comentario borrado por otra persona). Devuelve cuántos quedan.
  sync(store) {
    if (this.syncing) return this.syncing;
    this.syncing = (async () => {
      if (!(store instanceof SyncStore) || !navigator.onLine) return this.count();
      const ids = this.ids();
      let ops = this.read(), sent = 0;
      while (ops.length) {
        const op = ops[0];
        try {
          if (op.op === "add") {
            const parentId = op.data.parentId && (ids[op.data.parentId] || op.data.parentId);
            if (isLocalId(parentId)) throw Object.assign(new Error("Falta enviar el comentario original"), { skip: true });
            const saved = await store.sp.add({ ...op.data, parentId });
            ids[op.data.id] = saved.id; this.saveIds(ids);
          } else {
            const cid = ids[op.cid] || op.cid;
            if (op.op === "update") await store.sp.update(cid, op.patch);
            else await store.sp.remove(cid);
          }
          sent++;
        } catch (e) {
          if (retryable(e) && !e.skip) break;
          if (e.status !== 404) console.warn("Comentario descartado al sincronizar:", e.message, op);
        }
        ops = this.read().filter((o) => o.oid !== op.oid);
        this.write(ops);
      }
      if (sent) live.notify();
      return ops.length;
    })().finally(() => { this.syncing = null; });
    return this.syncing;
  },
};

// Envuelve el almacén de SharePoint: si no hay red, guarda en la cola y sigue funcionando.
class SyncStore {
  constructor(sp) { this.sp = sp; this.kind = "sharepoint"; }
  missingColumns() { return this.sp.missingColumns(); }
  addMissingColumns() { return this.sp.addMissingColumns(); }
  createList() { return this.sp.createList(); }
  drive() { return this.sp.drive(); }
  children(d, i) { return this.sp.children(d, i); }
  versions(d, i) { return this.sp.versions(d, i); }
  download(d, i, v, onProgress) { return this.sp.download(d, i, v, onProgress); }
  async list(docId) { return outbox.merge(docId, await this.sp.list(docId)); }
  async add(c) {
    if (navigator.onLine && !outbox.count()) {
      try { return await this.sp.add(c); } catch (e) { if (!retryable(e)) throw e; }
    }
    const data = { ...c, id: "local-" + newId(), author: auth.account?.name || "Yo", created: new Date().toISOString(), status: c.status || "Abierto" };
    outbox.push({ op: "add", docId: c.docId, data });
    return { ...data, pending: true };
  }
  async update(id, patch) {
    if (isLocalId(id)) {   // aún no enviado: se corrige el alta pendiente
      outbox.write(outbox.read().map((o) => o.op === "add" && o.data.id === id ? { ...o, data: { ...o.data, ...patch } } : o));
      return;
    }
    if (navigator.onLine && !outbox.count()) {
      try { return await this.sp.update(id, patch); } catch (e) { if (!retryable(e)) throw e; }
    }
    outbox.push({ op: "update", docId: state.doc?.id, cid: id, patch });
    const c = state.comments.find((x) => x.id === id);
    if (c) c.pending = true;
  }
  async remove(id) {
    if (isLocalId(id)) {   // nunca llegó a SharePoint: basta con sacarlo de la cola
      outbox.write(outbox.read().filter((o) => !(o.op === "add" && (o.data.id === id || o.data.parentId === id)) && o.cid !== id));
      return;
    }
    if (navigator.onLine && !outbox.count()) {
      try { return await this.sp.remove(id); } catch (e) { if (!retryable(e)) throw e; }
    }
    outbox.push({ op: "remove", docId: state.doc?.id, cid: id });
  }
}

// Al volver la señal: envía la cola y recarga los comentarios.
async function syncNow() {
  if (!outbox.count() || !navigator.onLine) return;
  const before = outbox.count();
  setStatus(`Enviando ${before} comentario(s) guardado(s) sin conexión…`);
  const left = await outbox.sync(state.store);
  if (left) setStatus(`Quedan ${left} comentario(s) por enviar. Se reintentará solo.`, "info");
  else setStatus(`Listo: ${before} comentario(s) enviados a SharePoint.`);
  if (state.doc) await loadComments();
}

function renderPendingBadge() {
  const el = $("pendingBadge"); if (!el) return;
  const n = outbox.count();
  el.hidden = !n;
  el.innerHTML = `${window.absIc("clock")} ${n} por enviar`;
  el.title = navigator.onLine ? "Se enviarán a SharePoint en unos segundos" : "Se enviarán a SharePoint cuando vuelva la señal";
}

// ---------- Estado ----------
const state = {
  savingInks: [],   // trazos de lápiz o destacador que se están guardando (se siguen viendo)
  cfg: null, store: null, pdf: null,
  // doc = { id, name, meta, version, latest, versions, drive, item, cached }
  doc: null,
  scale: 1.2, comments: [], selected: null, adding: false, pending: null,
  filter: "all", allVersions: true, readOnly: false, replyTo: null, tool: "pin",
};

function setStatus(msg, kind = "info", action) {
  const el = $("status");
  if (!msg) { el.hidden = true; return; }
  el.hidden = false; el.className = "status" + (kind === "err" ? " err" : "");
  el.textContent = msg;
  for (const a of [].concat(action || [])) {
    const b = document.createElement("button");
    b.className = "btn"; b.style.marginLeft = "8px"; b.textContent = a.label;
    b.onclick = a.run; el.appendChild(b);
  }
}

// ---------- Render del PDF ----------
let observer;
async function openPdf(data, doc) {
  state.pdf?.destroy();
  state.bytes = data.slice();   // PDF.js se queda con el buffer; copia para "Descargar"
  loader.step(`Preparando ${doc.name}…`, 0.95);
  state.pdf = await pdfjsLib.getDocument({ data }).promise;
  state.doc = doc;
  state.selected = null; state.replyTo = null;
  if (hist.docId !== doc.id) histReset();
  $("emptyState").hidden = true;
  $("docName").innerHTML = `<span class="dn">${esc(doc.name)}</span>${doc.version ? `<span class="dv">v${esc(doc.version)}</span>` : ""}`;
  $("docName").title = doc.name + (doc.version ? ` · v${doc.version}` : "");
  $("docMeta").textContent = `${state.pdf.numPages} páginas` + (doc.meta ? ` · ${doc.meta}` : "");
  $("pageCount").textContent = state.pdf.numPages;
  $("pageInput").max = state.pdf.numPages;
  document.title = `${doc.name} · Visor PDF`;
  renderVersionPicker();
  if (!EMBED) { moreItems = ["download"]; $("moreBtn").hidden = false; }
  await layoutPages();
  loader.done();
  await loadComments();
}

async function layoutPages() {
  const host = $("pages");
  host.innerHTML = "";
  observer?.disconnect();
  observer = new IntersectionObserver((entries) => {
    for (const e of entries) if (e.isIntersecting) renderPage(e.target);
  }, { root: $("viewer"), rootMargin: "400px" });
  // Ajusta la escala inicial al ancho disponible en pantallas pequeñas.
  const first = await state.pdf.getPage(1);
  const avail = $("viewer").clientWidth - 32;
  const base = first.getViewport({ scale: 1 });
  if (base.width * state.scale > avail && avail > 200) state.scale = avail / base.width;
  updateZoomLabel();
  for (let n = 1; n <= state.pdf.numPages; n++) {
    const page = n === 1 ? first : await state.pdf.getPage(n);
    const vp = page.getViewport({ scale: state.scale });
    const div = document.createElement("div");
    div.className = "page"; div.dataset.page = n;
    div.style.width = vp.width + "px"; div.style.height = vp.height + "px";
    div.dataset.aspect = vp.height / vp.width;
    div.dataset.bw = vp.width / state.scale; div.dataset.bh = vp.height / state.scale;
    div.innerHTML = `<span class="num">${n}</span><svg class="shapes" viewBox="0 0 1000 ${Math.round(1000 * vp.height / vp.width)}" preserveAspectRatio="none" aria-hidden="true"></svg>`;
    div.addEventListener("pointerdown", onPagePointerDown);
    host.appendChild(div);
    observer.observe(div);
  }
  drawMarks();
}

async function renderPage(div) {
  if (div.dataset.rendered === String(state.scale)) return;
  div.dataset.rendered = String(state.scale);
  const page = await state.pdf.getPage(+div.dataset.page);
  const vp = page.getViewport({ scale: state.scale });
  const ratio = window.devicePixelRatio || 1;
  const canvas = document.createElement("canvas");
  canvas.width = Math.floor(vp.width * ratio); canvas.height = Math.floor(vp.height * ratio);
  // Ocupa toda la página: durante un zoom se estira hasta que se vuelve a dibujar nítida.
  canvas.style.width = "100%"; canvas.style.height = "100%";
  await page.render({
    canvasContext: canvas.getContext("2d"), viewport: vp,
    transform: ratio !== 1 ? [ratio, 0, 0, ratio, 0, 0] : null,
  }).promise;
  div.querySelector("canvas")?.remove();
  div.prepend(canvas);
}

// Zoom del documento. anchor = punto de pantalla que queda fijo (bajo el dedo o el ratón);
// sin anchor, el centro del visor. Ajusta el tamaño al instante y redibuja al terminar.
let zoomRenderT;
function setZoom(s, anchor) {
  if (!state.pdf) return;
  const ns = Math.min(4, Math.max(0.3, s));
  if (Math.abs(ns - state.scale) < 1e-4) return;
  const viewer = $("viewer");
  const pages = [...document.querySelectorAll(".page")];
  if (!pages.length) return;
  const vr = viewer.getBoundingClientRect();
  const ax = anchor?.x ?? vr.left + vr.width / 2, ay = anchor?.y ?? vr.top + vr.height / 2;
  const dist = (d) => { const r = d.getBoundingClientRect(); return ay < r.top ? r.top - ay : ay > r.bottom ? ay - r.bottom : 0; };
  const ref = pages.reduce((a, b) => (dist(b) < dist(a) ? b : a));
  const r0 = ref.getBoundingClientRect();
  const fx = (ax - r0.left) / r0.width, fy = (ay - r0.top) / r0.height;
  state.scale = ns;
  updateZoomLabel();
  for (const div of pages) {
    if (!div.dataset.bw) continue;
    div.style.width = div.dataset.bw * ns + "px"; div.style.height = div.dataset.bh * ns + "px";
  }
  const r1 = ref.getBoundingClientRect();
  viewer.scrollLeft += r1.left + fx * r1.width - ax;
  viewer.scrollTop += r1.top + fy * r1.height - ay;
  clearTimeout(zoomRenderT);
  zoomRenderT = setTimeout(() => {
    for (const div of document.querySelectorAll(".page")) {
      const r = div.getBoundingClientRect();
      if (r.bottom > -800 && r.top < innerHeight + 800) renderPage(div);
      else { delete div.dataset.rendered; div.querySelector("canvas")?.remove(); }
    }
  }, 150);
}

// Pellizco (tablet/celular) y Ctrl+rueda o pellizco del trackpad (PC) sobre el documento:
// zoom del PDF, no de la página. Fuera del visor (barra, cabecera) el navegador hace su zoom.
// Dos dedos = zoom y desplazamiento (con o sin herramienta); un dedo o el lápiz dibujan si hay herramienta.
(function setupPinchZoom() {
  const viewer = $("viewer"), host = $("pages");
  let wheelK = 1, wheelAt = null, wheelRaf = 0;
  viewer.addEventListener("wheel", (e) => {
    if (!e.ctrlKey || !state.pdf) return;
    e.preventDefault();
    wheelK *= Math.exp(-e.deltaY * (e.deltaMode === 1 ? 0.05 : 0.0025));
    wheelAt = { x: e.clientX, y: e.clientY };
    if (!wheelRaf) wheelRaf = requestAnimationFrame(() => {
      wheelRaf = 0; const k = wheelK; wheelK = 1;
      setZoom(state.scale * k, wheelAt);
    });
  }, { passive: false });
  // Con dos dedos en pantalla no se dibuja: se descarta el trazo del primero y el segundo no empieza otro.
  const touchIds = new Set();
  viewer.addEventListener("pointerdown", (e) => {
    if (e.pointerType !== "touch") return;
    touchIds.add(e.pointerId);
    if (touchIds.size >= 2) { state.cancelDraw?.(); e.stopPropagation(); }
  }, true);
  for (const t of ["pointerup", "pointercancel"]) viewer.addEventListener(t, (e) => touchIds.delete(e.pointerId), true);
  // El visor maneja todos los toques sobre el documento (touch-action: none en styles.css):
  // si el navegador empezara su propio desplazamiento con el primer dedo, el gesto de dos dedos
  // ya no se podría tomar y no haría nada.
  // - Un dedo sin herramienta: desplaza, con inercia al soltar. Con herramienta: dibuja.
  // - Dos dedos: pellizco = zoom y arrastrar = desplazar, a la vez. El punto del documento que
  //   quedó bajo los dedos al empezar los sigue (escala con transform y desplazamiento real).
  let pinch = null, pan = null, fling = 0;
  const mid = (t) => ({ x: (t[0].clientX + t[1].clientX) / 2, y: (t[0].clientY + t[1].clientY) / 2 });
  const gap = (t) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY) || 1;
  const stopFling = () => { if (fling) { cancelAnimationFrame(fling); fling = 0; } };
  const startPan = (p) => { pan = { last: p, t: performance.now(), vx: 0, vy: 0 }; };
  const movePan = (p) => {
    const dx = p.x - pan.last.x, dy = p.y - pan.last.y, now = performance.now(), dt = Math.max(1, now - pan.t);
    viewer.scrollLeft -= dx; viewer.scrollTop -= dy;
    // velocidad suavizada en px/ms para la inercia
    pan.vx = 0.8 * (dx / dt) + 0.2 * pan.vx; pan.vy = 0.8 * (dy / dt) + 0.2 * pan.vy;
    pan.last = p; pan.t = now;
  };
  const endPan = () => {
    if (!pan) return;
    let { vx, vy } = pan; const quieto = performance.now() - pan.t > 80; pan = null;
    if (quieto || Math.hypot(vx, vy) < 0.15) return;
    let prev = performance.now();
    const step = (now) => {
      const dt = Math.min(32, now - prev); prev = now;
      viewer.scrollLeft -= vx * dt; viewer.scrollTop -= vy * dt;
      const f = Math.pow(0.995, dt); vx *= f; vy *= f;
      fling = Math.hypot(vx, vy) > 0.02 ? requestAnimationFrame(step) : 0;
    };
    fling = requestAnimationFrame(step);
  };
  const pt = (t) => ({ x: t.clientX, y: t.clientY });
  viewer.addEventListener("touchstart", (e) => {
    stopFling();
    if (!state.pdf) return;
    if (e.touches.length === 1) {
      if (!state.adding && !pinch) startPan(pt(e.touches[0]));
      return;
    }
    if (e.touches.length !== 2) return;
    pan = null;
    state.cancelDraw?.();        // el primer dedo pudo empezar un trazo: se descarta
    const m = mid(e.touches), hr = host.getBoundingClientRect();
    pinch = { d0: gap(e.touches), last: m, k: 1, ox: m.x - hr.left, oy: m.y - hr.top };
    host.style.transformOrigin = `${pinch.ox}px ${pinch.oy}px`;
    if (e.cancelable) e.preventDefault();
  }, { passive: false });
  viewer.addEventListener("touchmove", (e) => {
    if (pan && e.touches.length === 1) { if (e.cancelable) e.preventDefault(); movePan(pt(e.touches[0])); return; }
    if (!pinch || e.touches.length !== 2) return;
    if (e.cancelable) e.preventDefault();
    const m = mid(e.touches);
    viewer.scrollLeft -= m.x - pinch.last.x;
    viewer.scrollTop -= m.y - pinch.last.y;
    pinch.last = m;
    const lim = Math.min(4, Math.max(0.3, state.scale * gap(e.touches) / pinch.d0)) / state.scale;
    if (Math.abs(lim - pinch.k) > 0.002) { pinch.k = lim; host.style.transform = `scale(${lim})`; }
  }, { passive: false });
  const endTouch = (e) => {
    if (pan && e.touches.length === 0) { endPan(); return; }
    if (!pinch || e.touches.length >= 2) return;
    const { k, ox, oy } = pinch; pinch = null;
    host.style.transform = ""; host.style.transformOrigin = "";
    // Ancla: donde quedó en pantalla el punto del documento que estaba bajo los dedos.
    const hr = host.getBoundingClientRect();
    if (Math.abs(k - 1) > 0.002) setZoom(state.scale * k, { x: hr.left + ox, y: hr.top + oy });
    // Queda un dedo y no hay herramienta: sigue desplazando con ese dedo.
    if (e.touches.length === 1 && !state.adding) startPan(pt(e.touches[0]));
  };
  viewer.addEventListener("touchend", endTouch);
  viewer.addEventListener("touchcancel", endTouch);
  viewer.addEventListener("wheel", stopFling, { passive: true });
  // Safari (iPad/Mac): evita su zoom de página sobre el documento.
  for (const t of ["gesturestart", "gesturechange"]) viewer.addEventListener(t, (e) => e.preventDefault());
})();
function updateZoomLabel() { $("zoomLabel").textContent = Math.round(state.scale / 1.2 * 100) + "%"; }

function goToPage(n) {
  const div = document.querySelector(`.page[data-page="${n}"]`);
  if (div) div.scrollIntoView({ behavior: "smooth", block: "start" });
}

// ---------- Versiones ----------
function renderVersionPicker() {
  const sel = $("versionSel"); const wrap = $("versionWrap");
  const d = state.doc;
  if (!d?.versions?.length) { wrap.hidden = true; return; }
  wrap.hidden = false;
  sel.innerHTML = "";
  for (const v of d.versions) {
    const o = document.createElement("option");
    const when = new Date(v.lastModifiedDateTime).toLocaleDateString("es");
    o.value = v.id; o.textContent = `v${v.id} · ${when}` + (v.id === d.latest ? " (actual)" : "");
    o.selected = v.id === d.version;
    sel.appendChild(o);
  }
  $("onlyThisVersion").checked = !state.allVersions;
}

// ---------- Comentarios ----------
async function loadComments() {
  if (!state.doc) return;
  state.readOnly = false;
  const idle = state.store.kind === "local" ? "Modo local: los comentarios se guardan solo en este navegador." : "";
  setStatus(state.store.kind === "sharepoint" ? "Cargando comentarios de SharePoint…" : idle);
  try {
    if (state.doc.id.startsWith("sp:") && state.store.kind !== "sharepoint") {
      const e = new Error("Sin sesión"); e.noToken = true; throw e;
    }
    state.comments = await state.store.list(state.doc.id);
    if (state.store.kind === "sharepoint") offline.put("comments", state.doc.id, JSON.stringify(state.comments.filter((c) => !c.pending)));
    setStatus(idle);
    if (state.doc.cached) offlineNotice();
    const missing = state.store.missingColumns?.() || [];
    if (missing.length) {
      setStatus(`A la lista le faltan columnas de la v2 (${missing.map((c) => c.name).join(", ")}). Sin ellas no hay respuestas, áreas ni versiones.`, "info",
        { label: "Añadir columnas", run: async () => {
          try { setStatus("Añadiendo columnas…"); await state.store.addMissingColumns(); await loadComments(); }
          catch (err) { setStatus("No se pudieron añadir: " + err.message, "err"); }
        } });
    }
  } catch (e) {
    state.comments = [];
    if (e.code === "noList") {
      setStatus(e.message, "err", { label: "Crear lista", run: async () => {
        try { setStatus("Creando lista…"); await state.store.createList(); await loadComments(); }
        catch (err) { setStatus("No se pudo crear la lista: " + err.message, "err"); }
      } });
    } else {
      // Sin red o sin token: usa los comentarios guardados y bloquea cambios.
      const c = await offline.get("comments", state.doc.id);
      const canQueue = state.store instanceof SyncStore;
      if (c || canQueue) {
        state.comments = outbox.merge(state.doc.id, c ? await c.res.json() : []);
        // Con la cola se puede seguir comentando: se envía al volver la señal.
        state.readOnly = !canQueue;
        offlineNotice(c?.meta.cachedAt);
      } else setStatus("No se pudieron cargar los comentarios: " + e.message, "err");
    }
  }
  sortComments(); renderList(); drawMarks();
  $("liveBadge").hidden = !state.doc || state.readOnly || !navigator.onLine;
  paintUndo();
}

function offlineNotice(when) {
  const at = when || state.doc.cachedAt;
  const why = navigator.onLine ? "Sesión caducada" : "Sin conexión";
  const txt = `${why}: copia guardada${at ? " el " + new Date(at).toLocaleString("es", { dateStyle: "short", timeStyle: "short" }) : ""}.` +
    (state.readOnly ? " Los comentarios son de solo lectura." :
      state.store instanceof SyncStore ? " Puedes comentar: se enviará a SharePoint al volver la señal." : "");
  const acts = [{ label: "Reintentar", run: () => location.reload() }];
  if (auth.enabled && navigator.onLine) acts.push({ label: "Iniciar sesión", run: () => auth.login() });
  setStatus(txt, "info", acts);
}

function sortComments() {
  state.comments.sort((a, b) => (a.page || 0) - (b.page || 0) || (a.y || 0) - (b.y || 0) ||
    (a.created || "").localeCompare(b.created || ""));
}

// Rayado (destacador, lápiz y cuadros de texto): marcas que se ven tal cual en la página.
// No llevan número ni van en la lista; el panel solo dice en qué páginas hay.
const INK = new Set(["highlight", "ink", "text"]);
const isInk = (c) => INK.has(c.shape);
const topLevel = () => state.comments.filter((c) => !c.parentId && !isInk(c));
const inks = () => state.comments.filter((c) => isInk(c) && inVersion(c));
const repliesOf = (c) => state.comments.filter((r) => r.parentId === c.id)
  .sort((a, b) => (a.created || "").localeCompare(b.created || ""));

// Un comentario sin versión (v1) se muestra en todas las versiones.
function inVersion(c) {
  if (state.allVersions || !state.doc?.version || !c.version) return true;
  return c.version === state.doc.version;
}
function visible() {
  return topLevel().filter((c) => (state.filter === "all" || c.status === state.filter) && inVersion(c));
}
function numberOf(c) { return topLevel().indexOf(c) + 1; }

// ---------- Formas ----------
// shape: pin (marcador), highlight (destacador amarillo), rect, ellipse, line, arrow, pen (trazo libre).
// rect/ellipse/pen: x,y,w,h = caja (0–1). line/arrow: x,y = inicio; w,h = desplazamiento (puede ser negativo).
const SHAPES = {
  pin: "marcador", highlight: "destacado", ink: "lápiz", text: "cuadro de texto", rect: "rectángulo", ellipse: "círculo", line: "línea", arrow: "flecha", pen: "trazo libre",
};
const shapeOf = (c) => c.shape || (c.w > 0 && c.h > 0 ? "rect" : "pin");
// Sin verdes: el verde indica "resuelto".
const AUTHOR_COLORS = ["#e8590c", "#1c7ed6", "#364fc7", "#ae3ec9", "#c2255c", "#0c8599", "#f08c00", "#5f3dc4"];
function authorColor(name) {
  let h = 0; for (const ch of name || "?") h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return AUTHOR_COLORS[h % AUTHOR_COLORS.length];
}
function shortName(name) {
  const parts = String(name || "").trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return "";
  return parts.length > 1 && /\p{L}/u.test(parts[1][0]) ? `${parts[0]} ${parts[1][0]}.` : String(name).slice(0, 16);
}
const SVGNS = "http://www.w3.org/2000/svg";
function svgEl(tag, attrs) {
  const el = document.createElementNS(SVGNS, tag);
  for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
  return el;
}
// Dibuja la forma en el svg de la página. Devuelve el grupo creado.
function drawShape(svg, aspect, c, color) {
  const H = 1000 * aspect;
  const X = (v) => v * 1000, Y = (v) => v * H;
  const g = svgEl("g", { class: "shape", stroke: color, fill: "none", "stroke-width": 2.5, "stroke-linecap": "round", "stroke-linejoin": "round" });
  const kind = shapeOf(c);
  const add = (el) => { el.setAttribute("vector-effect", "non-scaling-stroke"); g.appendChild(el); return el; };
  const hit = (el) => { el.setAttribute("class", "hit"); el.setAttribute("stroke-width", 14); return add(el); };
  if ((kind === "highlight" || kind === "ink") && c.points?.length) {
    // Rayado: el grosor escala con la página (sin non-scaling-stroke). Destacador amarillo
    // translúcido y ancho; lápiz fino del color de su autor.
    const d = trazoSuave(c.points, ([px, py]) => [X(px), Y(py)]);
    const hl = kind === "highlight";
    g.appendChild(svgEl("path", { d, class: hl ? "hl" : "ink", stroke: c.color || (hl ? "#ffd43b" : color), "stroke-width": c.width || (hl ? 18 : 2.6), "stroke-opacity": hl ? 0.5 : 1 }));
    g.appendChild(svgEl("path", { d, class: "hit", "stroke-width": Math.max(12, c.width || (hl ? 18 : 0)) }));
  } else if (kind === "text") {
    // Vista previa mientras se arrastra el cuadro de texto.
    const a = { x: X(c.x), y: Y(c.y), width: X(c.w), height: Y(c.h) };
    add(svgEl("rect", { ...a, fill: "#fff", "fill-opacity": 0.6, stroke: c.color || color, "stroke-dasharray": "6 4" }));
  } else if (kind === "highlight") {
    // Destacados antiguos (rectángulo).
    const a = { x: X(c.x), y: Y(c.y), width: X(c.w), height: Y(c.h) };
    add(svgEl("rect", { ...a, fill: "#ffd43b", "fill-opacity": 0.45, stroke: "none", class: "hl" })); hit(svgEl("rect", { ...a, stroke: "transparent" }));
  } else if (kind === "rect") {
    const a = { x: X(c.x), y: Y(c.y), width: X(c.w), height: Y(c.h) };
    add(svgEl("rect", { ...a, fill: color, "fill-opacity": 0.12, rx: 2 })); hit(svgEl("rect", a));
  } else if (kind === "ellipse") {
    const a = { cx: X(c.x + c.w / 2), cy: Y(c.y + c.h / 2), rx: X(c.w / 2), ry: Y(c.h / 2) };
    add(svgEl("ellipse", { ...a, fill: color, "fill-opacity": 0.12 })); hit(svgEl("ellipse", a));
  } else if (kind === "line" || kind === "arrow") {
    const a = { x1: X(c.x), y1: Y(c.y), x2: X(c.x + c.w), y2: Y(c.y + c.h) };
    add(svgEl("line", a)); hit(svgEl("line", a));
    if (kind === "arrow") {
      const ang = Math.atan2(a.y2 - a.y1, a.x2 - a.x1), len = 18;
      const pt = (d) => `${a.x2 - len * Math.cos(ang + d)},${a.y2 - len * Math.sin(ang + d)}`;
      add(svgEl("polyline", { points: `${pt(0.45)} ${a.x2},${a.y2} ${pt(-0.45)}` }));
    }
  } else if (kind === "pen" && c.points?.length) {
    const d = trazoSuave(c.points, ([px, py]) => [X(px), Y(py)]);
    add(svgEl("path", { d })); hit(svgEl("path", { d }));
  }
  svg.appendChild(g);
  return g;
}
async function eraseInk(c) {
  if (state.readOnly || state.adding || Date.now() - (state.erasedAt || 0) < 600) return;
  if (!confirm(`¿Borrar este ${c.shape === "highlight" ? "destacado" : "trazo de lápiz"}${c.author ? " de " + c.author : ""}?`)) return;
  try {
    await state.store.remove(c.id);
    state.comments = state.comments.filter((x) => x.id !== c.id);
    histRemove(c.shape === "highlight" ? "borrar destacado" : "borrar trazo", [c]);
    renderList(); drawMarks(); live.notify();
  } catch (e) { failSave(e); }
}
// Guarda un trazo de destacador o lápiz al soltar, sin pedir comentario.
async function saveInk(p) {
  const draft = {
    page: p.page, x: p.x, y: p.y, w: p.w, h: p.h, shape: p.shape, points: p.points, color: p.color || null, width: p.width || null, status: "Abierto",
    text: p.text || (p.shape === "highlight" ? "Destacado" : "Lápiz"), fontSize: p.fontSize || null,
    docId: state.doc.id, docName: state.doc.name, version: state.doc.version || null,
  };
  // Mientras se guarda, el trazo se sigue viendo igual (sin desaparecer y reaparecer).
  const tmp = { ...draft, id: "guardando-" + Date.now() + Math.random(), author: auth.account?.name || "Yo" };
  state.savingInks.push(tmp);
  drawMarks();
  try {
    const saved = await state.store.add(draft);
    state.comments.push(saved);
    histAdd(draft.shape === "text" ? "cuadro de texto" : draft.shape === "highlight" ? "destacado" : "trazo de lápiz", [saved]);
  } catch (e) { failSave(e); }
  state.savingInks = state.savingInks.filter((x) => x !== tmp);
  renderList(); drawMarks(); live.notify();
}
// Goma: borra (sin preguntar) los trazos de destacador o lápiz por los que pasa.
function distToPolyline(px, py, pts) {
  let best = Infinity;
  for (let i = 0; i < pts.length; i++) {
    const [ax, ay] = pts[i], [bx, by] = pts[Math.min(i + 1, pts.length - 1)];
    const dx = bx - ax, dy = by - ay, L = dx * dx + dy * dy;
    const t = L ? Math.max(0, Math.min(1, ((px - ax) * dx + (py - ay) * dy) / L)) : 0;
    best = Math.min(best, Math.hypot(px - (ax + t * dx), py - (ay + t * dy)));
  }
  return best;
}
function inkHit(c, x, y, rect) {
  const toPx = (p) => [p[0] * rect.width, p[1] * rect.height];
  const P = c.points?.length ? c.points.map(toPx)
    : [[c.x, c.y], [c.x + c.w, c.y], [c.x + c.w, c.y + c.h], [c.x, c.y + c.h], [c.x, c.y]].map(toPx);
  const inside = !c.points?.length && x >= c.x * rect.width && x <= (c.x + c.w) * rect.width && y >= c.y * rect.height && y <= (c.y + c.h) * rect.height;
  const tol = 10 + ((c.width || (c.shape === "highlight" ? 18 : 2.6)) / 2000) * rect.width;
  return inside || distToPolyline(x, y, P) <= tol;
}
async function eraseMany(ids) {
  if (!ids.size) return;
  const done = [];
  for (const id of ids) {
    const c = state.comments.find((x) => x.id === id);
    try { await state.store.remove(id); state.comments = state.comments.filter((x) => x.id !== id); if (c) done.push(c); }
    catch (e) { failSave(e); break; }
  }
  histRemove(done.length === 1 ? "borrar con la goma" : `borrar ${done.length} marcas con la goma`, done);
  renderList(); drawMarks(); live.notify();
}

// Color del destacador y del lápiz (se recuerda en este equipo). null = color del autor.
const INK_COLORS = {
  highlight: ["#ffd43b", "#8ce99a", "#74c0fc", "#faa2c1", "#ffa94d"],
  ink: [null, "#212529", "#e03131", "#1971c2", "#2f9e44", "#f08c00"],
};
const colorKey = (tool) => (tool === "inkline" ? "ink" : tool);
const toolColors = safe(() => JSON.parse(localStorage.getItem("visor.colores") || "{}"), {}) || {};
const colorOf = (tool) => toolColors[colorKey(tool)] ?? null;
// Grosor (en milésimas del ancho de la página), elegido con un deslizador continuo.
// La escala es logarítmica para tener mucho detalle en los finos y llegar a muy anchos.
const INK_RANGE = { highlight: [4, 80, 18], ink: [0.4, 24, 2.6] };   // [mín, máx, por defecto]
const w2v = (key, w) => { const [a, b] = INK_RANGE[key]; return Math.round(100 * Math.log(w / a) / Math.log(b / a)); };
const v2w = (key, v) => { const [a, b] = INK_RANGE[key]; return +(a * Math.pow(b / a, v / 100)).toFixed(2); };
// Libre o recta: cada herramienta (destacador y lápiz) guarda su propio modo en el equipo.
// Si venía la preferencia antigua común (visor.recto), se usa como punto de partida para ambas.
const straightModes = safe(() => {
  const g = JSON.parse(localStorage.getItem("visor.rectos") || "null");
  if (g && typeof g === "object") return { highlight: !!g.highlight, ink: !!g.ink };
  const old = localStorage.getItem("visor.recto") === "1";
  return { highlight: old, ink: old };
}, null) || { highlight: false, ink: false };
const isStraight = (tool) => tool === "inkline" || !!straightModes[colorKey(tool)];
const toolWidths = safe(() => JSON.parse(localStorage.getItem("visor.grosores") || "{}"), {}) || {};
const widthOf = (tool) => toolWidths[colorKey(tool)] ?? null;
function paintToolColors() {
  $("tools").classList.toggle("straight-highlight", straightModes.highlight);
  $("tools").classList.toggle("straight-ink", straightModes.ink);
  document.querySelectorAll('#tools [data-tool="highlight"],#tools [data-tool="ink"],#tools [data-tool="inkline"]').forEach((b) => {
    const c = colorOf(b.dataset.tool) || (b.dataset.tool === "highlight" ? "#ffd43b" : authorColor(auth.account?.name || "Yo"));
    b.style.setProperty("--tc", c);
  });
}
function openColorPicker(btn) {
  const tool = btn.dataset.tool, key = colorKey(tool);
  $("colorPop")?.remove();
  const pop = document.createElement("div");
  pop.id = "colorPop"; pop.className = "color-pop";
  pop.innerHTML = `<div class="small muted">${key === "highlight" ? "Color del destacador" : "Color del lápiz"}</div><div class="sw">` +
    INK_COLORS[key].map((c) => `<button type="button" data-c="${c || ""}" class="${(colorOf(tool) || null) === c ? "on" : ""}" title="${c ? c : "Color de autor"}" style="--sc:${c || authorColor(auth.account?.name || "Yo")}">${c ? "" : "A"}</button>`).join("") + `</div>` +
    `<div class="small muted" style="margin-top:10px">Grosor <b class="wv"></b></div>` +
    `<svg class="wprev" viewBox="0 0 220 44" aria-hidden="true"><path d="M12 30 C 50 6, 90 40, 120 22 S 190 8, 208 22" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>` +
    `<input class="wsl" type="range" min="0" max="100" step="1" aria-label="Grosor">` +
    `<div class="small muted" style="margin-top:8px">Trazo</div>` +
    `<div class="mode" role="group"><button type="button" data-m="free">〰 Libre</button><button type="button" data-m="straight">／ Recta</button></div>`;
  document.body.appendChild(pop);
  const r = btn.getBoundingClientRect();
  pop.style.left = Math.max(8, Math.min(innerWidth - pop.offsetWidth - 8, r.left)) + "px";
  pop.style.top = r.bottom + 6 + "px";
  // Vista previa: el trazo con el grosor tal como se verá en la página con el zoom actual.
  const pageW = (document.querySelector(".page")?.getBoundingClientRect().width) || 800;
  const sl = pop.querySelector(".wsl"), path = pop.querySelector(".wprev path");
  const paint = () => {
    const w = widthOf(tool) ?? INK_RANGE[key][2];
    sl.value = w2v(key, w);
    path.setAttribute("stroke", colorOf(tool) || (key === "highlight" ? "#ffd43b" : authorColor(auth.account?.name || "Yo")));
    path.setAttribute("stroke-opacity", key === "highlight" ? 0.5 : 1);
    path.setAttribute("stroke-width", Math.max(0.6, Math.min(40, (w / 1000) * pageW)));
    pop.querySelector(".wv").textContent = (w / 1000 * pageW).toFixed(1) + " px";
    pop.querySelectorAll("[data-m]").forEach((b) => b.classList.toggle("on", (b.dataset.m === "straight") === isStraight(tool)));
    pop.querySelectorAll("[data-c]").forEach((b) => b.classList.toggle("on", (colorOf(tool) || null) === (b.dataset.c || null)));
  };
  paint();
  sl.oninput = () => {
    toolWidths[key] = v2w(key, +sl.value);
    safe(() => localStorage.setItem("visor.grosores", JSON.stringify(toolWidths)));
    paint();
  };
  sl.onchange = () => setAdding(true, tool);
  pop.onclick = (e) => {
    const bm = e.target.closest("[data-m]");
    if (bm) {
      straightModes[key] = bm.dataset.m === "straight";
      safe(() => localStorage.setItem("visor.rectos", JSON.stringify(straightModes)));
      paintToolColors(); paint(); setAdding(true, tool);
      return;
    }
    const b = e.target.closest("[data-c]"); if (!b) return;
    toolColors[key] = b.dataset.c || null;
    safe(() => localStorage.setItem("visor.colores", JSON.stringify(toolColors)));
    paintToolColors(); paint();
    setAdding(true, tool);
  };
  setTimeout(() => document.addEventListener("pointerdown", function off(e) {
    if (!pop.contains(e.target)) { pop.remove(); document.removeEventListener("pointerdown", off, true); }
  }, true));
}

// ---------- Cuadros de texto ----------
// Un rectángulo con texto sobre la página, como el destacador: sin número ni hilo.
// Color (borde y letra) y tamaño de letra elegidos al escribirlo. El tamaño se guarda en
// milésimas del ancho de la página (Trazo "fs"), así escala con el zoom y en la descarga;
// en el diálogo se muestra en puntos (pt) de la página.
const TEXT_COLORS = ["#e03131", "#212529", "#1971c2", "#2f9e44", "#f08c00", "#ae3ec9"];
const TEXT_SIZES = [8, 10, 12, 14, 18, 24, 32, 48, 72];
const textPrefs = Object.assign({ color: "#e03131", pt: 12 },
  safe(() => JSON.parse(localStorage.getItem("visor.texto") || "{}"), {}) || {});
const pageBw = (n) => +document.querySelector(`.page[data-page="${n}"]`)?.dataset.bw || 595;
const ptOf = (c) => Math.round((c.fontSize || 14) * pageBw(c.page) / 1000);
function textBox(c) {
  const el = document.createElement("div");
  el.className = "tbox inkmark" + (c.pending ? " pending" : "");
  el.dataset.id = c.id;
  el.style.left = c.x * 100 + "%"; el.style.top = c.y * 100 + "%"; el.style.width = c.w * 100 + "%";
  // Alto: el que se dibujó, o más si el texto no cabe (el alto es fracción del alto de la página).
  if (c.h > 0) el.style.minHeight = c.h * 100 + "%";
  el.style.setProperty("--fs", c.fontSize || 14);
  el.style.setProperty("--tc", c.color || "#e03131");
  el.textContent = c.text || "";
  el.title = `Cuadro de texto${c.author ? " · " + c.author : ""}${state.readOnly ? "" : " (clic para editar)"}`;
  el.addEventListener("pointerdown", (ev) => { if (!state.adding && !penErases(ev)) ev.stopPropagation(); });
  el.addEventListener("click", (ev) => {
    ev.stopPropagation();
    if (state.readOnly || state.adding || Date.now() - (state.erasedAt || 0) < 600) return;
    openTextDialog({ page: c.page }, c);
  });
  return el;
}
let textEdit = null;
function paintTextDialog() {
  const t = textEdit; if (!t) return;
  $("textColors").innerHTML = TEXT_COLORS.map((c) =>
    `<button type="button" data-c="${c}" class="${t.color === c ? "on" : ""}" title="${c}" style="--sc:${c}"></button>`).join("");
  $("textSize").innerHTML = TEXT_SIZES.concat(TEXT_SIZES.includes(t.pt) ? [] : [t.pt]).sort((a, b) => a - b)
    .map((n) => `<option value="${n}"${n === t.pt ? " selected" : ""}>${n} pt</option>`).join("");
  // Vista previa en el cuadro de escritura: color y tamaño como se verán con el zoom actual.
  const div = document.querySelector(`.page[data-page="${t.p.page}"]`);
  const px = t.pt * ((div?.getBoundingClientRect().width || 600) / pageBw(t.p.page));
  const ta = $("textBody");
  ta.style.color = t.color; ta.style.borderColor = t.color;
  ta.style.fontSize = Math.max(14, Math.min(40, px)) + "px";
}
function openTextDialog(p, c) {
  if (state.readOnly) { offlineNotice(); return; }
  textEdit = { p, c, color: c?.color || textPrefs.color, pt: c ? ptOf(c) : textPrefs.pt };
  $("textDlgTitle").textContent = c ? "Editar cuadro de texto" : "Nuevo cuadro de texto";
  $("textDlgPage").textContent = `· página ${p.page}`;
  $("textBody").value = c?.text || "";
  $("textDelete").hidden = !c;
  paintTextDialog();
  $("textDialog").returnValue = "";
  $("textDialog").showModal();
  $("textBody").focus();
}
$("textColors").addEventListener("click", (e) => {
  const b = e.target.closest("[data-c]"); if (!b || !textEdit) return;
  textEdit.color = b.dataset.c; paintTextDialog(); $("textBody").focus();
});
$("textSize").addEventListener("change", (e) => { if (textEdit) { textEdit.pt = +e.target.value; paintTextDialog(); } });
$("textDialog").addEventListener("close", async () => {
  const t = textEdit; textEdit = null;
  const v = $("textDialog").returnValue;
  if (!t || !state.doc) return;
  const text = $("textBody").value.replace(/\s+$/, "");
  textPrefs.color = t.color; textPrefs.pt = t.pt;
  safe(() => localStorage.setItem("visor.texto", JSON.stringify(textPrefs)));
  const fontSize = +(t.pt * 1000 / pageBw(t.p.page)).toFixed(2);
  try {
    if (t.c && (v === "delete" || (v === "ok" && !text.trim()))) {
      await state.store.remove(t.c.id);
      state.comments = state.comments.filter((x) => x.id !== t.c.id);
      histRemove("borrar cuadro de texto", [t.c]);
    } else if (v !== "ok" || !text.trim()) {
      return;
    } else if (t.c) {
      const patch = { text, color: t.color, fontSize };
      await state.store.update(t.c.id, patch);
      histUpdate("editar cuadro de texto", t.c, patch);
      Object.assign(t.c, patch);
    } else {
      setAdding(false);
      return saveInk({ ...t.p, shape: "text", text, color: t.color, fontSize });
    }
    renderList(); drawMarks(); live.notify();
  } catch (e) { failSave(e); }
});

// Punto donde va la etiqueta (número + autor) de cada forma.
function anchorOf(c) {
  const k = shapeOf(c);
  if (k === "line" || k === "arrow") return { x: c.x, y: c.y };
  return { x: c.x, y: c.y };
}

function drawMarks() {
  document.querySelectorAll(".pin,.who,.area,.tbox").forEach((p) => p.remove());
  document.querySelectorAll(".page svg.shapes").forEach((svg) => { svg.innerHTML = ""; });
  for (const c of state.savingInks) {
    if (state.doc && c.docId !== state.doc.id) continue;
    const div = document.querySelector(`.page[data-page="${c.page}"]`);
    if (!div || c.shape === "text") continue;
    drawShape(div.querySelector("svg.shapes"), +div.dataset.aspect || 1.414, c, authorColor(c.author)).setAttribute("class", "shape saving");
  }
  for (const c of inks()) {
    const div = document.querySelector(`.page[data-page="${c.page}"]`);
    if (!div) continue;
    if (c.shape === "text") { div.appendChild(textBox(c)); continue; }
    const g = drawShape(div.querySelector("svg.shapes"), +div.dataset.aspect || 1.414, c, authorColor(c.author));
    g.setAttribute("class", "shape inkmark" + (c.pending ? " pending" : ""));
    g.dataset.id = c.id;
    const t = svgEl("title", {}); t.textContent = `${SHAPES[c.shape]}${c.author ? " · " + c.author : ""}${state.readOnly ? "" : " (clic para borrar)"}`; g.appendChild(t);
    g.addEventListener("pointerdown", (ev) => { if (!state.adding && !penErases(ev)) ev.stopPropagation(); });
    g.addEventListener("click", (ev) => { ev.stopPropagation(); eraseInk(c); });
  }
  for (const c of visible()) {
    const div = document.querySelector(`.page[data-page="${c.page}"]`);
    if (!div) continue;
    const other = state.doc?.version && c.version && c.version !== state.doc.version;
    const resolved = c.status === "Resuelto";
    const cls = (resolved ? " resolved" : "") + (state.selected === c.id ? " sel" : "") + (other ? " other" : "");
    const color = resolved ? "#1f9d55" : authorColor(c.author);
    const pick = (ev) => { ev.stopPropagation(); select(c.id, false); };
    const kind = shapeOf(c);
    const title = `${c.author ? c.author + ": " : ""}${c.text}` + (other ? ` (versión ${c.version})` : "");
    if (kind !== "pin") {
      const g = drawShape(div.querySelector("svg.shapes"), +div.dataset.aspect || 1.414, c, color);
      g.setAttribute("class", "shape" + cls);
      const t = svgEl("title", {}); t.textContent = title; g.appendChild(t);
      g.addEventListener("pointerdown", (ev) => { if (!state.adding && !penErases(ev)) ev.stopPropagation(); });
      g.addEventListener("click", pick);
    }
    const at = anchorOf(c);
    const tag = document.createElement("div");
    tag.className = (kind === "pin" ? "pin" : "who") + cls;
    tag.style.left = at.x * 100 + "%"; tag.style.top = at.y * 100 + "%";
    tag.style.setProperty("--c", color);
    tag.innerHTML = `<b>${numberOf(c)}</b>${c.author ? `<span>${esc(shortName(c.author))}</span>` : ""}`;
    tag.title = title;
    tag.addEventListener("pointerdown", (ev) => { if (!state.adding && !penErases(ev)) ev.stopPropagation(); });
    tag.onclick = pick;
    div.appendChild(tag);
  }
}

const fmtDate = (d) => d ? new Date(d).toLocaleString("es", { dateStyle: "short", timeStyle: "short" }) : "";

function renderList() {
  const n = state.doc ? visible().length : 0;
  $("sideCount").hidden = !n; $("sideCount").textContent = n;
  const ol = $("commentList");
  ol.innerHTML = "";
  const list = visible();
  if (!state.doc) { ol.innerHTML = `<li class="empty-list">Abre un documento para ver sus comentarios.</li>`; return; }
  const inkPages = [...new Set(inks().map((c) => c.page))].sort((a, b) => a - b);
  if (inkPages.length) {
    const li = document.createElement("li");
    li.className = "ink-sum";
    li.innerHTML = `<span class="hlchip"></span><span>Rayado en pág. ` + inkPages.map((n) => `<a data-page="${n}">${n}</a>`).join(", ") + `</span>`;
    li.onclick = (ev) => { const n = ev.target.dataset.page; if (n) { goToPage(+n); if (isNarrow()) $("side").classList.remove("open"); } };
    ol.appendChild(li);
  }
  if (!list.length) { ol.insertAdjacentHTML("beforeend", `<li class="empty-list">Sin comentarios. Elige una herramienta de comentario arriba y dibuja sobre la página.</li>`); return; }
  const ro = state.readOnly;
  for (const c of list) {
    const li = document.createElement("li");
    li.className = (c.status === "Resuelto" ? "resolved " : "") + (c.pending ? "pending " : "") + (state.selected === c.id ? "sel" : "");
    li.dataset.id = c.id;
    const other = state.doc.version && c.version && c.version !== state.doc.version;
    const tags = (c.pending ? `<span class="tag pend" title="Hecho sin conexión: se enviará a SharePoint al volver la señal">${window.absIc("clock")} Por enviar</span>` : "") +
      (shapeOf(c) !== "pin" ? `<span class="tag">${SHAPES[shapeOf(c)]}</span>` : "") +
      (c.version ? `<span class="tag${other ? " warn" : ""}">v${esc(c.version)}</span>` : "");
    li.innerHTML = `
      <div class="meta"><span><span class="num" style="background:${c.status === "Resuelto" ? "var(--ok)" : authorColor(c.author)};color:#fff">${numberOf(c)}</span>${esc(c.author || "")}</span><span>Pág. ${c.page} · ${fmtDate(c.created)}</span></div>
      <div class="txt"></div>
      ${tags ? `<div class="tags">${tags}</div>` : ""}
      <ul class="replies"></ul>
      <div class="acts">${ro ? "" : `
        <a data-act="reply">Responder</a>
        <a data-act="toggle">${c.status === "Resuelto" ? "Reabrir" : "Resolver"}</a>
        <a data-act="edit">Editar</a>
        <a data-act="del">Eliminar</a>`}
      </div>`;
    li.querySelector(".txt").textContent = c.text;
    const ul = li.querySelector(".replies");
    for (const r of repliesOf(c)) {
      const ri = document.createElement("li");
      ri.innerHTML = `<div class="meta"><span>${esc(r.author || "")}</span><span>${fmtDate(r.created)}</span></div><div class="txt"></div>` +
        (ro ? "" : `<div class="acts"><a data-act="del-reply">Eliminar</a></div>`);
      ri.querySelector(".txt").textContent = r.text;
      ri.dataset.rid = r.id;
      ul.appendChild(ri);
    }
    if (state.replyTo === c.id) {
      const f = document.createElement("form");
      f.className = "reply-form";
      f.innerHTML = `<textarea rows="2" placeholder="Escribe una respuesta…" required></textarea>
        <div class="row"><button type="button" class="btn" data-act="cancel-reply">Cancelar</button><button class="btn primary">Responder</button></div>`;
      f.onsubmit = (ev) => { ev.preventDefault(); sendReply(c, f.querySelector("textarea").value.trim()); };
      ul.after(f);
      setTimeout(() => f.querySelector("textarea").focus());
    }
    li.onclick = (ev) => {
      const act = ev.target.dataset.act;
      if (act === "del-reply") return onAction("del", state.comments.find((x) => x.id === ev.target.closest("[data-rid]").dataset.rid));
      if (act) return onAction(act, c);
      if (ev.target.closest(".reply-form")) return;
      select(c.id, true);
    };
    ol.appendChild(li);
  }
}

async function sendReply(parent, text) {
  if (!text) return;
  try {
    const saved = await state.store.add({
      parentId: parent.id, text, docId: state.doc.id, docName: state.doc.name,
      version: state.doc.version || null, page: parent.page, status: "Abierto",
    });
    state.comments.push(saved);
    histAdd("respuesta", [saved]);
    state.replyTo = null;
    renderList();
    live.notify();
  } catch (e) { failSave(e); }
}

const SIN_PERMISO_COMENTAR = "No tienes permiso para comentar (lista de comentarios en SharePoint). " +
  "Pide al administrador que proteja \"Gestión documental\" en Gestión de usuarios › Acceso en SharePoint: así todos los usuarios registrados pueden comentar.";
function failSave(e) {
  if (e.code === "missingColumns") return loadComments();
  if (e.status === 403) return setStatus(SIN_PERMISO_COMENTAR, "err");
  setStatus((e.offline || e.noToken ? "Sin conexión o sesión caducada: " : "No se pudo guardar: ") + e.message, "err");
}

// ---------- Deshacer / Rehacer ----------
// Guarda las últimas acciones sobre los comentarios y el rayado de este documento (trazos,
// formas, cuadros de texto, borrados con la goma, ediciones y cambios de estado). Deshacer
// aplica lo contrario en el mismo almacén (SharePoint, o la cola sin señal), así que lo que
// queda guardado coincide con lo que se ve. Un borrado se deshace creando de nuevo el elemento
// (en SharePoint recibe un id nuevo; las acciones siguientes se enlazan con ese id).
const HIST_MAX = 30;
const hist = { undo: [], redo: [], busy: false, docId: null, recs: new Map() };
// Referencia compartida a un elemento: si se vuelve a crear con otro id, todas las acciones lo siguen.
function histRec(id) {
  let r = hist.recs.get(id);
  if (!r) for (const x of hist.recs.values()) if (histId(x) === id || histId({ id }) === x.id) { r = x; break; }
  if (!r) { r = { id }; hist.recs.set(id, r); }
  return r;
}
function histSetId(r, id) { hist.recs.delete(r.id); r.id = id; hist.recs.set(id, r); }
// id local de la cola sin señal que ya se envió: se usa el id real de SharePoint.
const histId = (r) => (isLocalId(r.id) && outbox.ids()[r.id]) || r.id;
const histItem = (c) => {
  const { id, author, created, modified, pending, ...data } = c;
  return { r: histRec(id), parent: c.parentId ? histRec(c.parentId) : null, data: JSON.parse(JSON.stringify(data)) };
};
function histReset() {
  hist.undo = []; hist.redo = []; hist.recs = new Map(); hist.docId = state.doc?.id || null;
  paintUndo();
}
// Registra una acción ya hecha. e = { kind: "add"|"remove", label, items } o { kind: "update", label, r, before, after }.
function histPush(e) {
  if (!state.doc) return;
  if (hist.docId !== state.doc.id) histReset();
  hist.undo.push(e);
  if (hist.undo.length > HIST_MAX) hist.undo.shift();
  hist.redo = [];
  paintUndo();
}
const histAdd = (label, list) => histPush({ kind: "add", label, items: list.map(histItem) });
const histRemove = (label, list) => list.length && histPush({ kind: "remove", label, items: list.map(histItem) });
function histUpdate(label, c, after) {
  const before = {};
  for (const k of Object.keys(after)) before[k] = c[k] ?? null;
  histPush({ kind: "update", label, r: histRec(c.id), before, after: { ...after } });
}
const gone404 = (e) => e?.status === 404;
async function histCreate(items) {
  for (const it of items) {   // en orden: el comentario original antes que sus respuestas
    const data = { ...it.data, text: it.data.text ?? "", parentId: it.parent ? histId(it.parent) : null };
    const saved = await state.store.add(data);
    if (data.status && data.status !== "Abierto" && data.status !== saved.status) {
      await state.store.update(saved.id, { status: data.status }); saved.status = data.status;
    }
    histSetId(it.r, saved.id);
    state.comments.push(saved);
  }
}
async function histDelete(items) {
  for (const it of [...items].reverse()) {   // primero las respuestas
    const id = histId(it.r);
    try { await state.store.remove(id); } catch (e) { if (!gone404(e)) throw e; }
    state.comments = state.comments.filter((x) => x.id !== id && x.id !== it.r.id);
  }
}
async function histPatch(r, patch) {
  const id = histId(r);
  const c = state.comments.find((x) => x.id === id || x.id === r.id);
  // El trazo guarda color y tamaño juntos: se envían ambos para no perder uno.
  const full = "color" in patch || "fontSize" in patch ? { color: c?.color ?? null, fontSize: c?.fontSize ?? null, ...patch } : patch;
  await state.store.update(id, full);
  if (c) Object.assign(c, patch);
}
async function histRun(back) {
  if (hist.busy || state.drawing || state.savingInks.length || state.readOnly) return;
  if (hist.docId !== state.doc?.id) histReset();
  const from = back ? hist.undo : hist.redo, to = back ? hist.redo : hist.undo;
  const e = from.pop(); if (!e) return;
  hist.busy = true; paintUndo();
  try {
    if (e.kind === "update") await histPatch(e.r, back ? e.before : e.after);
    else if ((e.kind === "add") === back) await histDelete(e.items);
    else await histCreate(e.items);
    to.push(e);
    setStatus(`${back ? "Deshecho" : "Rehecho"}: ${e.label}.`);
    setTimeout(() => { if ($("status").textContent.startsWith(back ? "Deshecho" : "Rehecho")) setStatus(""); }, 2500);
  } catch (err) {
    if (gone404(err)) setStatus(`No se pudo ${back ? "deshacer" : "rehacer"} “${e.label}”: otra persona ya lo borró.`, "info");
    else { from.push(e); failSave(err); }
  } finally {
    hist.busy = false;
    sortComments(); renderList(); drawMarks(); live.notify(); paintUndo();
  }
}
function paintUndo() {
  const u = $("undoBtn"), r = $("redoBtn"); if (!u) return;
  const same = hist.docId === state.doc?.id;
  const last = same && hist.undo[hist.undo.length - 1], next = same && hist.redo[hist.redo.length - 1];
  u.disabled = !last || hist.busy || state.readOnly;
  r.disabled = !next || hist.busy || state.readOnly;
  u.title = last ? `Deshacer: ${last.label} (Ctrl+Z)` : "Deshacer (Ctrl+Z)";
  r.title = next ? `Rehacer: ${next.label} (Ctrl+Y)` : "Rehacer (Ctrl+Y)";
}
$("undoBtn").onclick = () => histRun(true);
$("redoBtn").onclick = () => histRun(false);
document.addEventListener("keydown", (e) => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
  if (e.target.closest?.("input,textarea,select,[contenteditable]") || document.querySelector("dialog[open]")) return;
  const k = e.key.toLowerCase();
  if (k === "z" && !e.shiftKey) { e.preventDefault(); histRun(true); }
  else if (k === "y" || (k === "z" && e.shiftKey)) { e.preventDefault(); histRun(false); }
});

async function onAction(act, c) {
  if (!c) return;
  try {
    if (act === "reply") { state.replyTo = c.id; state.selected = c.id; renderList(); return; }
    if (act === "cancel-reply") { state.replyTo = null; renderList(); return; }
    if (act === "toggle") {
      const status = c.status === "Resuelto" ? "Abierto" : "Resuelto";
      await state.store.update(c.id, { status }); histUpdate(status === "Resuelto" ? "marcar resuelto" : "reabrir comentario", c, { status }); c.status = status;
    } else if (act === "edit") {
      const text = prompt("Editar comentario", c.text);
      if (text == null || !text.trim()) return;
      await state.store.update(c.id, { text: text.trim() }); histUpdate("editar comentario", c, { text: text.trim() }); c.text = text.trim();
    } else if (act === "del") {
      const replies = c.parentId ? [] : repliesOf(c);
      if (!confirm(replies.length ? `¿Eliminar este comentario y ${replies.length === 1 ? "su respuesta" : `sus ${replies.length} respuestas`}?` : "¿Eliminar este comentario?")) return;
      const removed = [];
      try {
        for (const r of replies) { await state.store.remove(r.id); removed.push(r); }
        await state.store.remove(c.id); removed.unshift(c);
      } finally { histRemove("eliminar comentario", removed); }
      const gone = new Set([c.id, ...replies.map((r) => r.id)]);
      state.comments = state.comments.filter((x) => !gone.has(x.id));
    }
    renderList(); drawMarks();
    live.notify();
  } catch (e) { failSave(e); }
}

function select(id, scroll) {
  state.selected = id;
  renderList(); drawMarks();
  const c = state.comments.find((x) => x.id === id);
  if (scroll && c) {
    const div = document.querySelector(`.page[data-page="${c.page}"]`);
    const viewer = $("viewer");
    viewer.scrollTo({ top: div.offsetTop + c.y * div.offsetHeight - viewer.clientHeight / 3, behavior: "smooth" });
    $("side").classList.remove("open");
  } else {
    document.querySelector(`#commentList li[data-id="${id}"]`)?.scrollIntoView({ block: "nearest" });
  }
}

// Dibuja con la herramienta activa. Con "marcador", clic = punto y arrastrar = rectángulo.
// Funciona con ratón y con el dedo.
// Botón lateral del lápiz (S Pen de Samsung y similares) o punta de goma: borra mientras
// se mantiene presionado, con cualquier herramienta. buttons: 2 = botón lateral, 32 = goma.
const penErases = (ev) => ev.pointerType === "pen" && !!((ev.buttons & 2) || (ev.buttons & 32) || ev.button === 2 || ev.button === 5);

function onPagePointerDown(ev) {
  state.lastPointer = ev.pointerType;
  const penEraser = penErases(ev) && !!state.pdf && !state.readOnly;
  if (!state.adding && !penEraser) return;
  ev.preventDefault();
  const div = ev.currentTarget;
  const svg = div.querySelector("svg.shapes");
  const aspect = +div.dataset.aspect || 1.414;
  const r = div.getBoundingClientRect();
  const fx = (x) => Math.min(1, Math.max(0, (x - r.left) / r.width));
  const fy = (y) => Math.min(1, Math.max(0, (y - r.top) / r.height));
  const tool = penEraser ? "eraser" : state.tool;
  state.drawing = true;
  if (tool === "eraser") {
    const page = +div.dataset.page, gone = new Set();
    const rub = (e) => {
      const x = e.clientX - r.left, y = e.clientY - r.top;
      for (const c of inks()) {
        if (c.page !== page || gone.has(c.id) || !inkHit(c, x, y, r)) continue;
        gone.add(c.id);
        div.querySelector(`.inkmark[data-id="${CSS.escape(c.id)}"]`)?.classList.add("erasing");
      }
    };
    const end = () => {
      state.drawing = false; state.cancelDraw = null;
      state.erasedAt = Date.now();   // evita que el clic al soltar abra "¿Borrar este trazo?"
      div.removeEventListener("pointermove", rub); div.removeEventListener("pointerup", end); div.removeEventListener("pointercancel", end);
      eraseMany(gone);
    };
    rub(ev);
    safe(() => div.setPointerCapture(ev.pointerId));
    div.addEventListener("pointermove", rub); div.addEventListener("pointerup", end); div.addEventListener("pointercancel", end);
    // Un segundo dedo (zoom o desplazamiento) anula lo que el primero iba a borrar.
    if (!penEraser) state.cancelDraw = () => {
      state.cancelDraw = null; state.drawing = false;
      div.removeEventListener("pointermove", rub); div.removeEventListener("pointerup", end); div.removeEventListener("pointercancel", end);
      for (const id of gone) div.querySelector(`.inkmark[data-id="${CSS.escape(id)}"]`)?.classList.remove("erasing");
      gone.clear();
    };
    return;
  }
  const x0 = fx(ev.clientX), y0 = fy(ev.clientY);
  let x1 = x0, y1 = y0;
  const pts = [[x0, y0]];
  const round = (v) => +v.toFixed(4);
  const me = auth.account?.name || "Yo";
  let preview = null;
  const inkTool = tool === "highlight" || tool === "ink" || tool === "inkline";
  const straight = inkTool && isStraight(tool);
  const geom = () => {
    if (inkTool) {
      const P = straight ? [[x0, y0], [x1, y1]] : pts;
      const xs = P.map((p) => p[0]), ys = P.map((p) => p[1]);
      const mx = Math.min(...xs), my = Math.min(...ys);
      return { shape: tool === "highlight" ? "highlight" : "ink", color: colorOf(tool), width: widthOf(tool), x: mx, y: my, w: Math.max(...xs) - mx, h: Math.max(...ys) - my, points: P };
    }
    const kind = tool === "pin" ? "rect" : tool;
    if (kind === "text") return { shape: "text", color: textPrefs.color, x: Math.min(x0, x1), y: Math.min(y0, y1), w: Math.abs(x1 - x0), h: Math.abs(y1 - y0) };
    if (kind === "line" || kind === "arrow") return { shape: kind, x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
    if (kind === "pen") {
      const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
      const mx = Math.min(...xs), my = Math.min(...ys);
      return { shape: "pen", x: mx, y: my, w: Math.max(...xs) - mx, h: Math.max(...ys) - my, points: pts };
    }
    return { shape: kind, x: Math.min(x0, x1), y: Math.min(y0, y1), w: Math.abs(x1 - x0), h: Math.abs(y1 - y0) };
  };
  const redraw = () => {
    preview?.remove();
    preview = drawShape(svg, aspect, geom(), authorColor(me));
    preview.setAttribute("class", inkTool ? "shape saving" : "shape drawing");
  };
  let frame = 0;
  const move = (e) => {
    x1 = fx(e.clientX); y1 = fy(e.clientY);
    if (tool === "pen" || tool === "highlight" || tool === "ink") {
      // Todos los puntos que el lápiz o el dedo entregó entre dos cuadros (más fieles a la mano).
      const evs = (e.getCoalescedEvents && e.getCoalescedEvents()) || [];
      let added = false;
      for (const ce of evs.length ? evs : [e]) {
        const cx = fx(ce.clientX), cy = fy(ce.clientY);
        const [lx, ly] = pts[pts.length - 1];
        if (Math.hypot((cx - lx) * r.width, (cy - ly) * r.height) < 1.5) continue;
        pts.push([+cx.toFixed(4), +cy.toFixed(4)]); added = true;
      }
      if (!added) return;
    }
    if (!frame) frame = requestAnimationFrame(() => { frame = 0; if (state.drawing) redraw(); });
  };
  const up = () => {
    state.drawing = false; state.cancelDraw = null;
    div.removeEventListener("pointermove", move);
    div.removeEventListener("pointerup", up);
    div.removeEventListener("pointercancel", up);
    if (frame) { cancelAnimationFrame(frame); frame = 0; }
    const g = geom();
    const size = Math.hypot(g.w * r.width, g.h * r.height);
    if (inkTool) {
      // Destacador y lápiz: se guarda al soltar y la herramienta sigue activa.
      if (size < 4) { preview?.remove(); return; }
      const P = straight ? g.points : simplify(g.points, 0.0004);
      preview?.remove();   // saveInk lo dibuja de inmediato con los mismos puntos y curvas
      saveInk({ page: +div.dataset.page, shape: g.shape, color: g.color, width: g.width, x: round(g.x), y: round(g.y), w: round(g.w), h: round(g.h),
        points: P.map(([a, b]) => [+a.toFixed(4), +b.toFixed(4)]) });
      return;
    }
    if (tool === "text") {
      // Cuadro de texto: arrastrar = cuadro de ese tamaño; tocar = cuadro de ancho por defecto.
      preview?.remove();
      const tap = g.w * r.width < 24 || g.h * r.height < 12;
      const w = tap ? Math.min(0.3, 1 - Math.min(x0, 0.95)) : g.w;
      const box = tap ? { x: Math.min(x0, 1 - w), y: y0, w, h: 0 } : g;
      openTextDialog({ page: +div.dataset.page, x: round(box.x), y: round(box.y), w: round(box.w), h: round(box.h) });
      return;
    }
    const small = g.shape === "line" || g.shape === "arrow" || g.shape === "pen"
      ? size < 10 : (Math.abs(g.w) * r.width < 10 || Math.abs(g.h) * r.height < 10);
    let pending;
    if (small) {
      preview?.remove(); preview = null;
      if (tool !== "pin") return;            // forma demasiado pequeña: no se crea
      pending = { shape: "pin", x: round(x0), y: round(y0), w: 0, h: 0 };
    } else {
      pending = { shape: g.shape, x: round(g.x), y: round(g.y), w: round(g.w), h: round(g.h) };
      if (g.points) pending.points = simplify(g.points, 0.002).map(([a, b]) => [+a.toFixed(4), +b.toFixed(4)]);
    }
    state.pending = { ...pending, page: +div.dataset.page, box: preview };
    $("dlgPage").textContent = `· página ${state.pending.page}${pending.shape !== "pin" ? " · " + SHAPES[pending.shape] : ""}`;
    $("commentText").value = "";
    $("commentDialog").showModal();
    $("commentText").focus();
  };
  safe(() => div.setPointerCapture(ev.pointerId));
  div.addEventListener("pointermove", move);
  div.addEventListener("pointerup", up);
  div.addEventListener("pointercancel", up);
  // Un segundo dedo (pellizco) descarta el trazo en curso.
  state.cancelDraw = () => {
    state.cancelDraw = null; state.drawing = false;
    div.removeEventListener("pointermove", move);
    div.removeEventListener("pointerup", up);
    div.removeEventListener("pointercancel", up);
    preview?.remove();
  };
}

// Reduce los puntos de un trazo libre (Ramer–Douglas–Peucker) para que quepa holgado en SharePoint.
function simplify(points, eps) {
  if (points.length < 3) return points;
  const [ax, ay] = points[0], [bx, by] = points[points.length - 1];
  const dx = bx - ax, dy = by - ay, len = Math.hypot(dx, dy) || 1e-9;
  let maxD = 0, idx = 0;
  for (let i = 1; i < points.length - 1; i++) {
    const d = Math.abs(dy * points[i][0] - dx * points[i][1] + bx * ay - by * ax) / len;
    if (d > maxD) { maxD = d; idx = i; }
  }
  if (maxD <= eps) return [points[0], points[points.length - 1]];
  return [...simplify(points.slice(0, idx + 1), eps).slice(0, -1), ...simplify(points.slice(idx), eps)];
}

$("commentDialog").addEventListener("close", async () => {
  const dlg = $("commentDialog");
  let text = $("commentText").value.trim();
  const p = state.pending; state.pending = null;
  p?.box?.remove();
  if (dlg.returnValue !== "ok" || !text || !p) return;
  const draft = {
    page: p.page, x: p.x, y: p.y, w: p.w, h: p.h, shape: p.shape, points: p.points || null, text,
    docId: state.doc.id, docName: state.doc.name, version: state.doc.version || null, status: "Abierto",
  };
  setAdding(false);
  try {
    const saved = await state.store.add(draft);
    state.comments.push(saved);
    histAdd(draft.shape && draft.shape !== "pin" ? SHAPES[draft.shape] : "comentario", [saved]);
    sortComments();
    select(saved.id, false);
    live.notify();
  } catch (e) { failSave(e); }
});

// ---------- En vivo ----------
// SharePoint no avisa al navegador sin un servidor propio, así que el visor consulta
// la lista cada LIVE_MS mientras la pestaña está visible y redibuja si algo cambió.
// Entre pestañas del mismo navegador el aviso es inmediato (BroadcastChannel / storage).
const LIVE_MS = 3000;
const live = {
  busy: false,
  bc: safe(() => new BroadcastChannel("visor-pdf-live")),
  sig: (list) => list.map((c) => `${c.id}|${c.modified || ""}|${c.status}|${c.text}`).sort().join("\n"),
  // No refresca mientras alguien dibuja, escribe o tiene un diálogo abierto.
  paused: () => !!(state.drawing || state.pending || state.replyTo || $("commentDialog").open || $("textDialog").open ||
    document.activeElement?.closest?.("#commentList,dialog")),
  notify() { safe(() => this.bc?.postMessage({ docId: state.doc?.id })); },
  async tick() {
    if (outbox.count() && navigator.onLine && !outbox.syncing && !this.paused()) { await syncNow(); return; }
    if (!state.doc || state.readOnly || document.hidden || this.busy || this.paused()) return;
    if (state.doc.id.startsWith("sp:") && state.store.kind !== "sharepoint") return;
    this.busy = true;
    try {
      const docId = state.doc.id;
      const list = await state.store.list(docId);
      if (state.doc?.id !== docId || this.paused()) return;
      if (this.sig(list) === this.sig(state.comments)) return;
      state.comments = list;
      if (state.selected && !list.some((c) => c.id === state.selected)) state.selected = null;
      sortComments(); renderList(); drawMarks();
      if (state.store.kind === "sharepoint") offline.put("comments", docId, JSON.stringify(list.filter((c) => !c.pending)));
    } catch (e) { console.warn("En vivo:", e.message); }
    finally { this.busy = false; }
  },
  start() {
    setInterval(() => this.tick(), LIVE_MS);
    document.addEventListener("visibilitychange", () => this.tick());
    window.addEventListener("focus", () => this.tick());
    window.addEventListener("storage", (e) => { if (e.key === "visor.comments") this.tick(); });
    if (this.bc) this.bc.onmessage = (e) => { if (e.data?.docId && e.data.docId === state.doc?.id) this.tick(); };
  },
};

function setAdding(on, tool) {
  if (on && state.readOnly) { offlineNotice(); return; }
  if (tool) state.tool = tool;
  state.adding = on && !!state.pdf;
  $("viewer").classList.toggle("adding", state.adding);
  $("viewer").classList.toggle("eraser", state.adding && state.tool === "eraser");
  document.querySelectorAll("#tools [data-tool]").forEach((b) =>
    b.classList.toggle("active", state.adding && b.dataset.tool === state.tool));
}

function esc(s) { return String(s).replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch])); }

// ---------- Abrir documentos ----------
async function openLocalFile(file) {
  const data = new Uint8Array(await file.arrayBuffer());
  // Un archivo local no tiene id estable: se identifica por nombre y tamaño.
  await openPdf(data, { id: `local:${file.name}:${file.size}`, name: file.name, meta: "archivo local" });
}

// Abre un PDF de SharePoint. Si no hay red o no hay token, abre la última copia en caché.
async function openSharePointItem(driveId, itemId, versionId) {
  const docId = `sp:${driveId}:${itemId}`;
  const cacheId = versionId ? `${driveId}:${itemId}@${versionId}` : `${driveId}:${itemId}`;
  setStatus("Abriendo documento…");
  loader.show("Abriendo documento…");
  try {
    if (!(state.store instanceof SyncStore)) { const e = new Error("Sin sesión"); e.noToken = true; throw e; }
    const [{ meta, data }, versions] = await Promise.all([
      state.store.download(driveId, itemId, versionId, (got, total, meta) => {
        if (!got) loader.step(`Descargando ${meta.name}`);
        loader.bytes(got, total);
      }),
      state.store.versions(driveId, itemId),
    ]);
    const latest = versions[0]?.id || null;
    const version = versionId || latest;
    const modAt = versions.find((v) => v.id === version)?.lastModifiedDateTime || meta.lastModifiedDateTime;
    const mod = new Date(modAt).toLocaleDateString("es");
    const doc = {
      id: docId, name: meta.name, drive: driveId, item: itemId, versions, latest, version,
      meta: `SharePoint · ${version ? "v" + version + (version !== latest ? " (anterior)" : "") + " · " : ""}modificado ${mod}`,
    };
    offline.put("doc", cacheId, data.slice(), { name: meta.name, version, latest, versions, lastModified: meta.lastModifiedDateTime });
    await openPdf(data, doc);
    const q = new URLSearchParams({ drive: driveId, item: itemId });
    if (versionId && versionId !== latest) q.set("version", versionId);
    const volver = new URLSearchParams(location.search).get("volver");
    if (volver) q.set("volver", volver);
    history.replaceState(null, "", "?" + q);
  } catch (e) {
    const c = await offline.get("doc", cacheId) || (!versionId && await savedByExplorer(driveId, itemId));
    if (c) {
      const data = new Uint8Array(await c.res.arrayBuffer());
      const m = c.meta;
      await openPdf(data, {
        id: docId, name: m.name, drive: driveId, item: itemId, cached: true, cachedAt: m.cachedAt,
        versions: m.versions || [], latest: m.latest, version: m.version,
        meta: `copia sin conexión${m.version ? " · v" + m.version : ""}`,
      });
      if (!state.readOnly) offlineNotice();
      return;
    }
    if (e.noToken && auth.enabled && navigator.onLine) {
      setStatus("Tu sesión caducó. Inicia sesión para abrir el documento.", "err", { label: "Iniciar sesión", run: () => auth.login() });
      loader.fail("Tu sesión caducó. Inicia sesión para abrir el documento.");
    } else if (e.offline || !navigator.onLine) {
      setStatus("Sin conexión y este documento no está guardado en el dispositivo. Ábrelo una vez con conexión para tenerlo disponible.", "err");
      loader.fail("Sin conexión y este documento no está guardado en el dispositivo.");
    } else {
      setStatus("No se pudo abrir el documento: " + e.message, "err");
      loader.fail("No se pudo abrir el documento: " + e.message);
    }
  }
}

// Copia guardada con "Guardar sin conexión" del explorador (caché "absolute-offline").
async function savedByExplorer(driveId, itemId) {
  if (!("caches" in window)) return null;
  try {
    const r = await (await caches.open("absolute-offline")).match(`${GRAPH}/drives/${driveId}/items/${itemId}/content`);
    if (!r) return null;
    const ix = await (await caches.open("absolute-offline")).match(new URL("/__sin-conexion__/indice.json", location.origin).href);
    const e = ix ? (await ix.json()).archivos?.[`${driveId}:${itemId}`] : null;
    return { res: r, meta: { name: e?.name || "Documento", cachedAt: r.headers.get("x-absolute-guardado"), versions: [] } };
  } catch { return null; }
}

async function openUrl(url) {
  setStatus("Descargando documento…");
  loader.show("Descargando documento…");
  try {
    const res = await fetch(url);
    if (!res.ok) throw new Error(res.status + " " + res.statusText);
    const data = await readWithProgress(res, 0, (g, t) => loader.bytes(g, t));
    await openPdf(data, { id: `url:${url}`, name: decodeURIComponent(url.split("/").pop().split("?")[0]) || url, meta: "enlace" });
  } catch (e) { setStatus("No se pudo abrir el enlace: " + e.message, "err"); loader.fail("No se pudo abrir el enlace: " + e.message); }
}

// Explorador simple de la biblioteca de SharePoint
async function browse(driveId, itemId, trail) {
  const ul = $("spFiles");
  ul.innerHTML = `<li class="muted">Cargando…</li>`;
  $("spBreadcrumb").textContent = ["Biblioteca", ...trail.map((t) => t.name)].join(" / ");
  try {
    const items = (await state.store.children(driveId, itemId))
      .filter((i) => i.folder || /\.pdf$/i.test(i.name))
      .sort((a, b) => (!!b.folder - !!a.folder) || a.name.localeCompare(b.name));
    ul.innerHTML = "";
    if (trail.length) {
      const up = document.createElement("li"); up.innerHTML = window.absIc("arrow-up") + " Subir";
      up.onclick = () => { const t = trail.slice(0, -1); browse(driveId, t.at(-1)?.id, t); };
      ul.appendChild(up);
    }
    if (!items.length) ul.insertAdjacentHTML("beforeend", `<li class="muted">No hay PDF en esta carpeta.</li>`);
    for (const i of items) {
      const li = document.createElement("li");
      li.innerHTML = window.absIc(i.folder ? "folder" : "file") + " "; li.append(i.name);
      li.onclick = () => {
        if (i.folder) browse(driveId, i.id, [...trail, { id: i.id, name: i.name }]);
        else { $("spDialog").close(); openSharePointItem(driveId, i.id); }
      };
      ul.appendChild(li);
    }
  } catch (e) { ul.innerHTML = ""; ul.insertAdjacentHTML("beforeend", `<li class="muted">Error: ${esc(e.message)}</li>`); }
}

// ---------- Volver a la carpeta ----------
// El visor no cierra sesión: vuelve a la carpeta del explorador de donde vino el documento.
// Orden: ?volver= (lo pone el explorador), la página anterior si es del explorador, la última
// carpeta recordada en esta pestaña, o el explorador sin carpeta.
function sameOriginPath(u) {
  if (!u) return null;
  try {
    const url = new URL(u, location.href);
    return url.origin === location.origin ? url.pathname + url.search + url.hash : null;
  } catch { return null; }
}
function setupBackButton() {
  const q = new URLSearchParams(location.search);
  let back = q.get("volver") ? sameOriginPath(q.get("volver")) : null;
  if (!back && document.referrer) {
    const ref = sameOriginPath(document.referrer);
    if (ref && /\/sharepoint\//.test(new URL(ref, location.href).pathname)) back = ref;
  }
  if (back) safe(() => sessionStorage.setItem("visor.volver", back));
  else back = safe(() => sessionStorage.getItem("visor.volver"));
  $("backBtn").href = back || "../sharepoint/explorador.html";
}

// ---------- Arranque ----------
async function main() {
  // El service worker (/sw.js) guarda el visor para abrirlo sin red, aunque se entre directo aquí.
  if ("serviceWorker" in navigator && !navigator.serviceWorker.controller && !WORKER) {
    navigator.serviceWorker.register("/sw.js", { scope: "/" }).catch(() => {});
  }
  state.cfg = await loadSharedAuthConfig();
  try { await auth.init(state.cfg); } catch (e) { console.error(e); setStatus("Error de inicio de sesión: " + e.message, "err"); }

  const useSp = auth.enabled && auth.account;
  state.store = useSp ? new SyncStore(new SharePointStore(state.cfg)) : new LocalStore();
  if (WORKER) return startWorker();
  renderPendingBadge();
  $("modeBadge").textContent = useSp ? "SharePoint" : "local";
  $("modeBadge").classList.toggle("sp", !!useSp);
  $("spBrowseBtn").hidden = !useSp;
  $("loginBtn").hidden = !auth.enabled || !!auth.account;
  setupBackButton();
  $("userName").textContent = auth.account?.name || auth.account?.username || "";
  if (!auth.enabled) setStatus("Modo local: los comentarios se guardan solo en este navegador. Configura config.js para usar SharePoint.");
  else if (!auth.account) setStatus("Inicia sesión con tu cuenta de Microsoft 365 para guardar comentarios en SharePoint.");
  renderList();
  live.start();
  paintToolColors();

  // Restaura la consulta tras volver de la redirección de login
  const back = safe(() => sessionStorage.getItem("visor.return"));
  if (back && !location.search) { safe(() => sessionStorage.removeItem("visor.return")); history.replaceState(null, "", back); }
  // Acepta ?drive=&item= y también ?driveId=&itemId= (enlaces del explorador).
  const q = new URLSearchParams(location.search);
  const drive = q.get("drive") || q.get("driveId");
  const item = q.get("item") || q.get("itemId");
  const version = q.get("version") || q.get("versionId");
  if (drive && item) openSharePointItem(drive, item, version);   // sin sesión intenta la caché
  else if (q.get("file")) openUrl(q.get("file"));
  else if (q.get("compartido")) openShared(q.get("compartido"));
  else if (!state.doc && !$("loader").hidden) { $("loader").hidden = true; $("emptyState").hidden = false; }
}

// PDF recibido en la app nativa desde otra app ("Abrir con" / Compartir): lo entrega
// /compartido/app-nativa.js. Se abre como archivo local (comentarios en este equipo).
async function openShared(id) {
  if (!window.AbsoluteNativo?.enApp) { loader.fail("Este enlace sólo funciona dentro de la app Absolute."); return setStatus("Este enlace sólo funciona dentro de la app Absolute.", "err"); }
  setStatus("Abriendo el PDF recibido…");
  loader.show("Abriendo el PDF recibido…");
  try { await openLocalFile(await window.AbsoluteNativo.leerCompartido(id)); }
  catch (e) { setStatus("No se pudo abrir el PDF recibido: " + (e.message || e), "err"); loader.fail("No se pudo abrir el PDF recibido."); }
}

$("fileInput").onchange = (e) => e.target.files[0] && openLocalFile(e.target.files[0]);
$("loginBtn").onclick = () => auth.login();

$("spBrowseBtn").onclick = async () => {
  $("spDialog").showModal();
  try {
    const d = await state.store.drive();
    const start = (state.cfg.startFolder || "").replace(/^\/|\/$/g, "");
    let folder = null;
    if (start) folder = await graph(`/drives/${d.id}/root:/${start.split("/").map(encodeURIComponent).join("/")}?$select=id,name`).catch(() => null);
    browse(d.id, folder?.id || null, folder ? [{ id: folder.id, name: folder.name }] : []);
  }
  catch (e) { $("spFiles").innerHTML = `<li class="muted">Error: ${esc(e.message)}</li>`; }
};
$("prevBtn").onclick = () => goToPage(Math.max(1, +$("pageInput").value - 1));
$("nextBtn").onclick = () => goToPage(Math.min(state.pdf?.numPages || 1, +$("pageInput").value + 1));
$("pageInput").onchange = (e) => goToPage(+e.target.value);
$("zoomIn").onclick = () => setZoom(state.scale * 1.2);
$("zoomOut").onclick = () => setZoom(state.scale / 1.2);
// ---------- Menú ⋮ (modo embebido) ----------
// Dentro de la vista previa del explorador, las acciones del archivo (propiedades,
// versiones, subir nueva versión, descargar…) viven aquí y las ejecuta el explorador.
const MORE_LABELS = {
  full: "Abrir en pantalla completa", props: "Propiedades", versions: "Versiones",
  newVersion: "Subir nueva versión", download: "Descargar",
};
let moreItems = [];
if (EMBED && window.parent !== window) {
  window.addEventListener("message", (e) => {
    if (e.origin !== location.origin || e.source !== window.parent || !Array.isArray(e.data?.visorMenuItems)) return;
    moreItems = e.data.visorMenuItems.filter((a) => MORE_LABELS[a]);
    $("moreBtn").hidden = !moreItems.length;
  });
  safe(() => window.parent.postMessage({ visorMenu: "hello" }, location.origin));
}
$("moreBtn").onclick = () => {
  if ($("morePop")) return $("morePop").remove();
  const pop = document.createElement("div");
  pop.id = "morePop"; pop.className = "color-pop more-pop"; pop.setAttribute("role", "menu");
  pop.innerHTML = moreItems.map((a) => `<button type="button" role="menuitem" data-a="${a}">${MORE_LABELS[a]}</button>`).join("");
  document.body.appendChild(pop);
  const r = $("moreBtn").getBoundingClientRect();
  pop.style.left = Math.max(8, Math.min(innerWidth - pop.offsetWidth - 8, r.right - pop.offsetWidth)) + "px";
  pop.style.top = r.bottom + 6 + "px";
  pop.onclick = (e) => {
    const a = e.target.closest("[data-a]")?.dataset.a; if (!a) return;
    pop.remove();
    if (!EMBED) { if (a === "download") descargar(); return; }
    safe(() => window.parent.postMessage({ visorMenu: a }, location.origin));
  };
  setTimeout(() => document.addEventListener("pointerdown", function off(e) {
    if (!pop.contains(e.target) && e.target.closest("#moreBtn") == null) { pop.remove(); document.removeEventListener("pointerdown", off, true); }
  }, true));
};

// Descargar desde el visor a pantalla completa (dentro del explorador lo hace el explorador).
// Si la versión abierta tiene comentarios, pregunta "Original" o "Con comentarios".
async function descargar() {
  const d = state.doc; if (!d || !state.bytes) return;
  let name = d.version && d.latest && d.version !== d.latest
    ? d.name.replace(/(\.[^.]+)?$/, (ext) => ` (v${d.version})${ext}`) : d.name;
  let bytes = state.bytes;
  const marks = deVersion(state.comments, d.version || null);
  if (marks.length) {
    const ch = await preguntarDescarga(d.name);
    if (!ch) return;
    if (ch === "comentarios") {
      try {
        setStatus("Preparando el PDF con comentarios…");
        bytes = await pdfConComentarios(state.bytes.slice(), marks);
        name = nombreConComentarios(name);
        setStatus("");
      } catch (e) { return setStatus("No se pudo preparar el PDF con comentarios: " + e.message, "err"); }
    }
  }
  const file = new File([bytes], name, { type: "application/pdf" });
  const ios = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
  if (ios && navigator.canShare?.({ files: [file] })) {
    try { return await navigator.share({ files: [file] }); } catch (e) { if (e.name === "AbortError") return; }
  }
  const url = URL.createObjectURL(file), a = document.createElement("a");
  a.href = url; a.download = name; a.rel = "noopener";
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

// Mantener presionado (o clic derecho) el destacador o el lápiz abre el selector de color.
let pressTimer = null, longPressed = false;
const hasColor = (b) => ["highlight", "ink", "inkline"].includes(b?.dataset.tool);
$("tools").addEventListener("pointerdown", (e) => {
  const b = e.target.closest("[data-tool]"); longPressed = false;
  if (!hasColor(b)) return;
  pressTimer = setTimeout(() => { longPressed = true; openColorPicker(b); }, 450);
});
["pointerup", "pointerleave", "pointercancel"].forEach((t) => $("tools").addEventListener(t, () => clearTimeout(pressTimer)));
// El botón lateral del lápiz también abre el menú contextual: sobre las páginas se evita.
$("viewer").addEventListener("contextmenu", (e) => { if (e.target.closest(".page") && (e.pointerType === "pen" || state.lastPointer === "pen")) e.preventDefault(); });
$("tools").addEventListener("contextmenu", (e) => {
  const b = e.target.closest("[data-tool]"); if (!hasColor(b)) return;
  e.preventDefault(); clearTimeout(pressTimer); longPressed = true; openColorPicker(b);
});
$("tools").addEventListener("click", (e) => {
  const b = e.target.closest("[data-tool]"); if (!b) return;
  if (longPressed) { longPressed = false; return; }
  setAdding(!(state.adding && state.tool === b.dataset.tool), b.dataset.tool);
});
// En pantalla ancha el panel se oculta/muestra; en el celular se abre encima.
// Celular, o tablet en vertical: el panel de comentarios se abre encima del documento.
const isNarrow = () => matchMedia("(max-width: 760px), (pointer: coarse) and (max-width: 1000px) and (orientation: portrait)").matches;
$("closeSide").onclick = () => {
  if (isNarrow()) $("side").classList.remove("open");
  else document.body.classList.add("side-collapsed");
};
// En pantallas angostas el panel tapa la barra: tocar fuera del panel lo cierra.
document.addEventListener("pointerdown", (e) => {
  const side = $("side");
  if (isNarrow() && side.classList.contains("open") && !side.contains(e.target) && !$("toggleSide").contains(e.target)) side.classList.remove("open");
}, true);
$("toggleSide").onclick = () => {
  if (isNarrow()) $("side").classList.toggle("open");
  else document.body.classList.toggle("side-collapsed");
};
$("filter").onchange = (e) => { state.filter = e.target.value; renderList(); drawMarks(); };
$("versionSel").onchange = (e) => {
  const d = state.doc; if (!d?.drive) return;
  openSharePointItem(d.drive, d.item, e.target.value === d.latest ? null : e.target.value);
};
$("onlyThisVersion").onchange = (e) => { state.allVersions = !e.target.checked; renderList(); drawMarks(); };
document.addEventListener("keydown", (e) => { if (e.key === "Escape") setAdding(false); });

// Número de página actual según el scroll
$("viewer").addEventListener("scroll", () => {
  const v = $("viewer"); const mid = v.scrollTop + v.clientHeight / 3;
  for (const div of document.querySelectorAll(".page")) {
    if (div.offsetTop + div.offsetHeight > mid) { $("pageInput").value = div.dataset.page; break; }
  }
}, { passive: true });

// Arrastrar y soltar
const viewer = $("viewer");
viewer.addEventListener("dragover", (e) => { e.preventDefault(); viewer.classList.add("drag"); });
viewer.addEventListener("dragleave", () => viewer.classList.remove("drag"));
viewer.addEventListener("drop", (e) => {
  e.preventDefault(); viewer.classList.remove("drag");
  const f = e.dataTransfer.files[0];
  if (f && f.type === "application/pdf") openLocalFile(f);
});

// En pantallas que se achican (rotar el celular), ajusta al ancho.
let resizeT;
window.addEventListener("resize", () => {
  clearTimeout(resizeT);
  resizeT = setTimeout(async () => {
    if (!state.pdf) return;
    const w = (await state.pdf.getPage(1)).getViewport({ scale: 1 }).width;
    const avail = $("viewer").clientWidth - 16;
    if (w * state.scale > avail) setZoom(avail / w);
  }, 200);
});
window.addEventListener("online", async () => {
  renderPendingBadge();
  if (WORKER) return;
  await syncNow();
  if (state.doc?.cached) setStatus("Conexión recuperada.", "info", { label: "Actualizar", run: () => location.reload() });
});
window.addEventListener("offline", () => { renderPendingBadge(); $("liveBadge").hidden = true; });

// ---------- Modo trabajo (iframe oculto del explorador y del portal) ----------
// ?trabajo=1: no muestra nada; recibe pedidos por postMessage del mismo origen:
//  { tipo: "precargar", drive, item, datos?, nombre?, modificado? } → guarda el PDF y sus
//     comentarios en la caché del visor, para abrirlo y comentar sin conexión.
//  { tipo: "sincronizar" } → envía los comentarios pendientes. Responde { quedan }.
async function precargar({ drive, item, datos, nombre, modificado }) {
  const docId = `sp:${drive}:${item}`;
  const versions = await state.store.versions(drive, item);
  const latest = versions[0]?.id || null;
  let data = datos ? new Uint8Array(datos) : null, name = nombre, lastModified = modificado;
  if (!data) {
    const r = await state.store.download(drive, item);
    data = r.data; name = r.meta.name; lastModified = r.meta.lastModifiedDateTime;
  }
  await offline.put("doc", `${drive}:${item}`, data, { name, version: latest, latest, versions, lastModified });
  const comments = await state.store.sp.list(docId);
  await offline.put("comments", docId, JSON.stringify(comments));
  return { comentarios: comments.length };
}

function startWorker() {
  document.body.hidden = true;
  window.addEventListener("message", async (e) => {
    if (e.origin !== location.origin || e.source !== parent) return;
    const d = e.data || {};
    try {
      if (!(state.store instanceof SyncStore)) throw new Error("Sin sesión de Microsoft 365");
      let r = {};
      if (d.tipo === "precargar") r = await precargar(d);
      else if (d.tipo === "sincronizar") r = { quedan: await outbox.sync(state.store) };
      parent.postMessage({ id: d.id, ok: true, ...r }, location.origin);
    } catch (err) {
      parent.postMessage({ id: d.id, error: err.message || String(err) }, location.origin);
    }
  });
  parent.postMessage({ tipo: "visor-listo" }, location.origin);
}

main();
