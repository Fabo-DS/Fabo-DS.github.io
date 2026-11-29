// Visor PDF con comentarios — Absolute
// PDF.js para mostrar el documento; comentarios en una lista de SharePoint
// (vía Microsoft Graph) o, sin configuración, en el navegador (modo local).
import * as pdfjsLib from "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs";
pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs";

const $ = (id) => document.getElementById(id);
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["Sites.ReadWrite.All"];          // leer/escribir ítems y archivos
const SCOPES_MANAGE = ["Sites.Manage.All"];      // solo para crear la lista

// ---------- Configuración ----------
// Si existe /config/auth.js (config compartida de la plataforma), sus valores
// de Entra ID tienen prioridad sobre los de config.js.
async function loadSharedAuthConfig() {
  await new Promise((resolve) => {
    const s = document.createElement("script");
    s.src = "/config/auth.js";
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
    sessionStorage.setItem("visor.return", location.search);
    return this.msal.loginRedirect({ scopes: SCOPES });
  },
  logout() {
    if (window.AbsoluteAuth) return window.AbsoluteAuth.logout();
    return this.msal.logoutRedirect({ account: this.account });
  },
  async token(scopes = SCOPES) {
    if (window.AbsoluteAuth) return window.AbsoluteAuth.getToken(scopes);
    try {
      const r = await this.msal.acquireTokenSilent({ scopes, account: this.account });
      return r.accessToken;
    } catch (e) {
      sessionStorage.setItem("visor.return", location.search);
      await this.msal.acquireTokenRedirect({ scopes, account: this.account });
      throw e;
    }
  },
};

async function graph(path, { method = "GET", body, scopes, headers = {}, raw = false } = {}) {
  const token = await auth.token(scopes);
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

// ---------- Almacenes de comentarios ----------
// Forma común de un comentario:
// { id, docId, docName, page, x, y, text, status: "Abierto"|"Resuelto", author, created }
// x, y son fracciones (0–1) del ancho/alto de la página, así no dependen del zoom.

class LocalStore {
  constructor() { this.kind = "local"; }
  _all() { try { return JSON.parse(localStorage.getItem("visor.comments") || "[]"); } catch { return []; } }
  _save(a) { localStorage.setItem("visor.comments", JSON.stringify(a)); }
  async list(docId) { return this._all().filter((c) => c.docId === docId); }
  async add(c) {
    const item = { ...c, id: (crypto.randomUUID?.() || Date.now().toString(36) + Math.random().toString(36).slice(2)), author: "Yo (local)", created: new Date().toISOString() };
    this._save([...this._all(), item]); return item;
  }
  async update(id, patch) {
    const a = this._all(); const i = a.findIndex((c) => c.id === id);
    a[i] = { ...a[i], ...patch }; this._save(a); return a[i];
  }
  async remove(id) { this._save(this._all().filter((c) => c.id !== id)); }
}

// Columnas de la lista de SharePoint (nombres internos).
// SUPUESTO: este esquema es la primera propuesta; se puede ajustar.
const SP_COLUMNS = [
  { name: "DocumentoId", text: {}, indexed: true },
  { name: "DocumentoNombre", text: {} },
  { name: "Pagina", number: {} },
  { name: "PosX", number: {} },
  { name: "PosY", number: {} },
  { name: "Comentario", text: { allowMultipleLines: true } },
  { name: "Estado", choice: { choices: ["Abierto", "Resuelto"] }, defaultValue: { value: "Abierto" } },
];

class SharePointStore {
  constructor(cfg) { this.kind = "sharepoint"; this.cfg = cfg; this.siteId = null; this.listId = null; }
  async site() {
    if (!this.siteId) {
      const s = await graph(`/sites/${this.cfg.siteHostname}:${this.cfg.sitePath}`);
      this.siteId = s.id;
    }
    return this.siteId;
  }
  async list_() {
    if (this.listId) return this.listId;
    const siteId = await this.site();
    const name = this.cfg.commentsListName.replace(/'/g, "''");
    const r = await graph(`/sites/${siteId}/lists?$filter=displayName eq '${name}'&$select=id,displayName`);
    if (r.value?.length) return (this.listId = r.value[0].id);
    const err = new Error(`No existe la lista "${this.cfg.commentsListName}" en el sitio.`);
    err.code = "noList"; throw err;
  }
  async createList() {
    const siteId = await this.site();
    const l = await graph(`/sites/${siteId}/lists`, {
      method: "POST", scopes: SCOPES_MANAGE,
      body: { displayName: this.cfg.commentsListName, columns: SP_COLUMNS, list: { template: "genericList" } },
    });
    this.listId = l.id;
  }
  _map(it) {
    const f = it.fields || {};
    return {
      id: it.id, docId: f.DocumentoId, docName: f.DocumentoNombre,
      page: f.Pagina, x: f.PosX, y: f.PosY, text: f.Comentario,
      status: f.Estado || "Abierto",
      author: it.createdBy?.user?.displayName || "", created: it.createdDateTime,
    };
  }
  async list(docId) {
    const siteId = await this.site(); const listId = await this.list_();
    const id = docId.replace(/'/g, "''");
    let url = `/sites/${siteId}/lists/${listId}/items?$expand=fields&$top=500&$filter=fields/DocumentoId eq '${id}'`;
    const out = [];
    while (url) {
      // DocumentoId se crea indexada; el header cubre listas creadas a mano sin índice.
      const r = await graph(url, { headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" } });
      out.push(...r.value.map((it) => this._map(it)));
      url = r["@odata.nextLink"];
    }
    return out;
  }
  async add(c) {
    const siteId = await this.site(); const listId = await this.list_();
    const it = await graph(`/sites/${siteId}/lists/${listId}/items`, {
      method: "POST",
      body: { fields: {
        Title: c.text.slice(0, 80), DocumentoId: c.docId, DocumentoNombre: c.docName,
        Pagina: c.page, PosX: c.x, PosY: c.y, Comentario: c.text, Estado: "Abierto",
      } },
    });
    return this._map(it);
  }
  async update(id, patch) {
    const siteId = await this.site(); const listId = await this.list_();
    const fields = {};
    if (patch.status) fields.Estado = patch.status;
    if (patch.text != null) { fields.Comentario = patch.text; fields.Title = patch.text.slice(0, 80); }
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
  async download(driveId, itemId) {
    const meta = await graph(`/drives/${driveId}/items/${itemId}?$select=id,name,webUrl,lastModifiedDateTime`);
    const res = await graph(`/drives/${driveId}/items/${itemId}/content`, { raw: true });
    return { meta, data: new Uint8Array(await res.arrayBuffer()) };
  }
}

// ---------- Estado ----------
const state = {
  cfg: null, store: null, pdf: null, doc: null, // doc = { id, name, meta }
  scale: 1.2, comments: [], selected: null, adding: false, pending: null, filter: "all",
};

function setStatus(msg, kind = "info", action) {
  const el = $("status");
  if (!msg) { el.hidden = true; return; }
  el.hidden = false; el.className = "status" + (kind === "err" ? " err" : "");
  el.textContent = msg;
  if (action) {
    const a = document.createElement("button");
    a.className = "btn"; a.style.marginLeft = "8px"; a.textContent = action.label;
    a.onclick = action.run; el.appendChild(a);
  }
}

// ---------- Render del PDF ----------
let observer;
async function openPdf(data, doc) {
  state.pdf?.destroy();
  state.pdf = await pdfjsLib.getDocument({ data }).promise;
  state.doc = doc;
  state.selected = null;
  $("emptyState").hidden = true;
  $("docName").textContent = doc.name;
  $("docMeta").textContent = `${state.pdf.numPages} páginas` + (doc.meta ? ` · ${doc.meta}` : "");
  $("pageCount").textContent = state.pdf.numPages;
  $("pageInput").max = state.pdf.numPages;
  document.title = `${doc.name} · Visor PDF`;
  await layoutPages();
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
    div.innerHTML = `<span class="num">${n}</span>`;
    div.addEventListener("click", onPageClick);
    host.appendChild(div);
    observer.observe(div);
  }
  drawPins();
}

async function renderPage(div) {
  if (div.dataset.rendered === String(state.scale)) return;
  div.dataset.rendered = String(state.scale);
  const page = await state.pdf.getPage(+div.dataset.page);
  const vp = page.getViewport({ scale: state.scale });
  const ratio = window.devicePixelRatio || 1;
  const canvas = document.createElement("canvas");
  canvas.width = Math.floor(vp.width * ratio); canvas.height = Math.floor(vp.height * ratio);
  canvas.style.width = vp.width + "px"; canvas.style.height = vp.height + "px";
  await page.render({
    canvasContext: canvas.getContext("2d"), viewport: vp,
    transform: ratio !== 1 ? [ratio, 0, 0, ratio, 0, 0] : null,
  }).promise;
  div.querySelector("canvas")?.remove();
  div.prepend(canvas);
}

function setZoom(s) {
  if (!state.pdf) return;
  const viewer = $("viewer");
  const rel = viewer.scrollTop / (viewer.scrollHeight || 1);
  state.scale = Math.min(4, Math.max(0.3, s));
  updateZoomLabel();
  for (const div of document.querySelectorAll(".page")) {
    const n = +div.dataset.page;
    state.pdf.getPage(n).then((p) => {
      const vp = p.getViewport({ scale: state.scale });
      div.style.width = vp.width + "px"; div.style.height = vp.height + "px";
      if (div.getBoundingClientRect().bottom > -800 && div.getBoundingClientRect().top < innerHeight + 800) renderPage(div);
      else delete div.dataset.rendered, div.querySelector("canvas")?.remove();
    });
  }
  requestAnimationFrame(() => (viewer.scrollTop = rel * viewer.scrollHeight));
}
function updateZoomLabel() { $("zoomLabel").textContent = Math.round(state.scale / 1.2 * 100) + "%"; }

function goToPage(n) {
  const div = document.querySelector(`.page[data-page="${n}"]`);
  if (div) div.scrollIntoView({ behavior: "smooth", block: "start" });
}

// ---------- Comentarios ----------
async function loadComments() {
  if (!state.doc) return;
  const idle = state.store.kind === "local" ? "Modo local: los comentarios se guardan solo en este navegador." : "";
  setStatus(state.store.kind === "sharepoint" ? "Cargando comentarios de SharePoint…" : idle);
  try {
    state.comments = (await state.store.list(state.doc.id))
      .sort((a, b) => a.page - b.page || a.y - b.y || (a.created || "").localeCompare(b.created || ""));
    setStatus(idle);
  } catch (e) {
    state.comments = [];
    if (e.code === "noList") {
      setStatus(e.message, "err", { label: "Crear lista", run: async () => {
        try { setStatus("Creando lista…"); await state.store.createList(); await loadComments(); }
        catch (err) { setStatus("No se pudo crear la lista: " + err.message, "err"); }
      } });
    } else setStatus("No se pudieron cargar los comentarios: " + e.message, "err");
  }
  renderList(); drawPins();
}

function visible() {
  return state.comments.filter((c) => state.filter === "all" || c.status === state.filter);
}
function numberOf(c) { return state.comments.indexOf(c) + 1; }

function drawPins() {
  document.querySelectorAll(".pin").forEach((p) => p.remove());
  for (const c of visible()) {
    const div = document.querySelector(`.page[data-page="${c.page}"]`);
    if (!div) continue;
    const pin = document.createElement("div");
    pin.className = "pin" + (c.status === "Resuelto" ? " resolved" : "") + (state.selected === c.id ? " sel" : "");
    pin.style.left = c.x * 100 + "%"; pin.style.top = c.y * 100 + "%";
    pin.textContent = numberOf(c);
    pin.title = c.text;
    pin.onclick = (ev) => { ev.stopPropagation(); select(c.id, false); };
    div.appendChild(pin);
  }
}

function renderList() {
  const ol = $("commentList");
  ol.innerHTML = "";
  const list = visible();
  if (!state.doc) { ol.innerHTML = `<li class="empty-list">Abre un documento para ver sus comentarios.</li>`; return; }
  if (!list.length) { ol.innerHTML = `<li class="empty-list">Sin comentarios. Pulsa “+ Comentario” y haz clic en la página.</li>`; return; }
  for (const c of list) {
    const li = document.createElement("li");
    li.className = (c.status === "Resuelto" ? "resolved " : "") + (state.selected === c.id ? "sel" : "");
    li.dataset.id = c.id;
    const when = c.created ? new Date(c.created).toLocaleString("es", { dateStyle: "short", timeStyle: "short" }) : "";
    li.innerHTML = `
      <div class="meta"><span><span class="num">${numberOf(c)}</span>${esc(c.author || "")}</span><span>Pág. ${c.page} · ${when}</span></div>
      <div class="txt"></div>
      <div class="acts">
        <a data-act="toggle">${c.status === "Resuelto" ? "Reabrir" : "Resolver"}</a>
        <a data-act="edit">Editar</a>
        <a data-act="del">Eliminar</a>
      </div>`;
    li.querySelector(".txt").textContent = c.text;
    li.onclick = (ev) => {
      const act = ev.target.dataset.act;
      if (act) return onAction(act, c);
      select(c.id, true);
    };
    ol.appendChild(li);
  }
}

async function onAction(act, c) {
  try {
    if (act === "toggle") {
      const status = c.status === "Resuelto" ? "Abierto" : "Resuelto";
      await state.store.update(c.id, { status }); c.status = status;
    } else if (act === "edit") {
      const text = prompt("Editar comentario", c.text);
      if (text == null || !text.trim()) return;
      await state.store.update(c.id, { text: text.trim() }); c.text = text.trim();
    } else if (act === "del") {
      if (!confirm("¿Eliminar este comentario?")) return;
      await state.store.remove(c.id);
      state.comments = state.comments.filter((x) => x !== c);
    }
    renderList(); drawPins();
  } catch (e) { setStatus("No se pudo guardar el cambio: " + e.message, "err"); }
}

function select(id, scroll) {
  state.selected = id;
  renderList(); drawPins();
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

function onPageClick(ev) {
  if (!state.adding) return;
  const div = ev.currentTarget;
  const r = div.getBoundingClientRect();
  state.pending = {
    page: +div.dataset.page,
    x: +((ev.clientX - r.left) / r.width).toFixed(4),
    y: +((ev.clientY - r.top) / r.height).toFixed(4),
  };
  $("dlgPage").textContent = `· página ${state.pending.page}`;
  $("commentText").value = "";
  $("commentDialog").showModal();
  $("commentText").focus();
}

$("commentDialog").addEventListener("close", async () => {
  const dlg = $("commentDialog");
  const text = $("commentText").value.trim();
  if (dlg.returnValue !== "ok" || !text || !state.pending) { state.pending = null; return; }
  const draft = { ...state.pending, text, docId: state.doc.id, docName: state.doc.name, status: "Abierto" };
  state.pending = null;
  setAdding(false);
  try {
    const saved = await state.store.add(draft);
    state.comments.push(saved);
    state.comments.sort((a, b) => a.page - b.page || a.y - b.y);
    select(saved.id, false);
  } catch (e) { setStatus("No se pudo guardar el comentario: " + e.message, "err"); }
});

function setAdding(on) {
  state.adding = on && !!state.pdf;
  $("addModeBtn").classList.toggle("active", state.adding);
  $("viewer").classList.toggle("adding", state.adding);
  $("addModeBtn").textContent = state.adding ? "Clic en la página…" : "+ Comentario";
}

function esc(s) { return String(s).replace(/[&<>"]/g, (ch) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch])); }

// ---------- Abrir documentos ----------
async function openLocalFile(file) {
  const data = new Uint8Array(await file.arrayBuffer());
  // Un archivo local no tiene id estable: se identifica por nombre y tamaño.
  await openPdf(data, { id: `local:${file.name}:${file.size}`, name: file.name, meta: "archivo local" });
}

async function openSharePointItem(driveId, itemId) {
  setStatus("Descargando documento de SharePoint…");
  try {
    const { meta, data } = await state.store.download(driveId, itemId);
    const mod = new Date(meta.lastModifiedDateTime).toLocaleDateString("es");
    await openPdf(data, { id: `sp:${driveId}:${itemId}`, name: meta.name, meta: `SharePoint · modificado ${mod}` });
    history.replaceState(null, "", `?drive=${encodeURIComponent(driveId)}&item=${encodeURIComponent(itemId)}`);
  } catch (e) { setStatus("No se pudo abrir el documento: " + e.message, "err"); }
}

async function openUrl(url) {
  setStatus("Descargando documento…");
  try {
    const res = await fetch(url);
    if (!res.ok) throw new Error(res.status + " " + res.statusText);
    const data = new Uint8Array(await res.arrayBuffer());
    await openPdf(data, { id: `url:${url}`, name: decodeURIComponent(url.split("/").pop().split("?")[0]) || url, meta: "enlace" });
  } catch (e) { setStatus("No se pudo abrir el enlace: " + e.message, "err"); }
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
      const up = document.createElement("li"); up.textContent = "⬆ Subir";
      up.onclick = () => { const t = trail.slice(0, -1); browse(driveId, t.at(-1)?.id, t); };
      ul.appendChild(up);
    }
    if (!items.length) ul.insertAdjacentHTML("beforeend", `<li class="muted">No hay PDF en esta carpeta.</li>`);
    for (const i of items) {
      const li = document.createElement("li");
      li.textContent = (i.folder ? "📁 " : "📄 ") + i.name;
      li.onclick = () => {
        if (i.folder) browse(driveId, i.id, [...trail, { id: i.id, name: i.name }]);
        else { $("spDialog").close(); openSharePointItem(driveId, i.id); }
      };
      ul.appendChild(li);
    }
  } catch (e) { ul.innerHTML = ""; ul.insertAdjacentHTML("beforeend", `<li class="muted">Error: ${esc(e.message)}</li>`); }
}

// ---------- Arranque ----------
async function main() {
  state.cfg = await loadSharedAuthConfig();
  try { await auth.init(state.cfg); } catch (e) { console.error(e); setStatus("Error de inicio de sesión: " + e.message, "err"); }

  const useSp = auth.enabled && auth.account;
  state.store = useSp ? new SharePointStore(state.cfg) : new LocalStore();
  $("modeBadge").textContent = useSp ? "SharePoint" : "local";
  $("modeBadge").classList.toggle("sp", !!useSp);
  $("spBrowseBtn").hidden = !useSp;
  $("loginBtn").hidden = !auth.enabled || !!auth.account;
  $("logoutBtn").hidden = !auth.account;
  $("userName").textContent = auth.account?.name || auth.account?.username || "";
  if (!auth.enabled) setStatus("Modo local: los comentarios se guardan solo en este navegador. Configura config.js para usar SharePoint.");
  else if (!auth.account) setStatus("Inicia sesión con tu cuenta de Microsoft 365 para guardar comentarios en SharePoint.");
  renderList();

  // Restaura la consulta tras volver de la redirección de login
  const back = sessionStorage.getItem("visor.return");
  if (back && !location.search) { sessionStorage.removeItem("visor.return"); history.replaceState(null, "", back); }
  const q = new URLSearchParams(location.search);
  if (q.get("drive") && q.get("item") && useSp) openSharePointItem(q.get("drive"), q.get("item"));
  else if (q.get("file")) openUrl(q.get("file"));
}

$("fileInput").onchange = (e) => e.target.files[0] && openLocalFile(e.target.files[0]);
$("loginBtn").onclick = () => auth.login();
$("logoutBtn").onclick = () => auth.logout();
$("spBrowseBtn").onclick = async () => {
  $("spDialog").showModal();
  try { const d = await state.store.drive(); browse(d.id, null, []); }
  catch (e) { $("spFiles").innerHTML = `<li class="muted">Error: ${esc(e.message)}</li>`; }
};
$("prevBtn").onclick = () => goToPage(Math.max(1, +$("pageInput").value - 1));
$("nextBtn").onclick = () => goToPage(Math.min(state.pdf?.numPages || 1, +$("pageInput").value + 1));
$("pageInput").onchange = (e) => goToPage(+e.target.value);
$("zoomIn").onclick = () => setZoom(state.scale * 1.2);
$("zoomOut").onclick = () => setZoom(state.scale / 1.2);
$("addModeBtn").onclick = () => setAdding(!state.adding);
$("toggleSide").onclick = () => $("side").classList.toggle("open");
$("filter").onchange = (e) => { state.filter = e.target.value; renderList(); drawPins(); };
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

main();
