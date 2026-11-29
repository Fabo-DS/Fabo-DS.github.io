import { CONFIG } from "./config.js";
import { getAuth, demoAuth } from "./auth.js";
import { GraphLibrary, MockLibrary } from "./graph.js";

const $ = (id) => document.getElementById(id);
const DEMO = new URLSearchParams(location.search).has("demo");

const state = {
  auth: null, lib: null,
  path: [],            // [{id, name}] carpetas desde la raíz
  items: [],
  sort: { key: "name", desc: false },
};

// ---------- utilidades ----------
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
function fmtSize(b) {
  if (!b) return "—";
  const u = ["B", "KB", "MB", "GB"]; let i = 0;
  while (b >= 1024 && i < u.length - 1) { b /= 1024; i++; }
  return `${b.toFixed(i ? 1 : 0)} ${u[i]}`;
}
const dateFmt = new Intl.DateTimeFormat("es", { dateStyle: "medium", timeStyle: "short" });
const fmtDate = (s) => (s ? dateFmt.format(new Date(s)) : "—");
function icon(it) {
  if (it.isFolder) return "📁";
  const n = it.name.toLowerCase();
  if (n.endsWith(".pdf")) return "📕";
  if (/\.(docx?|rtf)$/.test(n)) return "📘";
  if (/\.(xlsx?|csv)$/.test(n)) return "📗";
  if (/\.(pptx?)$/.test(n)) return "📙";
  if (/\.(dwg|dxf|nwd|nwc|ifc)$/.test(n)) return "📐";
  if (/\.(png|jpe?g|gif|webp|svg)$/.test(n)) return "🖼️";
  return "📄";
}
// Mapeo de estado -> estilo. [SUPUESTO] valores de la columna de opción "Estado".
function badgeClass(status) {
  const s = String(status).toLowerCase();
  if (/aprob|vigente|emitid/.test(s)) return "ok";
  if (/revis|pendiente/.test(s)) return "rev";
  if (/rechaz|obsolet|anulad/.test(s)) return "rej";
  return "draft";
}
function banner(msg, isError = false) {
  const b = $("banner");
  b.hidden = !msg; b.textContent = msg || ""; b.classList.toggle("error", isError);
}
const currentFolderId = () => state.path.at(-1)?.id || null;

// ---------- render ----------
function renderBreadcrumb() {
  const bc = $("breadcrumb");
  const crumbs = [{ id: null, name: state.libName || "Documentos" }, ...state.path];
  bc.innerHTML = crumbs.map((c, i) => {
    const last = i === crumbs.length - 1;
    const sep = i ? '<span class="sep">›</span>' : "";
    return sep + (last ? `<span class="current">${esc(c.name)}</span>` : `<button data-depth="${i}">${esc(c.name)}</button>`);
  }).join("");
}

function visibleItems() {
  const q = $("search").value.trim().toLowerCase();
  const st = $("statusFilter").value;
  const { key, desc } = state.sort;
  return state.items
    .filter((i) => !q || i.name.toLowerCase().includes(q) || String(i.reviewer).toLowerCase().includes(q))
    .filter((i) => !st || i.status === st)
    .sort((a, b) => {
      if (a.isFolder !== b.isFolder) return a.isFolder ? -1 : 1; // carpetas primero
      let x = a[key] ?? "", y = b[key] ?? "";
      const r = typeof x === "number" ? x - y : String(x).localeCompare(String(y), "es", { numeric: true });
      return desc ? -r : r;
    });
}

function renderRows() {
  const items = visibleItems();
  $("empty").hidden = state.items.length > 0;
  document.querySelectorAll(".files th[data-sort]").forEach((th) => {
    th.classList.toggle("sorted", th.dataset.sort === state.sort.key);
    th.classList.toggle("desc", th.dataset.sort === state.sort.key && state.sort.desc);
  });
  $("rows").innerHTML = items.map((it) => {
    const name = it.isFolder
      ? `<button data-open="${esc(it.id)}">${esc(it.name)}</button><span class="muted">${it.childCount != null ? ` · ${it.childCount}` : ""}</span>`
      : `<button data-dl="${esc(it.id)}" title="Descargar">${esc(it.name)}</button>`;
    const isPdf = !it.isFolder && /\.pdf$/i.test(it.name);
    const viewer = isPdf && CONFIG.pdfViewerUrl && !DEMO
      ? `<a class="icon-btn" title="Abrir en visor" href="${esc(CONFIG.pdfViewerUrl)}?drive=${encodeURIComponent(state.lib.drive?.id || "")}&item=${encodeURIComponent(it.id)}">👁 Ver</a>` : "";
    const actions = it.isFolder ? "" : `
        ${viewer}
        <button class="icon-btn" data-dl="${esc(it.id)}" title="Descargar">⤓ Descargar</button>
        ${it.webUrl && it.webUrl !== "#" ? `<a class="icon-btn" href="${esc(it.webUrl)}" target="_blank" rel="noopener" title="Abrir en SharePoint">↗</a>` : ""}`;
    return `<tr>
      <td class="c-name"><div class="name-cell"><span class="ico">${icon(it)}</span>${name}</div></td>
      <td class="c-meta c-version">${esc(it.version) || (it.isFolder ? "" : "—")}</td>
      <td class="c-meta">${it.status ? `<span class="badge ${badgeClass(it.status)}">${esc(it.status)}</span>` : ""}</td>
      <td class="c-meta">${esc(it.reviewer)}</td>
      <td class="c-meta c-mod" title="${esc(it.modifiedBy)}">${fmtDate(it.modified)}</td>
      <td class="num c-meta c-size">${it.isFolder ? "" : fmtSize(it.size)}</td>
      <td class="c-actions">${it.isFolder ? "" : `<div class="actions">${actions}</div>`}</td>
    </tr>`;
  }).join("");
}

function renderStatusOptions() {
  const sel = $("statusFilter"); const cur = sel.value;
  const set = [...new Set(state.items.map((i) => i.status).filter(Boolean))].sort();
  sel.innerHTML = '<option value="">Todos los estados</option>' +
    set.map((s) => `<option${s === cur ? " selected" : ""}>${esc(s)}</option>`).join("");
}

// ---------- acciones ----------
async function load() {
  $("loading").hidden = false; $("rows").innerHTML = ""; $("empty").hidden = true;
  renderBreadcrumb();
  try {
    state.items = await state.lib.listChildren(currentFolderId());
    banner(DEMO ? "Modo demostración: datos simulados, nada se guarda en SharePoint." : "");
  } catch (e) {
    state.items = [];
    banner("No se pudo leer la carpeta: " + e.message, true);
  } finally {
    $("loading").hidden = true;
  }
  renderStatusOptions();
  renderRows();
  // Ruta en la URL para poder volver/compartir.
  const h = state.path.map((p) => `${p.id}:${encodeURIComponent(p.name)}`).join("/");
  history.replaceState(null, "", h ? `#${h}` : location.pathname + location.search);
}

function openFolder(id) {
  const it = state.items.find((i) => i.id === id);
  if (!it) return;
  state.path.push({ id: it.id, name: it.name });
  $("search").value = ""; $("statusFilter").value = "";
  load();
}

async function download(id) {
  const it = state.items.find((i) => i.id === id);
  try {
    const url = await state.lib.downloadUrl(id);
    const a = document.createElement("a");
    a.href = url; a.download = it?.name || "archivo"; a.rel = "noopener";
    document.body.appendChild(a); a.click(); a.remove();
  } catch (e) { banner("No se pudo descargar: " + e.message, true); }
}

async function uploadFiles(files) {
  if (!files.length) return;
  const box = $("uploads"), list = $("uploadList");
  box.hidden = false;
  const folder = currentFolderId();
  for (const file of files) {
    const li = document.createElement("li");
    li.innerHTML = `${esc(file.name)} <span class="muted">${fmtSize(file.size)}</span><div class="bar"><span></span></div>`;
    list.prepend(li);
    const bar = li.querySelector(".bar span");
    try {
      await state.lib.upload(folder, file, (p) => { bar.style.width = `${Math.round(p * 100)}%`; });
      li.querySelector(".muted").textContent = "✓ subido";
    } catch (e) {
      li.classList.add("err");
      li.querySelector(".muted").textContent = "✗ " + e.message;
    }
  }
  if (folder === currentFolderId()) load();
}

async function newFolder() {
  const name = prompt("Nombre de la nueva carpeta:");
  if (!name?.trim()) return;
  try { await state.lib.createFolder(currentFolderId(), name.trim()); load(); }
  catch (e) { banner("No se pudo crear la carpeta: " + e.message, true); }
}

// ---------- eventos ----------
function wire() {
  $("breadcrumb").addEventListener("click", (e) => {
    const d = e.target.closest("button")?.dataset.depth;
    if (d == null) return;
    state.path = state.path.slice(0, Number(d));
    load();
  });
  $("rows").addEventListener("click", (e) => {
    const b = e.target.closest("[data-open],[data-dl]");
    if (!b) return;
    if (b.dataset.open) openFolder(b.dataset.open);
    else if (b.dataset.dl) download(b.dataset.dl);
  });
  document.querySelector(".files thead").addEventListener("click", (e) => {
    const k = e.target.closest("th")?.dataset.sort;
    if (!k) return;
    state.sort = { key: k, desc: state.sort.key === k ? !state.sort.desc : false };
    renderRows();
  });
  $("search").addEventListener("input", renderRows);
  $("statusFilter").addEventListener("change", renderRows);
  $("fileInput").addEventListener("change", (e) => { uploadFiles([...e.target.files]); e.target.value = ""; });
  $("btnNewFolder").addEventListener("click", newFolder);
  $("btnCloseUploads").addEventListener("click", () => { $("uploads").hidden = true; $("uploadList").innerHTML = ""; });

  const dz = $("dropZone");
  let depth = 0;
  dz.addEventListener("dragenter", (e) => { e.preventDefault(); depth++; dz.classList.add("dragging"); });
  dz.addEventListener("dragleave", () => { if (--depth <= 0) { depth = 0; dz.classList.remove("dragging"); } });
  dz.addEventListener("dragover", (e) => e.preventDefault());
  dz.addEventListener("drop", (e) => {
    e.preventDefault(); depth = 0; dz.classList.remove("dragging");
    uploadFiles([...e.dataTransfer.files].filter((f) => f.size > 0 || f.type));
  });
}

function restorePathFromHash() {
  const h = location.hash.slice(1);
  if (!h) return [];
  return h.split("/").map((seg) => {
    const i = seg.indexOf(":");
    return { id: seg.slice(0, i), name: decodeURIComponent(seg.slice(i + 1)) };
  }).filter((p) => p.id);
}

async function main() {
  wire();
  try {
    state.auth = DEMO ? demoAuth : await getAuth();
  } catch (e) {
    $("siteName").textContent = "Sin conexión";
    banner("No se pudo iniciar la autenticación: " + e.message + ". Prueba el modo demo con ?demo=1.", true);
    return;
  }
  const acc = state.auth.getAccount();
  $("btnLogin").onclick = () => state.auth.login();
  $("btnLogout").onclick = () => state.auth.logout();
  if (!acc) {
    $("btnLogin").hidden = false;
    $("siteName").textContent = "Inicia sesión con tu cuenta Microsoft 365";
    return;
  }
  $("userName").textContent = acc.name || acc.username;
  $("btnLogout").hidden = DEMO;

  state.lib = DEMO ? new MockLibrary() : new GraphLibrary(state.auth);
  try {
    const { site, drive } = await state.lib.connect();
    state.libName = drive.name;
    $("siteName").textContent = `${site.displayName} · ${drive.name}`;
  } catch (e) {
    $("siteName").textContent = "Error de conexión";
    banner("No se pudo abrir la biblioteca: " + e.message, true);
    return;
  }
  state.path = restorePathFromHash();
  load();
}

main();
