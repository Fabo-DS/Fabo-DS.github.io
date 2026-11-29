import { CONFIG } from "./config.js";
import { getAuth, demoAuth } from "./auth.js";
import { GraphLibrary, MockLibrary } from "./graph.js";
import { ProjectRegistry, MockProjectRegistry } from "./proyectos.js";

const $ = (id) => document.getElementById(id);
const DEMO = new URLSearchParams(location.search).has("demo");
const ALL = "*"; // valor del selector para "Toda la biblioteca"

const state = {
  auth: null, lib: null,
  path: [],            // [{id, name}] carpetas desde la raíz
  items: [],
  sort: { key: "name", desc: false },
  query: "",           // texto de búsqueda global activa ("" = vista de carpeta)
  comments: new Map(), // itemId -> nº de comentarios en el visor PDF
  projects: [],        // [{codigo, nombre, carpeta, sitio?, biblioteca?}]
  project: null,       // proyecto activo (null = toda la biblioteca)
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
const projLabel = (p) => (p.nombre || "").includes(p.codigo) ? p.nombre : `${p.codigo} · ${p.nombre}`;
const rootLabel = () => state.project ? projLabel(state.project) : (state.libName || "Documentos");

// ---------- proyectos ----------
// En modo demo se usan proyectos de ejemplo que existen en la biblioteca simulada.
const DEMO_PROJECTS = [
  { codigo: "PRY01", nombre: "Planta de bombeo Norte", carpeta: "Proyectos/PRY01" },
  { codigo: "PRY02", nombre: "Ampliación subestación", carpeta: "Proyectos/PRY02" },
  { codigo: "GEN", nombre: "General / corporativo", carpeta: "General" },
];

function savedProjectCode() {
  const q = new URLSearchParams(location.search).get("proyecto");
  if (q) return q;
  try { return localStorage.getItem("explorador.proyecto"); } catch { return null; }
}
function renderProjectSelect() {
  const sel = $("projectSelect");
  const opts = state.projects.map((p) => `<option value="${esc(p.codigo)}">${esc(projLabel(p))}</option>`);
  if (CONFIG.allowWholeLibrary || !state.projects.length) opts.push(`<option value="${ALL}">Toda la biblioteca</option>`);
  sel.innerHTML = opts.join("");
  sel.value = state.project?.codigo || ALL;
  sel.hidden = state.projects.length === 0 && !CONFIG.allowWholeLibrary;
}
// Conecta con el sitio/biblioteca/carpeta del proyecto activo.
async function connectProject() {
  $("siteName").textContent = "Conectando…";
  const { site, drive, folder } = await state.lib.connect(state.project);
  state.libName = drive.name;
  $("siteName").textContent = `${site.displayName} · ${drive.name}${folder ? " / " + folder : ""}`;
}
async function switchProject(code) {
  state.project = state.projects.find((p) => p.codigo === code) || null;
  $("projectSelect").value = state.project?.codigo || ALL;
  try { localStorage.setItem("explorador.proyecto", state.project?.codigo || ALL); } catch { /* sin almacenamiento */ }
  const u = new URL(location.href);
  u.searchParams.set("proyecto", state.project?.codigo || ALL);
  u.hash = "";
  history.replaceState(null, "", u);
  state.path = []; state.query = ""; $("search").value = ""; $("statusFilter").value = "";
  if (!DEMO) state.lib = new GraphLibrary(state.auth); // cachés por sitio
  try {
    await connectProject();
  } catch (e) {
    state.items = []; renderBreadcrumb(); renderRows();
    $("siteName").textContent = "Error de conexión";
    banner("No se pudo abrir el proyecto: " + e.message, true);
    return;
  }
  load();
}

// ---------- gestionar proyectos ----------
function openProjects() {
  $("projectsDlg").showModal();
  renderProjectsDlg();
  resetProjectForm();
}

function renderProjectsDlg() {
  const reg = state.registry;
  const note = $("projNote");
  if (reg.status === "missing") {
    note.hidden = false;
    note.innerHTML = `La lista <b>${esc(reg.listName)}</b> todavía no existe en ${esc(reg.hostname + reg.sitePath)}.
      <button id="projCreateList" class="btn primary" type="button">Crear lista</button>
      <div class="muted">Hace falta ser propietario del sitio. También puedes crearla a mano (ver README).</div>`;
  } else if (reg.status === "error") {
    note.hidden = false;
    note.textContent = "No se pudo leer la lista de proyectos: " + (reg.error || "error desconocido");
  } else { note.hidden = true; }
  const canEdit = reg.status === "ok";
  $("projForm").querySelectorAll("input,button").forEach((el) => { el.disabled = !canEdit; });
  $("projRows").innerHTML = state.projects.length ? state.projects.map((p) => `<li>
      <div class="pinfo"><b>${esc(projLabel(p))}</b> <span class="code">${esc(p.codigo)}</span>
        <div class="muted purl">${esc(p.url || [p.sitio, p.biblioteca, p.carpeta].filter(Boolean).join(" / "))}</div></div>
      ${p.origen === "lista" ? `<div class="pact">
        <button class="icon-btn" data-pedit="${esc(p.id)}" type="button">✎ Editar</button>
        <button class="icon-btn" data-pdel="${esc(p.id)}" type="button">Quitar</button></div>`
        : '<span class="muted pfile">archivo de configuración</span>'}
    </li>`).join("") : '<li class="muted">Todavía no hay proyectos.</li>';
}

function resetProjectForm(p = null) {
  const f = $("projForm");
  f.reset();
  f.elements.id.value = p?.id || "";
  if (p) { f.elements.nombre.value = p.nombre; f.elements.codigo.value = p.codigo; f.elements.url.value = p.url; }
  $("projFormTitle").textContent = p ? `Editar ${p.nombre}` : "Agregar proyecto";
  $("projCancel").hidden = !p;
  $("projMsg").textContent = ""; $("projMsg").className = "muted";
}

async function saveProjectForm(e) {
  e.preventDefault();
  const f = e.target, msg = $("projMsg");
  const data = { id: f.elements.id.value || undefined, nombre: f.elements.nombre.value, codigo: f.elements.codigo.value, url: f.elements.url.value };
  msg.className = "muted"; msg.textContent = "Comprobando la carpeta…";
  try {
    const saved = await state.registry.save(data, state.projects.filter((p) => p.origen === "lista"));
    await reloadProjects(saved.codigo);
    renderProjectsDlg(); resetProjectForm();
    msg.textContent = `✓ Guardado: ${saved.nombre}`;
  } catch (err) {
    msg.className = "err"; msg.textContent = "✗ " + err.message;
  }
}

async function projectsDlgClick(e) {
  const t = e.target;
  if (t.id === "projCreateList") {
    t.disabled = true; t.textContent = "Creando…";
    try { await state.registry.createList(); await reloadProjects(); renderProjectsDlg(); resetProjectForm(); }
    catch (err) { $("projNote").insertAdjacentHTML("beforeend", `<div class="err">✗ ${esc(err.message)}</div>`); t.disabled = false; t.textContent = "Crear lista"; }
    return;
  }
  const edit = t.closest("[data-pedit]"), del = t.closest("[data-pdel]");
  if (edit) resetProjectForm(state.projects.find((p) => p.id === edit.dataset.pedit));
  if (del) {
    const p = state.projects.find((x) => x.id === del.dataset.pdel);
    if (!confirm(`¿Quitar el proyecto "${p.nombre}" de la plataforma?\nLa carpeta y sus documentos en SharePoint no se tocan.`)) return;
    try {
      await state.registry.remove(p.id);
      await reloadProjects(state.project?.codigo === p.codigo ? null : undefined);
      renderProjectsDlg(); resetProjectForm();
    } catch (err) { $("projMsg").className = "err"; $("projMsg").textContent = "✗ " + err.message; }
  }
}

// Relee los proyectos. selectCode: undefined = quedarse en el actual; null = el primero; código = ese.
async function reloadProjects(selectCode) {
  state.projects = await state.registry.load();
  if (selectCode !== undefined) {
    renderProjectSelect();
    return switchProject(selectCode ?? (state.projects[0]?.codigo || ALL));
  }
  if (state.project) state.project = state.projects.find((p) => p.codigo === state.project.codigo) || state.project;
  renderProjectSelect();
}

// ---------- render ----------
function renderBreadcrumb() {
  const bc = $("breadcrumb");
  if (state.query) {
    bc.innerHTML = `<button data-depth="0">${esc(rootLabel())}</button><span class="sep">›</span>` +
      `<span class="current">Resultados para “${esc(state.query)}”</span>` +
      `<button class="clear-search" data-clear="1" title="Volver a la carpeta">✕ Cerrar búsqueda</button>`;
    return;
  }
  const crumbs = [{ id: null, name: rootLabel() }, ...state.path];
  bc.innerHTML = crumbs.map((c, i) => {
    const last = i === crumbs.length - 1;
    const sep = i ? '<span class="sep">›</span>' : "";
    return sep + (last ? `<span class="current">${esc(c.name)}</span>` : `<button data-depth="${i}">${esc(c.name)}</button>`);
  }).join("");
}

function visibleItems() {
  const q = state.query ? "" : $("search").value.trim().toLowerCase();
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
      : `<button data-pv="${esc(it.id)}" title="Vista previa">${esc(it.name)}</button>`;
    const isPdf = !it.isFolder && /\.pdf$/i.test(it.name);
    const vurl = viewerUrl(it);
    const n = state.comments.get(it.id) || 0;
    const cmt = isPdf && n ? (vurl
      ? `<a class="cmt" href="${esc(vurl)}" title="${n} comentario(s) en el visor">💬 ${n}</a>`
      : `<span class="cmt" title="${n} comentario(s) en el visor">💬 ${n}</span>`) : "";
    const code = it.code ? `<span class="code">${esc(it.code)}</span>` : "";
    const path = state.query ? `<div class="path muted">${esc(it.parentPath ? "/" + it.parentPath : "/")}</div>` : "";
    const viewer = isPdf && vurl
      ? `<a class="icon-btn" title="Abrir en visor con comentarios" href="${esc(vurl)}">✎ Comentar</a>` : "";
    const actions = it.isFolder ? "" : `
        <button class="icon-btn" data-pv="${esc(it.id)}" title="Vista previa">👁<span class="lbl"> Ver</span></button>
        ${viewer}
        <button class="icon-btn" data-dl="${esc(it.id)}" title="Descargar">⤓<span class="lbl"> Descargar</span></button>
        ${it.webUrl && it.webUrl !== "#" ? `<a class="icon-btn" href="${esc(it.webUrl)}" target="_blank" rel="noopener" title="Abrir en SharePoint">↗</a>` : ""}`;
    return `<tr>
      <td class="c-name"><div class="name-cell"><span class="ico">${icon(it)}</span><div class="nm">${name}${cmt}${code}${path}</div></div></td>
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

function viewerUrl(it) {
  if (DEMO || !CONFIG.pdfViewerUrl || !/\.pdf$/i.test(it.name)) return "";
  return `${CONFIG.pdfViewerUrl}?drive=${encodeURIComponent(state.lib.drive?.id || "")}&item=${encodeURIComponent(it.id)}`;
}

// Carga los contadores de comentarios de los PDF visibles sin bloquear la lista.
async function loadComments() {
  const ids = state.items.filter((i) => !i.isFolder && /\.pdf$/i.test(i.name)).map((i) => i.id);
  const snapshot = state.items;
  try {
    const counts = await state.lib.commentCounts(ids);
    if (snapshot !== state.items) return; // el usuario ya cambió de carpeta
    state.comments = counts;
    renderRows();
  } catch (e) { console.warn("Contador de comentarios no disponible:", e.message); }
}

// ---------- acciones ----------
async function load() {
  $("loading").hidden = false; $("rows").innerHTML = ""; $("empty").hidden = true;
  state.comments = new Map();
  renderBreadcrumb();
  try {
    state.items = state.query
      ? await state.lib.search(state.query)
      : await state.lib.listChildren(currentFolderId());
    banner(DEMO ? "Modo demostración: datos simulados, nada se guarda en SharePoint." : "");
  } catch (e) {
    state.items = [];
    banner("No se pudo leer la carpeta: " + e.message, true);
  } finally {
    $("loading").hidden = true;
  }
  $("empty").textContent = state.query
    ? "No hay resultados para esta búsqueda."
    : "Esta carpeta está vacía. Arrastra archivos aquí para subirlos.";
  renderStatusOptions();
  renderRows();
  loadComments();
  if (state.query) return;
  // Ruta en la URL para poder volver/compartir.
  const h = state.path.map((p) => `${p.id}:${encodeURIComponent(p.name)}`).join("/");
  history.replaceState(null, "", h ? `#${h}` : location.pathname + location.search);
}

function openFolder(id) {
  const it = state.items.find((i) => i.id === id);
  if (!it) return;
  if (state.query) {
    // Desde la búsqueda no conocemos los ids de las carpetas padre: se abre
    // la carpeta directamente bajo la raíz de la ruta.
    state.query = "";
    state.path = [{ id: it.id, name: it.parentPath ? `…/${it.name}` : it.name }];
  } else {
    state.path.push({ id: it.id, name: it.name });
  }
  $("search").value = ""; $("statusFilter").value = "";
  load();
}

// Con el diálogo modal abierto, lo de fuera queda inerte: el enlace se inserta dentro.
function saveLink(a) {
  const host = $("preview").open ? $("preview") : document.body;
  host.appendChild(a); a.click(); a.remove();
}

async function download(id) {
  const it = state.items.find((i) => i.id === id);
  try {
    const url = await state.lib.downloadUrl(id);
    const a = document.createElement("a");
    a.href = url; a.download = it?.name || "archivo"; a.rel = "noopener";
    saveLink(a);
  } catch (e) { banner("No se pudo descargar: " + e.message, true); }
}

async function preview(id) {
  const it = state.items.find((i) => i.id === id);
  if (!it) return;
  const dlg = $("preview"), frame = $("previewFrame");
  $("previewTitle").textContent = it.name;
  $("previewMeta").textContent = [it.version && `v${it.version}`, it.status, it.reviewer && `Revisor: ${it.reviewer}`]
    .filter(Boolean).join(" · ");
  $("previewDl").onclick = () => download(id);
  state.previewId = id;
  setPanel(null);
  $("versionsList").innerHTML = "";
  const vurl = viewerUrl(it);
  $("previewViewer").hidden = !vurl;
  $("previewViewer").href = vurl || "#";
  $("previewMsg").hidden = false; $("previewMsg").textContent = "Cargando vista previa…";
  frame.hidden = true; frame.src = "about:blank";
  dlg.showModal();
  try {
    const url = await state.lib.previewUrl(id);
    if (!url) throw new Error("este tipo de archivo no tiene vista previa");
    frame.src = url; frame.hidden = false; $("previewMsg").hidden = true;
  } catch (e) {
    $("previewMsg").textContent = "No se pudo mostrar la vista previa: " + e.message + ". Puedes descargarlo.";
  }
}

// ---------- propiedades y flujo ----------
function setPanel(which) {
  for (const [p, b] of [["propsPanel", "previewPropsBtn"], ["versionsPanel", "previewVersionsBtn"]]) {
    const on = p === which;
    $(p).hidden = !on; $(b).setAttribute("aria-expanded", String(on));
  }
}

async function toggleProps() {
  if (!$("propsPanel").hidden) return setPanel(null);
  setPanel("propsPanel");
  await renderProps();
}

async function renderProps() {
  const it = state.items.find((i) => i.id === state.previewId);
  if (!it) return;
  const form = $("propsForm"), f = it.fields || {};
  const canSubmit = it.status === CONFIG.workflow.draft || !it.status;
  $("propsStatus").innerHTML =
    (it.status ? `<span class="badge ${badgeClass(it.status)}">${esc(it.status)}</span>` : '<span class="muted">Sin estado</span>') +
    (it.reviewer ? `<span class="muted">Revisor: ${esc(it.reviewer)}</span>` : "") +
    (canSubmit ? '<button id="propsSubmit" class="btn primary" type="button">Enviar a revisión</button>' : "") +
    (canSubmit
      ? `<div class="note">Al enviar, Power Automate pide la aprobación a los revisores.${it.reviewer ? "" : " Falta asignar Revisor en SharePoint."}</div>`
      : '<div class="note">El estado lo actualiza el flujo de aprobación.</div>');
  form.innerHTML = '<div class="muted">Cargando…</div>';
  const defs = await state.lib.columnDefs();
  const rows = await Promise.all(CONFIG.properties.map(async (p) => {
    let v = f[p.key];
    if (p.person) v = await state.lib.personName(f, p.key);
    if (p.date) v = v ? fmtDate(v) : "";
    const def = defs.get(p.key);
    const ro = !p.editable || def?.readOnly || p.person || p.date;
    const dis = ro ? " disabled" : "";
    let input;
    if (def?.choices && !ro) {
      const opts = [...new Set(["", ...def.choices, ...(v ? [v] : [])])];
      input = `<select name="${esc(p.key)}"${dis}>${opts.map((o) => `<option${o === v ? " selected" : ""}>${esc(o)}</option>`).join("")}</select>`;
    } else if (p.multiline) {
      input = `<textarea name="${esc(p.key)}" rows="3"${dis}>${esc(v ?? "")}</textarea>`;
    } else {
      input = `<input name="${esc(p.key)}" value="${esc(v ?? "")}"${dis}>`;
    }
    return `<label>${esc(p.label)}${ro ? " · automático" : ""}${input}</label>`;
  }));
  form.innerHTML = rows.join("") +
    '<div class="row-actions"><button class="btn primary" type="submit">Guardar</button><span id="propsMsg" class="muted"></span></div>';
}

async function saveProps(e) {
  e.preventDefault();
  const it = state.items.find((i) => i.id === state.previewId);
  const patch = {};
  for (const el of $("propsForm").querySelectorAll("[name]:not([disabled])")) {
    const old = it.fields?.[el.name] ?? "";
    if (el.value !== String(old)) patch[el.name] = el.value === "" ? null : el.value;
  }
  const msg = $("propsMsg");
  if (!Object.keys(patch).length) { msg.textContent = "Sin cambios."; return; }
  msg.textContent = "Guardando…";
  try {
    await state.lib.updateFields(it, patch);
    await refreshAfterChange();
    $("propsMsg").textContent = "✓ Guardado";
  } catch (err) { msg.textContent = "✗ " + err.message; }
}

async function submitForReview() {
  const it = state.items.find((i) => i.id === state.previewId);
  if (!confirm(`¿Enviar "${it.name}" a revisión?`)) return;
  try {
    await state.lib.submitForReview(it);
    await refreshAfterChange();
  } catch (err) {
    $("propsStatus").insertAdjacentHTML("beforeend", `<div class="note" style="color:var(--danger)">✗ ${esc(err.message)}</div>`);
  }
}

async function renameItem() {
  const it = state.items.find((i) => i.id === state.previewId);
  const name = prompt("Nuevo nombre:", it.name)?.trim();
  if (!name || name === it.name) return;
  try {
    await state.lib.rename(it.id, name);
    $("previewTitle").textContent = name;
    await refreshAfterChange();
  } catch (err) { alert("No se pudo renombrar: " + err.message); }
}

async function deleteItem() {
  const it = state.items.find((i) => i.id === state.previewId);
  if (!confirm(`¿Eliminar "${it.name}"?\nIrá a la papelera de reciclaje del sitio de SharePoint, desde donde se puede restaurar.`)) return;
  try {
    await state.lib.remove(it.id);
    $("preview").close();
    load();
  } catch (err) { alert("No se pudo eliminar: " + err.message); }
}

// Recarga la carpeta (o búsqueda) y el panel abierto sin cerrar la vista previa.
async function refreshAfterChange() {
  const id = state.previewId;
  state.items = state.query ? await state.lib.search(state.query) : await state.lib.listChildren(currentFolderId());
  renderStatusOptions(); renderRows(); loadComments();
  const it = state.items.find((i) => i.id === id);
  if (!it) return;
  $("previewMeta").textContent = [it.version && `v${it.version}`, it.status, it.reviewer && `Revisor: ${it.reviewer}`]
    .filter(Boolean).join(" · ");
  if (!$("propsPanel").hidden) await renderProps();
}

async function toggleVersions() {
  if (!$("versionsPanel").hidden) return setPanel(null);
  setPanel("versionsPanel");
  const id = state.previewId, list = $("versionsList");
  list.innerHTML = '<li class="empty">Cargando…</li>';
  try {
    const vs = await state.lib.versions(id);
    if (id !== state.previewId) return;
    list.innerHTML = vs.length ? vs.map((v, i) => `<li>
        <div><span class="v">v${esc(v.id)}</span>${i === 0 ? '<span class="cur">actual</span>' : ""}
          <div class="muted">${fmtDate(v.modified)}${v.modifiedBy ? " · " + esc(v.modifiedBy) : ""}</div></div>
        <button class="icon-btn" data-vid="${esc(v.id)}" data-current="${i === 0 ? 1 : ""}" title="Descargar esta versión">⤓</button>
      </li>`).join("") : '<li class="empty">Sin historial disponible.</li>';
  } catch (e) {
    list.innerHTML = `<li class="empty">No se pudo leer el historial: ${esc(e.message)}</li>`;
  }
}

async function downloadVersion(vid, isCurrent) {
  const id = state.previewId;
  if (isCurrent) return download(id);
  const it = state.items.find((i) => i.id === id);
  try {
    const url = await state.lib.versionBlobUrl(id, vid);
    const a = document.createElement("a");
    const dot = it.name.lastIndexOf(".");
    a.href = url;
    a.download = dot > 0 ? `${it.name.slice(0, dot)} (v${vid})${it.name.slice(dot)}` : `${it.name} (v${vid})`;
    saveLink(a);
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  } catch (e) {
    $("versionsList").insertAdjacentHTML("afterbegin", `<li class="empty">No se pudo descargar v${esc(vid)}: ${esc(e.message)}</li>`);
  }
}

function startSearch() {
  const q = $("search").value.trim();
  if (q.length < 2) return;
  state.query = q;
  $("statusFilter").value = "";
  load();
}

function clearSearch() {
  state.query = ""; $("search").value = "";
  load();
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
    if (e.target.closest("[data-clear]")) return clearSearch();
    if (d == null) return;
    state.query = "";
    state.path = state.path.slice(0, Number(d));
    load();
  });
  $("rows").addEventListener("click", (e) => {
    const b = e.target.closest("[data-open],[data-dl],[data-pv]");
    if (!b) return;
    if (b.dataset.open) openFolder(b.dataset.open);
    else if (b.dataset.pv) preview(b.dataset.pv);
    else if (b.dataset.dl) download(b.dataset.dl);
  });
  document.querySelector(".files thead").addEventListener("click", (e) => {
    const k = e.target.closest("th")?.dataset.sort;
    if (!k) return;
    state.sort = { key: k, desc: state.sort.key === k ? !state.sort.desc : false };
    renderRows();
  });
  $("search").addEventListener("input", () => { if (!state.query) renderRows(); });
  $("search").addEventListener("keydown", (e) => {
    if (e.key === "Enter") { e.preventDefault(); startSearch(); }
    if (e.key === "Escape" && state.query) clearSearch();
  });
  $("btnSearch").addEventListener("click", startSearch);
  $("previewClose").addEventListener("click", () => $("preview").close());
  $("previewVersionsBtn").addEventListener("click", toggleVersions);
  $("previewPropsBtn").addEventListener("click", toggleProps);
  $("propsForm").addEventListener("submit", saveProps);
  $("propsStatus").addEventListener("click", (e) => { if (e.target.id === "propsSubmit") submitForReview(); });
  $("propsRename").addEventListener("click", renameItem);
  $("propsDelete").addEventListener("click", deleteItem);
  $("versionsList").addEventListener("click", (e) => {
    const b = e.target.closest("[data-vid]");
    if (b) downloadVersion(b.dataset.vid, !!b.dataset.current);
  });
  $("preview").addEventListener("close", () => { $("previewFrame").src = "about:blank"; });
  $("preview").addEventListener("click", (e) => { if (e.target === $("preview")) $("preview").close(); });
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
  if (DEMO) {
    state.registry = new MockProjectRegistry(state.lib, DEMO_PROJECTS);
  } else {
    const regLib = new GraphLibrary(state.auth); // sólo para llamadas del registro
    state.registry = new ProjectRegistry((u, o) => regLib.api(u, o));
  }
  $("siteName").textContent = "Cargando proyectos…";
  state.projects = await state.registry.load();
  const saved = savedProjectCode();
  state.project = saved === ALL && (CONFIG.allowWholeLibrary || !state.projects.length) ? null
    : state.projects.find((p) => p.codigo === saved) || state.projects[0] || null;
  renderProjectSelect();
  $("projectSelect").addEventListener("change", (e) => switchProject(e.target.value));
  $("btnProjects").addEventListener("click", openProjects);
  $("projClose").addEventListener("click", () => $("projectsDlg").close());
  $("projForm").addEventListener("submit", saveProjectForm);
  $("projCancel").addEventListener("click", () => resetProjectForm());
  $("projectsDlg").addEventListener("click", projectsDlgClick);
  try {
    await connectProject();
  } catch (e) {
    $("siteName").textContent = "Error de conexión";
    banner("No se pudo abrir el proyecto: " + e.message, true);
    renderBreadcrumb();
    return;
  }
  state.path = restorePathFromHash();
  load();
}

main();
