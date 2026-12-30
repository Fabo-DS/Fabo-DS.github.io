import { CONFIG } from "./config.js";
import { getAuth, demoAuth } from "./auth.js";
import { GraphLibrary, MockLibrary } from "./graph.js";
import { ProjectRegistry, MockProjectRegistry, clientList } from "./proyectos.js";
import { FolderTree } from "./tree.js";
import {
  ROLES, ROLE_LIST, ROLE_INFO, REQUEST, RoleRegistry, MockRoleRegistry, DEMO_USERS,
  permissions, visibleProjects, canResolveRequest, sameCode, conProyectosCreados, creadoPor, asignacionesPendientes, reemplazarCodigos,
} from "./roles.js";
import {
  isoConfig, parseNameCode, checkFile, folderRules, templatePaths, missingFolders, nextNumber, buildCode,
  segment as isoSegment, codePrefix, withCode, codeFields, reviewReport, BLOCKING, projectSegmentValue, segments as isoSegments, splitExt,
  withStoredTemplates, findTemplate, projectTemplateCode, useProjectStructure, resolveStructure, optionalPaths, parseOptionals, joinOptionals,
  checkTemplate, cleanStructure,
} from "./iso.js";
import { TemplateStore, MockTemplateStore } from "./plantillas.js";
import { openUploadWizard, segmentControl } from "./carga.js";
import { blankDocx, blankXlsx, initialsOf, stampPhoto, snipName } from "./agregar.js";
import { recorteDisponible, appSinRecorte, appRecorta, enWindows, capturarPantalla, elegirZona, archivoPegado, imagenPegada } from "./recorte.js";
import { SharePointPermissions, MockPermissions, desiredMembers, planFolders, previewChanges, groupNames } from "./permisos.js";
import { Compartidos, MockCompartidos, ESTADO, compartidosConfig, compartidoVigente, motivoBloqueo, textoCorreo } from "./compartir.js";
import { ActivityLog, MockActivity, ACCIONES } from "./actividad.js";
import { notaVacia, docVacio, desempaquetar, tituloNota } from "./notas.js";
import { NotaLienzo, curva as curvaNota } from "./nota-lienzo.js";
import { notaADocx, leerNotaDocx, esNota, nombreNota, rasterizarCanvas, DOCX_MIME } from "./nota-word.js";
import * as off from "/compartido/sin-conexion.js";
import * as cola from "./cola-subidas.js";
import { preguntarDescarga, pdfConComentarios, nombreConComentarios } from "/compartido/pdf-comentarios.js";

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
  allProjects: [],     // todos los proyectos (los ve el administrador)
  roles: null,         // RoleRegistry
  me: null,            // { email, name, role, projects[] }
  users: [],
  requests: [],        // solicitudes de borrado
  shares: null,        // Compartidos (./compartir.js)
  shared: [],          // documentos compartidos con clientes
  offIx: null,         // índice de lo guardado en el equipo (/compartido/sin-conexion.js)
  offJob: null,        // { nombre, hechos, total, cancelar } mientras se guarda una carpeta
  cola: [],            // carpetas y fotos agregadas sin señal, por subir (./cola-subidas.js)
  subiendo: null,      // { hechos, total, nombre } mientras se sube la cola
};

// Registro de actividad para las métricas de Gestión de usuarios (/usuarios/). No bloquea ni falla.
function track(accion, it) {
  if (!state.activity || !it?.id || it.isFolder) return;
  state.activity.registrar({ accion, usuario: state.account?.email, proyecto: state.project?.codigo || "",
    elementoId: it.id, nombre: it.name || "" });
}

// Lo que puede hacer el usuario en el proyecto activo.
const can = () => permissions(state.me, state.project);
const pendingFor = (itemId) => state.requests.find((r) => r.estado === REQUEST.PENDING && r.itemId === itemId);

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
// Icono de archivo de línea, monocromático (hereda el color del texto): carpeta o
// documento con la sigla de su tipo (PDF, DOC, XLS…). Ver /compartido/iconos.js.
const ic = (n, cls) => window.absIc(n, cls);
const fileIco = (it) => window.absFileIc(it.name, it.isFolder);
const shortDate = new Intl.DateTimeFormat("es", { day: "numeric", month: "short", year: "numeric" });
const fmtShort = (s) => (s ? shortDate.format(new Date(s)).replace(/\.(?= )/g, "") : "");
// Línea secundaria de cada fila: tamaño · fecha (y versión en archivos), como en el explorador del celular.
function subLine(it) {
  const n = it.childCount;
  return [it.isFolder ? (n != null ? `${n} elemento${n === 1 ? "" : "s"}` : "") : (it.version ? `v${it.version}` : ""),
    it.size ? fmtSize(it.size) : "", fmtShort(it.modified)].filter(Boolean).join(" · ");
}
// Círculo con iniciales y un color fijo por persona (como "Actualizado por" en Autodesk Docs).
const AV_COLORS = ["#e57373", "#ba68c8", "#7986cb", "#4fc3f7", "#4db6ac", "#aed581", "#ffb74d", "#a1887f", "#f06292", "#9575cd"];
function avatar(name) {
  const ini = String(name).trim().split(/\s+/).filter((w) => /^\p{L}/u.test(w)).slice(0, 2).map((w) => w[0].toUpperCase()).join("") || "?";
  let h = 0; for (const ch of String(name)) h = (h * 31 + ch.codePointAt(0)) >>> 0;
  return `<span class="av" style="--av:${AV_COLORS[h % AV_COLORS.length]}" aria-hidden="true">${esc(ini)}</span>`;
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
  { codigo: "PRY01", nombre: "Planta de bombeo Norte", carpeta: "Proyectos/PRY01", cliente: "Tovaku", iniciales: "TO", plantilla: "AEI" },
  { codigo: "PRY02", nombre: "Ampliación subestación", carpeta: "Proyectos/PRY02", cliente: "Oxiquim", iniciales: "OX" },
  { codigo: "GEN", nombre: "General / corporativo", carpeta: "General", archivo: true }, // simula /config/proyectos.js
];

// "Toda la biblioteca" sólo para administradores.
const wholeLibraryAllowed = () => permissions(state.me, null).wholeLibrary && (CONFIG.allowWholeLibrary || !state.projects.length);

function savedProjectCode() {
  const q = new URLSearchParams(location.search).get("proyecto");
  if (q) return q;
  try { return localStorage.getItem("explorador.proyecto"); } catch { return null; }
}
function renderProjectSelect() {
  const sel = $("projectSelect");
  const opts = state.projects.map((p) => `<option value="${esc(p.codigo)}">${esc(projLabel(p))}</option>`);
  if (wholeLibraryAllowed()) opts.push(`<option value="${ALL}">Toda la biblioteca</option>`);
  sel.innerHTML = opts.join("");
  sel.value = state.project?.codigo || ALL;
  sel.hidden = opts.length === 0;
}
// Conecta con el sitio/biblioteca/carpeta del proyecto activo.
async function connectProject() {
  $("siteName").textContent = "Conectando…";
  const { site, drive, folder } = await state.lib.connect(state.project);
  state.libName = drive.name;
  state.tree?.reset(rootLabel());
  $("siteName").textContent = `${site.displayName} · ${drive.name}${folder ? " / " + folder : ""}`;
  renderPageHead();
  if (state.me && permissions(state.me, null).manageUsers && usuariosCambiados()) syncProjectGroups().then(() => marcarGruposSincronizados());
}
async function switchProject(code, path = []) {
  state.project = state.projects.find((p) => p.codigo === code) || null;
  useProjectStructure(iso, state.project);
  $("projectSelect").value = state.project?.codigo || ALL;
  try { localStorage.setItem("explorador.proyecto", state.project?.codigo || ALL); } catch { /* sin almacenamiento */ }
  const u = new URL(location.href);
  u.searchParams.set("proyecto", state.project?.codigo || ALL);
  u.hash = "";
  history.replaceState(history.state, "", u);
  state.path = path; state.query = ""; resetFilters();
  applyPermissions();
  if (!state.project && !wholeLibraryAllowed()) { noProjects(); return; }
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

// ---------- clientes (2 iniciales del código de documentos) ----------
// Clientes conocidos: los de la Cartera de clientes (/clientes/, la lista única de la plataforma) + los de
// /config/iso.js (segmento "proyecto") + los que se crearon con cada proyecto.
let baseClients = null;
const BASE_CLIENTS = () => (baseClients ??= (isoSegment(iso, "proyecto")?.opciones || []).map((o) => ({ ...o, proyectos: [...(o.proyectos || [])] })));
const cartera = { store: null, clientes: [], cargada: false };
const knownClients = () => clientList([...BASE_CLIENTS(), ...cartera.clientes], state.allProjects);

// Lee la cartera la primera vez que se abre ⚙ Proyectos. Sin permiso en la lista, el selector sigue con lo de antes.
async function cargarCartera() {
  if (DEMO || cartera.cargada) return;
  cartera.cargada = true;
  try {
    const { ClientesStore } = await import("/clientes/datos.js");
    cartera.store = new ClientesStore((u, o) => state.regLib.api(u, o));
    cartera.clientes = (await cartera.store.clientes()).filter((c) => c.iniciales).map((c) => ({ codigo: c.iniciales, nombre: c.nombre }));
  } catch (e) { console.warn("No se pudo leer la cartera de clientes", e); }
}
// Un cliente nuevo creado desde un proyecto también queda en la cartera (si la persona puede escribir en ella).
async function agregarACartera({ cliente, iniciales }) {
  if (!cartera.store || cartera.clientes.some((c) => c.codigo === iniciales)) return;
  try {
    await cartera.store.guardar({ nombre: cliente, iniciales, rut: "", direccion: "", giro: "", ciudad: "", web: "", contactos: [], notas: "", logo: "" });
    cartera.clientes.push({ codigo: iniciales, nombre: cliente });
  } catch (e) { console.warn("No se pudo agregar el cliente a la cartera", e); }
}

// Deja el segmento "proyecto" con todos los clientes y cada proyecto ligado a sus iniciales.
function syncClients() {
  const sg = isoSegment(iso, "proyecto");
  if (!sg?.opciones) return;
  const opts = BASE_CLIENTS().map((o) => ({ ...o, proyectos: [...o.proyectos] }));
  for (const p of state.allProjects) {
    if (!p.iniciales) continue;
    let o = opts.find((x) => x.codigo === p.iniciales);
    if (!o) opts.push(o = { codigo: p.iniciales, nombre: p.cliente || p.iniciales, proyectos: [] });
    for (const x of opts) x.proyectos = x.proyectos.filter((c) => c.toUpperCase() !== p.codigo.toUpperCase());
    o.proyectos.push(p.codigo);
  }
  sg.opciones = opts.sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
}

const NEW_CLIENT = "__nuevo";
function fillClientSelect(p) {
  const f = $("projForm"), sel = f.elements.cliente;
  const list = knownClients();
  sel.innerHTML = `<option value="">Elegir cliente…</option>` +
    list.map((c) => `<option value="${esc(c.codigo)}">${esc(c.nombre)} (${esc(c.codigo)})</option>`).join("") +
    `<option value="${NEW_CLIENT}">＋ Nuevo cliente…</option>`;
  const cur = p?.iniciales ? list.find((c) => c.codigo === p.iniciales) : null;
  sel.value = cur ? cur.codigo : "";
  f.elements.clienteNuevo.value = ""; f.elements.iniciales.value = "";
  renderClientFields();
}
function renderClientFields() {
  const f = $("projForm"), isNew = f.elements.cliente.value === NEW_CLIENT;
  $("projNewClient").hidden = !isNew;
  f.elements.clienteNuevo.required = isNew; f.elements.iniciales.required = isNew;
  const { iniciales } = clientFromForm();
  $("projInitials").textContent = iniciales ? `Los códigos de documentos de este proyecto empiezan con ${iniciales}- (ej. ${iniciales}-FS-PC027971-7000-AP-INF-0001).` : "";
}
function clientFromForm() {
  const f = $("projForm"), v = f.elements.cliente.value;
  if (v === NEW_CLIENT) return { cliente: f.elements.clienteNuevo.value.trim(), iniciales: f.elements.iniciales.value.trim().toUpperCase() };
  const c = knownClients().find((x) => x.codigo === v);
  return c ? { cliente: c.nombre, iniciales: c.codigo } : { cliente: "", iniciales: "" };
}
// Propone 2 iniciales a partir del nombre del cliente nuevo (Minera Escondida -> ME).
function suggestInitials(name) {
  const words = String(name).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase().match(/[A-Z]+/g) || [];
  if (!words.length) return "";
  return (words.length > 1 ? words[0][0] + words[1][0] : words[0].slice(0, 2)).slice(0, 2);
}

// Plantilla de carpetas en el formulario del proyecto: uno nuevo propone la plantilla por defecto;
// uno que ya existía muestra la que usa (sin plantilla guardada = plantillaSinAsignar, no se le cambia nada).
function fillProjTemplate(p) {
  const sel = $("projForm").elements.plantilla;
  sel.innerHTML = iso.plantillas.map((t) => `<option value="${esc(t.codigo)}">${esc(t.nombre)}</option>`).join("");
  sel.value = p ? projectTemplateCode(iso, p) : iso.plantillaPorDefecto;
  renderProjTemplateDesc();
}
function renderProjTemplateDesc() {
  const t = findTemplate(iso, $("projForm").elements.plantilla.value);
  const opt = optionalPaths(t.estructura).length;
  $("projTplDesc").textContent = [t.descripcion, opt ? `Carpetas opcionales (se activan en el panel ✓ ISO): ${optionalPaths(t.estructura).map((o) => o.nombre).join(", ")}.` : ""].filter(Boolean).join(" ");
}

// ---------- gestionar proyectos ----------
function openProjects() {
  $("projectsDlg").showModal();
  // Un administrador deja la lista con todas sus columnas (CreadoPor llegó después): un jefe no puede agregarlas.
  if (permissions(state.me, null).manageProjects && state.registry.status === "ok") state.registry.ensureColumns?.().catch(() => {});
  renderProjectsDlg();
  resetProjectForm();
  if (!cartera.cargada) cargarCartera().then(() => {
    // Rehace el selector con los clientes de la cartera sin perder lo que ya se eligió.
    const f = $("projForm"), v = f.elements.cliente.value;
    if (!$("projectsDlg").open || v === NEW_CLIENT) return;
    const p = state.allProjects.find((x) => x.id && x.id === f.elements.id.value) || null;
    fillClientSelect(p);
    if (v) f.elements.cliente.value = v;
    renderClientFields();
  });
}

// Un jefe de proyecto agrega proyectos y edita los que él creó; el resto (y quitar) es de administradores.
const puedeEditarProyecto = (p) => permissions(state.me, null).manageProjects || (p?.origen === "lista" && creadoPor(state.me, p));

function renderProjectsDlg() {
  const reg = state.registry;
  const note = $("projNote"), admin = permissions(state.me, null).manageProjects;
  if (reg.status === "missing" && !admin) {
    note.hidden = false;
    note.textContent = `La lista ${reg.listName} todavía no existe. Pide a un administrador que la cree en ⚙ Proyectos.`;
  } else if (reg.status === "missing") {
    note.hidden = false;
    note.innerHTML = `La lista <b>${esc(reg.listName)}</b> todavía no existe en ${esc(reg.hostname + reg.sitePath)}.
      <button id="projCreateList" class="btn primary" type="button">Crear lista</button>
      <div class="muted">Hace falta ser propietario del sitio. También puedes crearla a mano (ver README).</div>`;
  } else if (reg.status === "error") {
    note.hidden = false;
    note.textContent = "No se pudo leer la lista de proyectos: " + (reg.error || "error desconocido");
  } else { note.hidden = true; }
  const canEdit = reg.status === "ok";
  $("projForm").querySelectorAll("input,button,select").forEach((el) => { el.disabled = !canEdit; });
  // El jefe ve sus proyectos (los que lleva o creó); el administrador, todos.
  const lista = admin ? state.allProjects : state.projects;
  $("projSub").textContent = admin ? "" : "Agrega un proyecto nuevo: quedas asignado a él como jefe de proyecto. Puedes editar los que agregaste tú; quitar o cambiar los demás lo hace un administrador.";
  $("projSub").hidden = admin;
  $("projRows").innerHTML = lista.length ? lista.map((p) => !admin && !puedeEditarProyecto(p) ? `<li>
      <div class="pinfo"><b>${esc(projLabel(p))}</b> <span class="code">${esc(p.codigo)}</span>
        <div class="muted purl">${esc(p.url || [p.sitio, p.biblioteca, p.carpeta].filter(Boolean).join(" / "))}</div></div>
      <div class="pact"><span class="muted pfile">lo edita un administrador</span></div></li>` : `<li>
      <div class="pinfo"><b>${esc(projLabel(p))}</b> <span class="code">${esc(p.codigo)}</span>
        <div class="muted purl">${esc(p.url || [p.sitio, p.biblioteca, p.carpeta].filter(Boolean).join(" / "))}</div></div>
      ${p.origen === "lista" ? `<div class="pact">
        <button class="icon-btn" data-pfolder="${esc(p.id)}" type="button" ${canEdit ? "" : "disabled"}>${ic("folder")} Cambiar carpeta</button>
        <button class="icon-btn" data-pedit="${esc(p.id)}" type="button" ${canEdit ? "" : "disabled"}>${ic("pencil")} Editar</button>
        ${admin ? `<button class="icon-btn" data-pdel="${esc(p.id)}" type="button" ${canEdit ? "" : "disabled"}>Quitar</button>` : ""}</div>`
        : `<div class="pact"><span class="muted pfile">archivo de configuración</span>
        <button class="icon-btn" data-pfilefolder="${esc(p.codigo)}" type="button" ${canEdit ? "" : "disabled"}
          title="Guarda el proyecto en la lista con la carpeta nueva; reemplaza al del archivo">${ic("folder")} Cambiar carpeta</button></div>`}
    </li>`).join("") : '<li class="muted">Todavía no hay proyectos.</li>';
}

// p: proyecto a editar. focusFolder: abre el formulario con el campo de carpeta listo para pegar la nueva URL.
function resetProjectForm(p = null, focusFolder = false) {
  const f = $("projForm");
  f.reset();
  f.elements.id.value = p?.id || "";
  if (p) { f.elements.nombre.value = p.nombre; f.elements.codigo.value = p.codigo; f.elements.url.value = p.url || ""; }
  fillClientSelect(p);
  fillProjTemplate(p);
  $("projFormTitle").textContent = !p ? "Agregar proyecto" : focusFolder ? `Cambiar carpeta de ${p.nombre}` : `Editar ${p.nombre}`;
  if (focusFolder) {
    f.scrollIntoView({ block: "nearest" });
    f.elements.url.focus(); f.elements.url.select();
  }
  $("projCancel").hidden = !p;
  $("projMsg").textContent = ""; $("projMsg").className = "muted";
}

// Al cambiar el código de un proyecto, sus usuarios pasan al código nuevo (cada fila guarda códigos). Devuelve el aviso.
async function recodificarUsuarios(antes, ahora) {
  try {
    const { users } = await state.roles.whoAmI(state.account);
    if (state.roles.users?.status === "error") throw new Error(state.roles.users.error);
    const filas = reemplazarCodigos(users, [{ antes, ahora }]);
    for (const { user: u, proyectos } of filas) await state.roles.saveUser({ id: u.id, nombre: u.nombre, correo: u.correo, rol: u.rol, proyectos }, users);
    state.users = (await state.roles.whoAmI(state.account)).users;
    try { localStorage.setItem("absolute.usuariosCambiados", String(Date.now())); } catch {}
    return `. Código ${ahora} actualizado en ${filas.length} usuario${filas.length === 1 ? "" : "s"}. Si el proyecto tenía permisos propios en SharePoint, vuelve a aplicarlos en ✓ ISO.`;
  } catch (e) {
    console.warn(e);
    return `. ⚠ No se pudo pasar a los usuarios al código ${ahora} (${e.message}): hazlo en Gestión de usuarios.`;
  }
}

async function saveProjectForm(e) {
  e.preventDefault();
  const f = e.target, msg = $("projMsg");
  const data = { id: f.elements.id.value || undefined, nombre: f.elements.nombre.value, codigo: f.elements.codigo.value, url: f.elements.url.value, ...clientFromForm(),
    plantilla: f.elements.plantilla.value || undefined, creadoPor: state.me?.email };
  const admin = permissions(state.me, null).manageProjects;
  const previo = data.id ? state.allProjects.find((p) => p.id === data.id) : null;
  if (!admin && (data.id ? !puedeEditarProyecto(previo) : !permissions(state.me, null).addProjects)) {
    msg.className = "err"; msg.textContent = "✗ Sólo un administrador puede cambiar este proyecto.";
    return;
  }
  msg.className = "muted"; msg.textContent = "Comprobando la carpeta…";
  try {
    const nuevo = f.elements.cliente.value === NEW_CLIENT;
    const saved = await state.registry.save(data, state.allProjects.filter((p) => p.origen === "lista"), knownClients());
    if (nuevo) await agregarACartera(data);
    const recod = admin && previo && previo.codigo.toLowerCase() !== saved.codigo.toLowerCase() ? await recodificarUsuarios(previo.codigo, saved.codigo) : "";
    await reloadProjects(saved.codigo);
    renderProjectsDlg(); resetProjectForm();
    msg.textContent = `✓ Guardado: ${saved.nombre}` + (!admin && !data.id ? ". Quedaste asignado como jefe de proyecto." : "") + recod;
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
  const folder = t.closest("[data-pfolder]"), fileFolder = t.closest("[data-pfilefolder]");
  if (edit) resetProjectForm(state.allProjects.find((p) => p.id === edit.dataset.pedit));
  if (folder) resetProjectForm(state.allProjects.find((p) => p.id === folder.dataset.pfolder), true);
  if (fileFolder) {
    // Proyecto del archivo de configuración: se guarda en la lista con el mismo código (la lista gana).
    const p = state.allProjects.find((x) => x.origen !== "lista" && x.codigo === fileFolder.dataset.pfilefolder);
    if (p) resetProjectForm({ nombre: p.nombre, codigo: p.codigo, url: "", cliente: p.cliente, iniciales: p.iniciales, plantilla: p.plantilla, opcionales: p.opcionales }, true);
  }
  if (del) {
    const p = state.allProjects.find((x) => x.id === del.dataset.pdel);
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
  state.allProjects = await state.registry.load();
  syncClients();
  state.me = conProyectosCreados(state.me, state.allProjects);
  state.projects = visibleProjects(state.me, state.allProjects);
  if (selectCode !== undefined) {
    renderProjectSelect();
    return switchProject(selectCode ?? (state.projects[0]?.codigo || ALL));
  }
  if (state.project) state.project = state.projects.find((p) => p.codigo === state.project.codigo) || state.project;
  useProjectStructure(iso, state.project);
  renderProjectSelect();
}

// ---------- render ----------
function renderBreadcrumb() {
  const bc = $("breadcrumb");
  if (state.query) {
    $("folderTitle").textContent = `Resultados para “${state.query}”`;
    $("btnUp").hidden = true;
    bc.innerHTML = `<button data-depth="0">${esc(rootLabel())}</button><span class="sep">›</span>` +
      `<span class="current">Resultados para “${esc(state.query)}”</span>` +
      `<button class="clear-search" data-clear="1" title="Volver a la carpeta">${ic("x")} Cerrar búsqueda</button>`;
    return;
  }
  const crumbs = [{ id: null, name: rootLabel() }, ...state.path];
  $("folderTitle").textContent = crumbs.at(-1).name.replace(/^…\//, "");
  $("btnUp").hidden = crumbs.length < 2;
  bc.innerHTML = crumbs.map((c, i) => {
    const last = i === crumbs.length - 1;
    const sep = i ? '<span class="sep">›</span>' : "";
    return sep + (last ? `<span class="current">${esc(c.name)}</span>` : `<button data-depth="${i}">${esc(c.name)}</button>`);
  }).join("");
  bc.scrollLeft = bc.scrollWidth; // en el celular la ruta es una sola línea: se ve la carpeta actual
}

function visibleItems() {
  const q = state.query ? "" : $("search").value.trim().toLowerCase();
  const st = $("statusFilter").value;
  const adv = advFilters();
  const { key, desc } = state.sort;
  return state.items
    .filter((i) => !q || i.name.toLowerCase().includes(q) || String(i.reviewer).toLowerCase().includes(q) || String(i.code || "").toLowerCase().includes(q))
    .filter((i) => !st || i.status === st)
    .filter((i) => matchesAdv(i, adv))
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
  $("sortKey").value = state.sort.key;
  $("sortDir").innerHTML = ic(state.sort.desc ? "arrow-down" : "arrow-up");
  $("sortDir").title = state.sort.desc ? "Descendente" : "Ascendente";
  $("itemCount").textContent = `${items.length} elemento${items.length === 1 ? "" : "s"}`;
  const drag = canMove() && !TOUCH(); // en PC se arrastra; en celular/tablet, ⋮ → Mover a…
  $("rows").innerHTML = items.map((it) => {
    if (it.queued) return queuedRow(it);
    const name = it.isFolder
      ? `<button data-open="${esc(it.id)}">${esc(it.name)}</button><span class="muted">${it.childCount != null ? ` · ${it.childCount}` : ""}</span>`
      : `<button data-pv="${esc(it.id)}" title="Vista previa">${esc(it.name)}</button>`;
    const isPdf = !it.isFolder && /\.pdf$/i.test(it.name);
    const vurl = viewerUrl(it);
    const cc = state.comments.get(it.id) || { total: 0, open: 0 };
    // Indicador de comentarios: rojo con el número de abiertos; verde ✓ si todos están resueltos.
    const cTitle = cc.open ? `${cc.open} comentario${cc.open === 1 ? "" : "s"} sin resolver (de ${cc.total})` : `${cc.total} comentario${cc.total === 1 ? "" : "s"}, todos resueltos`;
    const cInner = cc.open ? `${ic("comment")}<b>${cc.open}</b>` : `${ic("comment")}${ic("check")}`;
    const cmt = isPdf && cc.total ? (vurl
      ? `<a class="cmt${cc.open ? " open" : " done"}" href="${esc(vurl)}" title="${esc(cTitle)}">${cInner}</a>`
      : `<span class="cmt${cc.open ? " open" : " done"}" title="${esc(cTitle)}">${cInner}</span>`) : "";
    const code = it.code ? `<span class="code">${esc(it.code)}</span>` : "";
    const pend = !it.isFolder && pendingFor(it.id)
      ? `<span class="badge rej pend" title="Solicitado por ${esc(pendingFor(it.id).solicitanteNombre)}">${ic("clock")} Borrado pendiente</span>` : "";
    const path = state.query ? `<div class="path muted">${esc(it.parentPath ? "/" + it.parentPath : "/")}</div>` : "";
    const ost = offState(it);
    const offBadge = ost === "local" ? `<span class="off-badge ok" title="${esc(offTitle(it))}">${ic("check")} En el equipo</span>`
      : ost === "desactualizado" ? `<span class="off-badge old" title="La copia del equipo es anterior a la de SharePoint${navigator.onLine ? "; se actualiza sola" : ""}">${ic("refresh")} Copia anterior</span>` : "";
    // Las acciones (ver, guardar, comentar, descargar…) están en el menú ⋮ de cada fila.
    const more = `<button class="more-btn" data-more="${esc(it.id)}" aria-label="Opciones de ${esc(it.name)}" title="Opciones"><svg viewBox="0 0 24 24" width="22" height="22" aria-hidden="true"><circle cx="5" cy="12" r="1.8"/><circle cx="12" cy="12" r="1.8"/><circle cx="19" cy="12" r="1.8"/></svg></button>`;
    const unavail = !navigator.onLine && !ost && !it.isFolder;
    return `<tr data-id="${esc(it.id)}"${it.isFolder ? ' data-folder="1"' : ""}${drag ? ' draggable="true"' : ""}${unavail ? ' class="unavail" title="Sin conexión: este archivo no está guardado en el equipo"' : ""}>
      <td class="c-name"><div class="name-cell"><span class="ico">${fileIco(it)}</span><div class="nm">${name}<span class="cmt-m">${cmt}</span>${code}${pend}${offBadge}${path}<div class="sub">${it.status ? `<span class="st ${badgeClass(it.status)}">${esc(it.status)}</span>` : ""}<span>${esc(subLine(it))}</span></div></div>${more}</div></td>
      <td class="c-meta c-rev">${esc(it.revision)}</td>
      <td class="c-meta c-mod" title="${esc(fmtDate(it.modified))}">${fmtShort(it.modified) || "—"}</td>
      <td class="c-meta c-desc"${it.description ? ` title="${esc(it.description)}"` : ""}><div class="dtxt">${esc(it.description)}</div></td>
      <td class="c-meta c-version">${it.version ? `<span class="vpill">V${esc(String(it.version).replace(/\.0$/, ""))}</span>` : ""}</td>
      <td class="c-meta c-status">${it.status ? `<span class="badge ${badgeClass(it.status)}">${esc(it.status)}</span>` : ""}</td>
      <td class="c-meta c-by">${it.modifiedBy ? `<span class="who">${avatar(it.modifiedBy)}<span>${esc(it.modifiedBy)}</span></span>` : ""}</td>
      <td class="c-meta c-cmt">${cmt}</td>
      <td class="c-more">${more}</td>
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
  // volver = esta vista del explorador (proyecto y carpeta), para el botón "Volver a la carpeta" del visor.
  const back = location.pathname + location.search + location.hash;
  return `${CONFIG.pdfViewerUrl}?drive=${encodeURIComponent(state.lib.drive?.id || "")}&item=${encodeURIComponent(it.id)}&volver=${encodeURIComponent(back)}`;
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
  navRecord();
  $("loading").hidden = false; $("rows").innerHTML = ""; $("empty").hidden = true;
  state.comments = new Map();
  renderBreadcrumb();
  renderFilterChip();
  try {
    state.items = state.query
      ? await state.lib.search(state.query)
      : [...await state.lib.listChildren(currentFolderId()), ...queuedHere()];
    banner(DEMO ? "Modo demostración: datos simulados, nada se guarda en SharePoint." : "");
    renderOfflineBar();
    if (state.query) state.tree.clearSelection();
    else {
      // Primero los antecesores (pueden necesitar cargarse), después los hijos que ya trajo la lista.
      const items = state.items, folder = currentFolderId();
      state.tree.setPath(state.path).then(() => state.tree.setChildren(folder, items));
    }
  } catch (e) {
    state.items = state.query ? [] : queuedHere();
    banner(e.offline ? "Sin conexión: esta carpeta no está guardada en el equipo. Las carpetas marcadas con ✓ se pueden abrir sin señal. Igual puedes agregar carpetas y fotos: se suben al volver la señal."
      : "No se pudo leer la carpeta: " + e.message, true);
  } finally {
    $("loading").hidden = true;
  }
  $("empty").textContent = state.query
    ? "No hay resultados para esta búsqueda."
    : "Esta carpeta está vacía. Arrastra archivos aquí para subirlos.";
  renderStatusOptions();
  renderRows();
  loadComments();
  if (!state.query) refreshOfflineCopies();
}

// ---------- botón Atrás (Android, navegador) ----------
// Cada carpeta abierta (y cada búsqueda) es una entrada del historial, con la ruta en la URL
// para poder volver/compartir. Atrás cierra primero lo que esté abierto (diálogo, panel de la
// vista previa, panel de carpetas del celular) y si no hay nada abierto sube a la carpeta anterior.
// Debajo de la carpeta raíz queda una entrada "base": llegar a ella vuelve al portal.
const nav = { popping: false, ignorePops: 0, capas: [] };
const navKey = () => JSON.stringify([state.project?.codigo || ALL, state.path.map((p) => p.id), state.query]);
function navUrl() {
  if (state.query) return location.href;
  const h = state.path.map((p) => `${p.id}:${encodeURIComponent(p.name)}`).join("/");
  return h ? `#${h}` : location.pathname + location.search;
}
function navRecord() {
  const st = { exp: "nav", proyecto: state.project?.codigo || ALL, path: state.path, query: state.query, key: navKey() };
  const cur = history.state;
  const push = !nav.popping && (cur?.exp === "base" || (cur?.exp === "nav" && cur.key !== st.key));
  if (push) history.pushState(st, "", navUrl());
  else history.replaceState(st, "", navUrl());
}
function navInit() {
  // Al entrar (no al recargar) se deja la entrada "base" debajo de la carpeta actual.
  if (history.state?.exp !== "nav") history.replaceState({ exp: "base" }, "", location.pathname + location.search);
  // Orden en que se abrieron los diálogos, para cerrar primero el de más arriba.
  const mo = new MutationObserver((muts) => {
    for (const m of muts) {
      const d = m.target;
      nav.capas = nav.capas.filter((x) => x !== d);
      if (d.open) nav.capas.push(d);
    }
  });
  document.querySelectorAll("dialog").forEach((d) => mo.observe(d, { attributes: true, attributeFilter: ["open"] }));
  addEventListener("popstate", onNavPop);
}
// Cierra lo que esté abierto más arriba. Devuelve true si cerró algo.
function closeTopLayer() {
  const dlg = [...nav.capas].reverse().find((d) => d.open) || document.querySelector("dialog[open]");
  if (dlg) {
    if (dlg.id === "preview" && dlg.classList.contains("panel-open")) { setPanel(null); return true; }
    // Igual que la tecla Esc: avisa "cancel" (algunos diálogos esperan respuesta) y cierra.
    if (dlg.dispatchEvent(new Event("cancel", { cancelable: true }))) dlg.close();
    return true;
  }
  if (MOBILE() && isTreeOpen()) { setTreeOpen(false); return true; }
  return false;
}
async function onNavPop(e) {
  if (nav.ignorePops > 0) { nav.ignorePops--; return; }
  const st = e.state;
  if (closeTopLayer()) {
    // Atrás sólo cerró algo: se vuelve a la entrada de la que veníamos, sin recargar.
    nav.ignorePops++;
    history.go(1);
    return;
  }
  if (st?.exp === "base") {
    // Carpeta raíz: Atrás vuelve al portal.
    const ref = document.referrer ? new URL(document.referrer) : null;
    if (ref && ref.origin === location.origin && ref.pathname.startsWith("/plataforma")) history.back();
    else location.replace((window.ABSOLUTE_MARCA?.inicio || "/plataforma/") + (DEMO ? "?demo=1" : ""));
    return;
  }
  if (st?.exp !== "nav") return;
  nav.popping = true;
  try {
    if (st.proyecto !== (state.project?.codigo || ALL) && (st.proyecto === ALL || state.projects.some((p) => p.codigo === st.proyecto))) {
      return await switchProject(st.proyecto, st.path || []);
    }
    state.path = st.path || [];
    resetFilters();
    state.query = st.query || "";
    if (state.query) $("search").value = state.query;
    if (MOBILE() && isTreeOpen()) setTreeOpen(false);
    load();
  } finally { nav.popping = false; }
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
  resetFilters();
  load();
}

// Con el diálogo modal abierto, lo de fuera queda inerte: el enlace se inserta dentro.
function saveLink(a) {
  const host = $("preview").open ? $("preview") : document.body;
  host.appendChild(a); a.click(); a.remove();
}

// En el celular (y en la app instalada) el enlace temporal de SharePoint abre fuera de la
// app y suele fallar: allí se baja el contenido y se guarda desde la propia página.
const IOS = () => /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
const STANDALONE = () => matchMedia("(display-mode: standalone)").matches || navigator.standalone === true;
// En la app nativa (app-nativa.js) los enlaces de SharePoint saldrían al navegador: siempre por blob.
const MOBILE_DL = () => PHONE() || STANDALONE() || matchMedia("(pointer: coarse)").matches || !!window.AbsoluteNativo?.enApp;

// PDF con comentarios del visor (todos, de cualquier versión del documento): pregunta "Original" o "Con comentarios".
// Devuelve "cancel", null (descargar el original como siempre) o el File ya aplanado.
async function withCommentsChoice(it, versionId) {
  if (!it || !/\.pdf$/i.test(it.name) || !navigator.onLine) return null;
  let marks;
  try {
    // Sin mirar el contador de la lista: queda viejo si se acaba de comentar en la vista previa.
    marks = await state.lib.commentsFor(it.id);
  } catch (e) { console.warn("Comentarios para descargar:", e.message); return null; }
  if (!marks.length) return null;
  const choice = await preguntarDescarga(it.name);
  if (!choice) return "cancel";
  if (choice === "original") return null;
  banner(`Preparando ${it.name} con comentarios…`);
  const blob = versionId ? await state.lib.versionBlob(it.id, versionId) : await state.lib.fileBlob(it.id);
  const bytes = await pdfConComentarios(new Uint8Array(await blob.arrayBuffer()), marks);
  banner("");
  const name = versionId ? withVersion(it.name, versionId) : it.name;
  return new File([bytes], nombreConComentarios(name), { type: "application/pdf" });
}
const withVersion = (n, vid) => { const dot = n.lastIndexOf("."); return dot > 0 ? `${n.slice(0, dot)} (v${vid})${n.slice(dot)}` : `${n} (v${vid})`; };

async function download(id) {
  const it = state.items.find((i) => i.id === id);
  const name = it?.name || "archivo";
  try {
    const flat = await withCommentsChoice(it);
    if (flat === "cancel") return;
    if (flat) return await saveFile(flat);
    if (!MOBILE_DL() && navigator.onLine) {
      const url = await state.lib.downloadUrl(id);
      if (!url) throw new Error("SharePoint no entregó el enlace de descarga.");
      const a = document.createElement("a");
      a.href = url; a.download = name; a.rel = "noopener";
      return saveLink(a);
    }
    banner(`Descargando ${name}…`);
    const blob = await state.lib.fileBlob(id);
    banner("");
    await saveFile(new File([blob], name, { type: blob.type || it?.mimeType || "application/octet-stream" }));
  } catch (e) { banner(`No se pudo descargar ${name}: ${e.message}`, true); }
}

// iPhone: la hoja de compartir trae "Guardar en Archivos" (un enlace con download no
// funciona en la app instalada). Android y escritorio: descarga normal desde un blob.
async function saveFile(file) {
  if (IOS() && navigator.canShare?.({ files: [file] })) {
    try { await navigator.share({ files: [file] }); return; }
    catch (e) {
      if (e.name === "AbortError") return; // el usuario cerró la hoja
      if (e.name === "NotAllowedError") return offerSave(file); // pasó demasiado tiempo desde el toque
      throw e;
    }
  }
  const url = URL.createObjectURL(file);
  const a = document.createElement("a");
  a.href = url; a.download = file.name; a.rel = "noopener";
  saveLink(a);
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function offerSave(file) {
  const dlg = $("saveDlg");
  $("saveName").textContent = file.name;
  $("saveGo").onclick = () => {
    dlg.close();
    navigator.share({ files: [file] }).catch((e) => { if (e.name !== "AbortError") banner("No se pudo guardar: " + e.message, true); });
  };
  dlg.showModal();
}

// Tocar un archivo: las notas (NOTA_….docx) se abren como hoja para seguir editándolas.
function preview(id) {
  const it = state.items.find((i) => i.id === id);
  if (it && !it.queued && !it.isFolder && esNota(it.name)) return openNote(it);
  return previewFile(id);
}
async function previewFile(id) {
  const it = state.items.find((i) => i.id === id);
  if (!it || it.queued) return;
  const dlg = $("preview");
  $("previewTitle").textContent = it.name;
  $("previewMeta").textContent = [it.version && `v${it.version}`, it.status, it.reviewer && `Revisor: ${it.reviewer}`]
    .filter(Boolean).join(" · ");
  $("previewDl").onclick = () => download(id);
  $("previewNewVer").onclick = () => pickNewVersion(id);
  $("previewNewVer").hidden = !can().upload;
  state.previewId = id;
  track(ACCIONES.VER, it);
  setPanel(null);
  $("versionsList").innerHTML = "";
  const vurl = viewerUrl(it);
  $("previewViewer").hidden = !vurl;
  $("previewViewer").href = vurl || "#";
  $("previewMsg").hidden = false; $("previewMsg").textContent = "Cargando vista previa…";
  setPreviewSrc("about:blank").hidden = true;
  cerrarCad();
  dlg.showModal();
  // PDF: la vista previa es el visor (embebido), así se ven los comentarios desde el inicio.
  dlg.classList.toggle("embedded", !!vurl);
  if (vurl) {
    setPreviewSrc(vurl + "&embed=1").hidden = false; $("previewMsg").hidden = true;
    return;
  }
  $("previewSp").hidden = !(CAD_RE.test(it.name) && it.webUrl && it.webUrl !== "#");
  $("previewSp").href = it.webUrl || "#";
  if (CAD_RE.test(it.name)) return previewCad(it);
  return previewSharePoint(it);
}

async function previewSharePoint(it) {
  const id = it.id;
  if (!navigator.onLine) return previewOffline(it);
  try {
    const url = await state.lib.previewUrl(id);
    if (!url) throw new Error("este tipo de archivo no tiene vista previa");
    setPreviewSrc(url).hidden = false; $("previewMsg").hidden = true;
  } catch (e) {
    $("previewMsg").textContent = "No se pudo mostrar la vista previa: " + e.message + (DWG_RE.test(it.name)
      ? ". Prueba con «Abrir en SharePoint» o descárgalo." : ". Puedes descargarlo.");
  }
}

// ---------- planos AutoCAD ----------
// DXF y DWG se dibujan con el visor propio (/compartido/visor-dxf.js): pellizco y arrastre sobre
// el plano, capas, y sin señal con la copia del equipo. El DWG antes se convierte a DXF en el
// navegador con LibreDWG (/compartido/visor-dwg.js). Si eso falla, queda la vista de SharePoint.
const DWG_RE = /\.dwg$/i, CAD_RE = /\.(dwg|dxf)$/i;
const CAD_MAX = 60 * 1024 * 1024;
let visorCad = null;
function cerrarCad() {
  if (visorCad) { visorCad.destruir(); visorCad = null; }
  $("previewCad").hidden = true;
}
async function previewCad(it) {
  const id = it.id, dwg = DWG_RE.test(it.name);
  const vigente = () => state.previewId === id && $("preview").open;
  let texto;
  try {
    if (it.size > CAD_MAX) throw new Error(`el archivo pesa ${fmtSize(it.size)}, demasiado para verlo aquí`);
    $("previewMsg").textContent = "Cargando plano…";
    const [blob, visor, conv] = await Promise.all([
      navigator.onLine ? state.lib.fileBlob(id) : off.abrirGuardado(driveId(), id).catch(() => null),
      import("/compartido/visor-dxf.js?v=2"),
      dwg ? import("/compartido/visor-dwg.js?v=1") : null,
    ]);
    if (!blob) {
      $("previewMsg").textContent = "Sin conexión: este plano no está guardado en el equipo. Con señal, usa «Disponible sin conexión» para tenerlo en obra.";
      return;
    }
    if (!vigente()) return;
    if (dwg) {
      $("previewMsg").textContent = "Preparando el plano DWG… (la primera vez tarda unos segundos)";
      texto = await conv.dwgADxf(await blob.arrayBuffer());
    } else {
      texto = (await import("/compartido/visor-dwg.js?v=1")).decodificarDxf(new Uint8Array(await blob.arrayBuffer()));
    }
    if (!vigente()) return;
    $("previewCad").hidden = false;
    visorCad = visor.montarVisorDxf($("previewCad"), texto);
    $("previewMsg").hidden = true;
  } catch (e) {
    cerrarCad();
    if (!vigente()) return;
    $("previewMsg").hidden = false;
    console.warn("Visor de planos:", e);
    // DWG que no se pudo dibujar: se intenta la vista previa de SharePoint.
    if (dwg && navigator.onLine && !DEMO) return previewSharePoint(it);
    $("previewMsg").textContent = "No se pudo mostrar el plano: " + e.message + ". Puedes descargarlo" + (it.webUrl && it.webUrl !== "#" ? " o abrirlo en SharePoint." : ".");
  }
}

// Cambiar el src de un iframe ya cargado agrega una entrada al historial (y Atrás la
// "consumía" sin cerrar nada): se reemplaza el iframe por uno nuevo con la dirección puesta.
function setPreviewSrc(url) {
  const old = $("previewFrame"), f = old.cloneNode(false);
  f.src = url;
  old.replaceWith(f);
  return f;
}

// ---------- propiedades y flujo ----------
function setPanel(which) {
  for (const [p, b] of [["propsPanel", "previewPropsBtn"], ["versionsPanel", "previewVersionsBtn"]]) {
    const on = p === which;
    $(p).hidden = !on; $(b).setAttribute("aria-expanded", String(on));
  }
  $("preview").classList.toggle("panel-open", !!which);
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
  const perm = can();
  const canSubmit = perm.submitReview && (it.status === CONFIG.workflow.draft || !it.status);
  applyItemActions(it);
  $("propsHead").innerHTML = `<span class="ph-ico">${fileIco(it)}</span><div class="ph-name">${esc(it.name)}</div><div class="muted">${esc(subLine(it))}</div>`;
  $("propsInfo").innerHTML = [["Versión", it.version], ["Tamaño", it.size ? fmtSize(it.size) : ""],
    ["Modificado", it.modified ? fmtDate(it.modified) : ""], ["Modificado por", it.modifiedBy]]
    .filter(([, v]) => v).map(([k, v]) => `<div><dt>${esc(k)}</dt><dd>${esc(v)}</dd></div>`).join("");
  $("propsStatus").innerHTML =
    (it.status ? `<span class="badge ${badgeClass(it.status)}">${esc(it.status)}</span>` : '<span class="muted">Sin estado</span>') +
    (it.reviewer ? `<span class="muted">Revisor: ${esc(it.reviewer)}</span>` : "") +
    (canSubmit ? '<button id="propsSubmit" class="btn primary" type="button">Enviar a revisión</button>' : "") +
    (canSubmit
      ? `<div class="note">Al enviar, Power Automate pide la aprobación a los revisores.${it.reviewer ? "" : " Falta asignar Revisor en SharePoint."}</div>`
      : '<div class="note">El estado lo actualiza el flujo de aprobación.</div>');
  form.innerHTML = '<div class="muted">Cargando…</div>';
  const defs = await state.lib.columnDefs();
  const guess = nameDefaults(it);
  const rows = await Promise.all(CONFIG.properties.map(async (p) => {
    const isDesc = p.key === DESC_KEY;
    const stored = isDesc ? it.description : f[p.key];
    // Casillas vacías: se llenan con lo que dice el nombre codificado del documento.
    let v = stored == null || stored === "" ? guess[p.key] ?? stored : stored;
    if (p.person) v = await state.lib.personName(f, p.key);
    if (p.date) v = v ? fmtDate(v) : "";
    const def = defs.get(p.key);
    const ro = !perm.editProps || !p.editable || (!isDesc && def?.readOnly) || p.person || p.date;
    const dis = (ro ? " disabled" : "") + ` data-orig="${esc(stored ?? "")}"` + (isDesc ? " data-desc" : "");
    let input;
    if (def?.choices && !ro) {
      const opts = [...new Set(["", ...def.choices, ...(v ? [v] : [])])];
      input = `<select name="${esc(p.key)}"${dis}>${opts.map((o) => `<option${o === v ? " selected" : ""}>${esc(o)}</option>`).join("")}</select>`;
    } else if (p.multiline) {
      input = `<textarea name="${esc(p.key)}" rows="3"${dis}>${esc(v ?? "")}</textarea>`;
    } else {
      input = `<input name="${esc(p.key)}" value="${esc(v ?? "")}"${dis}>`;
    }
    if (ro) return `<div class="prop-ro"><span>${esc(p.label)}</span><b>${esc(v || "—")}</b></div>`;
    return `<label>${esc(p.label)}${input}</label>`;
  }));
  form.innerHTML = rows.join("") + (perm.editProps
    ? '<div class="row-actions"><button class="btn primary" type="submit">Guardar</button><span id="propsMsg" class="muted"></span></div>'
    : '<div class="note muted">Tu rol sólo permite ver este documento.</div>');
}

async function saveProps(e) {
  e.preventDefault();
  if (!can().editProps) return;
  const it = state.items.find((i) => i.id === state.previewId);
  // Sólo se guarda lo que cambió respecto de lo guardado en SharePoint (data-orig); las casillas
  // precargadas desde el nombre también cuentan como cambio, así quedan registradas.
  const patch = {};
  let desc = null;
  for (const el of $("propsForm").querySelectorAll("[name]:not([disabled])")) {
    if (el.value === (el.dataset.orig ?? "")) continue;
    if ("desc" in el.dataset) desc = el.value;
    else patch[el.name] = el.value === "" ? null : el.value;
  }
  const msg = $("propsMsg");
  if (desc === null && !Object.keys(patch).length) { msg.textContent = "Sin cambios."; return; }
  msg.textContent = "Guardando…";
  try {
    // La descripción va aparte: si otra columna falla (p. ej. una opción que no existe), igual queda guardada.
    if (desc !== null) await saveDescription(it, desc);
    let warn = "";
    if (Object.keys(patch).length) {
      try { await state.lib.updateFields(it, patch); }
      catch (err) { if (desc === null) throw err; warn = " (la descripción sí; otras propiedades no: " + err.message + ")"; }
    }
    track(ACCIONES.MODIFICAR, it);
    await refreshAfterChange();
    $("propsMsg").textContent = warn ? "✓ Guardado" + warn : "✓ Guardado";
  } catch (err) { msg.textContent = "✗ " + err.message; }
}

// ---------- descripción ----------
const DESC_KEY = "Descripcion"; // clave de la propiedad "Descripción" en CONFIG.properties
const normTxt = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();

// Columnas de la biblioteca que guardan la descripción: las de CONFIG.columns.description que existan
// y, si no, cualquiera llamada "Descripción" o "Description".
async function descColumns() {
  const cols = await state.lib.columnDefs();
  const names = CONFIG.columns.description || [DESC_KEY];
  if (!cols.size) return [names[0]];
  const ok = (k) => cols.has(k) && !cols.get(k).readOnly;
  const found = names.filter(ok);
  if (found.length) return found;
  for (const [k, d] of cols) if (!d.readOnly && ["descripcion", "description"].includes(normTxt(d.displayName))) return [k];
  return [];
}

// Guarda la descripción sin tocar ninguna otra propiedad. Si la biblioteca no tiene la columna, la crea.
async function saveDescription(it, text) {
  let cols = await descColumns();
  if (!cols.length) {
    try { await state.lib.addTextColumn(DESC_KEY, "Descripción"); }
    catch (err) { throw new Error("la biblioteca no tiene la columna Descripción y no se pudo crear (" + err.message + "). Pide al propietario del sitio que la agregue."); }
    cols = [DESC_KEY];
  }
  // La primera columna recibe el texto; las demás que ya tengan algo se igualan, para que no quede una descripción vieja a la vista.
  const value = text.trim() || null;
  const patch = { [cols[0]]: value };
  for (const k of cols.slice(1)) if (it.fields?.[k]) patch[k] = value;
  await state.lib.updateFields(it, patch);
}

// Lo que se deduce del nombre codificado (Código, Disciplina, Tipo…) para precargar casillas vacías.
function nameDefaults(it) {
  const parsed = it.isFolder ? null : parseNameCode(iso, it.name);
  if (!parsed) return {};
  const out = codeFields(parsed, iso);
  if (state.project?.codigo) out.Proyecto = state.project.codigo;
  return out;
}

// Diálogo corto: sólo la descripción. Lo demás se muestra ya lleno (de SharePoint o del nombre) y no se pide.
function openDescription(it) {
  if (!can().editProps) return;
  const dlg = $("descDlg"), f = it.fields || {}, guess = nameDefaults(it);
  dlg.dataset.id = it.id;
  $("descTitle").textContent = it.description ? "Editar descripción" : "Agregar descripción";
  $("descFile").textContent = it.name;
  const labels = new Map(CONFIG.properties.map((p) => [p.key, p.label]));
  const used = new Set(labels.values());
  for (const sg of isoSegments(iso)) if (sg.columna && !labels.has(sg.columna)) labels.set(sg.columna, used.has(sg.etiqueta) ? sg.columna : sg.etiqueta);
  const keys = [...new Set(["Codigo", ...Object.keys(guess), "Revision"])];
  $("descInfo").innerHTML = keys.map((k) => [labels.get(k) || k, f[k] || guess[k] || (k === "Revision" ? it.revision : "")])
    .filter(([, v]) => v).map(([k, v]) => `<div><dt>${esc(k)}</dt><dd>${esc(v)}</dd></div>`).join("");
  $("descText").value = it.description || "";
  $("descMsg").textContent = "";
  dlg.showModal();
  $("descText").focus();
}

async function submitDescription(e) {
  e.preventDefault();
  const dlg = $("descDlg"), it = state.items.find((i) => i.id === dlg.dataset.id);
  if (!it) return dlg.close();
  const text = $("descText").value;
  if (text.trim() === (it.description || "").trim()) return dlg.close();
  const msg = $("descMsg"), btn = $("descSave");
  msg.textContent = "Guardando…"; btn.disabled = true;
  try {
    await saveDescription(it, text);
    track(ACCIONES.MODIFICAR, it);
    dlg.close();
    toast("Descripción guardada");
    await refreshAfterChange();
  } catch (err) { msg.textContent = "✗ " + err.message; }
  finally { btn.disabled = false; }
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
  if (!can().rename) return;
  const it = state.items.find((i) => i.id === state.previewId);
  let name, parsed = null;
  if (state.project) {
    const res = await askIso(it.name, await isoCheck(it.name, { selfId: it.id }), { mode: "rename", selfId: it.id });
    if (res.action !== "ok") return;
    name = res.name; parsed = res.parsed;
  } else name = prompt("Nuevo nombre:", it.name)?.trim();
  if (!name || name === it.name) return;
  try {
    await state.lib.rename(it.id, name);
    if (parsed) await writeCodeFields(it.id, parsed);
    $("previewTitle").textContent = name;
    await refreshAfterChange();
  } catch (err) { alert("No se pudo renombrar: " + err.message); }
}

async function deleteItem() {
  const it = state.items.find((i) => i.id === state.previewId);
  const mode = can().delete;
  if (!mode || pendingFor(it.id)) return;
  if (mode === "request") return requestDeletion(it);
  if (!confirm(`¿Eliminar "${it.name}"?\nIrá a la papelera de reciclaje del sitio de SharePoint, desde donde se puede restaurar.`)) return;
  try {
    await state.lib.remove(it.id);
    $("preview").close();
    load();
  } catch (err) { alert("No se pudo eliminar: " + err.message); }
}

// Ingeniero: el borrado queda pendiente hasta que el jefe de proyecto lo apruebe.
async function requestDeletion(it) {
  const motivo = prompt(`Solicitar el borrado de "${it.name}".\nEl jefe de proyecto debe aprobarlo; mientras tanto el archivo sigue disponible.\n\nMotivo:`);
  if (motivo === null) return;
  try {
    const ruta = [rootLabel(), ...state.path.map((p) => p.name)].join(" / ");
    await state.roles.createRequest({
      nombre: it.name, proyecto: state.project?.codigo || "", driveId: state.lib.drive?.id || "demo",
      itemId: it.id, ruta, webUrl: it.webUrl && it.webUrl !== "#" ? it.webUrl : "", motivo: motivo.trim(),
    }, state.me);
    await loadRequests();
    renderRows(); applyItemActions(it);
    toast("Solicitud enviada al jefe de proyecto.");
  } catch (err) { alert("No se pudo enviar la solicitud: " + err.message); }
}

// Botones Renombrar / Eliminar del panel de propiedades según el rol.
function applyItemActions(it) {
  const perm = can(), pend = pendingFor(it.id), del = $("propsDelete");
  $("propsRename").hidden = !perm.rename;
  del.hidden = !perm.delete;
  del.disabled = !!pend;
  del.innerHTML = pend ? `${ic("clock")} Borrado solicitado` : perm.delete === "request" ? `${ic("trash")} Solicitar borrado` : `${ic("trash")} Eliminar`;
  del.title = pend ? `Pendiente de aprobación (lo pidió ${pend.solicitanteNombre})` : "";
}

let toastTimer;
function toast(msg) {
  let t = document.querySelector(".toast");
  if (!t) { t = document.createElement("div"); t.className = "toast"; t.setAttribute("role", "status"); document.body.appendChild(t); }
  const host = document.querySelector("dialog[open]") || document.body;
  if (t.parentNode !== host) host.appendChild(t);
  t.textContent = msg; t.classList.add("show");
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove("show"), 3500);
}

// ---------- roles y permisos ----------
// Muestra u oculta los botones según lo que puede hacer el usuario en el proyecto activo.
function applyPermissions() {
  const perm = can(), all = permissions(state.me, null);
  $("btnAdd").hidden = !perm.upload && !perm.createFolder;
  // Auditoría ISO 9001 (carpetas estándar, revisión de códigos y permisos): sólo administradores.
  $("btnIso").hidden = !state.project || !all.auditIso;
  $("btnProjects").hidden = !all.addProjects;
  $("btnUsers").hidden = !all.manageUsers;
  $("btnRequests").hidden = !all.approveDeletes;
  $("btnShared").hidden = !all.seeShared;
  $("dropZone").classList.toggle("no-drop", !perm.upload);
  const rb = $("userRole");
  rb.hidden = !state.me;
  if (state.me) {
    rb.textContent = state.me.provisional ? "Administrador (inicial)" : state.me.role;
    rb.dataset.role = state.me.role;
    rb.title = ROLE_INFO[state.me.role] || "";
  }
}

// Encabezado de la página: mismo tamaño de título que el portal (/plataforma/).
function renderPageHead() {
  const p = state.project;
  $("pageEyebrow").textContent = p ? `Gestión documental · ${p.codigo}` : "Gestión documental";
  $("pageTitle").textContent = p ? (p.nombre || p.codigo) : (state.libName || "Toda la biblioteca");
}

function noProjects() {
  $("pageEyebrow").textContent = "Gestión documental";
  $("pageTitle").textContent = "Sin proyectos asignados";
  state.tree.reset("Sin proyectos");
  state.items = []; renderBreadcrumb(); renderRows();
  $("siteName").textContent = "Sin proyectos asignados";
  $("empty").hidden = true;
  banner(`Tu usuario (${state.me.email}) tiene el rol ${state.me.role} y todavía no tiene proyectos asignados. Pídele al administrador de la plataforma que te asigne uno.`, true);
}

async function loadRequests() {
  state.requests = await state.roles.loadRequests();
  const mine = state.requests.filter((r) => canResolveRequest(state.me, r));
  const c = $("reqCount");
  c.hidden = !mine.length; c.textContent = mine.length;
  if ($("requestsDlg").open) renderRequests();
}

// ---------- solicitudes de borrado (jefe de proyecto y administrador) ----------
function openRequests() {
  $("requestsDlg").showModal();
  renderRequests();
  loadRequests();
}

function renderRequests() {
  const note = $("reqNote"), reg = state.roles;
  note.hidden = reg.requestsReady;
  if (!reg.requestsReady) note.textContent = reg.requests.status === "missing"
    ? `Falta la lista "${reg.requests.name}". Un administrador puede crearla desde «Usuarios».`
    : "No se pudieron leer las solicitudes: " + (reg.requests.error || "error desconocido");
  const projName = (c) => { const p = state.allProjects.find((x) => sameCode(x.codigo, c)); return p ? projLabel(p) : c || "—"; };
  const row = (r, actions) => `<li>
      <div class="pinfo"><b>${esc(r.nombre)}</b> <span class="code">${esc(projName(r.proyecto))}</span>
        <div class="muted">${esc(r.solicitanteNombre)} · ${fmtDate(r.creado)}${r.motivo ? ` · “${esc(r.motivo)}”` : ""}</div>
        ${r.ruta ? `<div class="muted purl">${esc(r.ruta)}</div>` : ""}
        ${r.estado !== REQUEST.PENDING ? `<div class="muted"><span class="badge ${r.estado === REQUEST.APPROVED ? "ok" : "draft"}">${esc(r.estado)}</span> ${esc(r.resueltoPor)} · ${fmtDate(r.fechaResolucion)}${r.comentario ? ` · “${esc(r.comentario)}”` : ""}</div>` : ""}</div>
      ${actions}
    </li>`;
  const pending = state.requests.filter((r) => r.estado === REQUEST.PENDING && canResolveRequest(state.me, r));
  $("reqPending").innerHTML = pending.length ? pending.map((r) => row(r, `<div class="pact">
      ${r.webUrl ? `<a class="icon-btn" href="${esc(r.webUrl)}" target="_blank" rel="noopener" title="Abrir en SharePoint" aria-label="Abrir en SharePoint">${ic("external")}</a>` : ""}
      <button class="btn primary" data-approve="${esc(r.id)}" type="button">Aprobar y borrar</button>
      <button class="btn ghost" data-reject="${esc(r.id)}" type="button">Rechazar</button></div>`)).join("")
    : '<li class="muted">No hay solicitudes pendientes en tus proyectos.</li>';
  const done = state.requests.filter((r) => r.estado !== REQUEST.PENDING && (permissions(state.me, null).manageUsers || state.me.projects.some((c) => sameCode(c, r.proyecto)))).slice(0, 30);
  $("reqDone").innerHTML = done.length ? done.map((r) => row(r, "")).join("") : '<li class="muted">Nada todavía.</li>';
}

async function requestsClick(e) {
  const a = e.target.closest("[data-approve]"), r = e.target.closest("[data-reject]");
  if (!a && !r) return;
  const req = state.requests.find((x) => x.id === (a || r).dataset[a ? "approve" : "reject"]);
  let comentario = "";
  if (a && !confirm(`¿Aprobar y borrar "${req.nombre}"?\nIrá a la papelera de reciclaje del sitio, desde donde se puede restaurar.`)) return;
  if (r) { comentario = prompt(`Rechazar el borrado de "${req.nombre}". Comentario para ${req.solicitanteNombre}:`); if (comentario === null) return; }
  (a || r).disabled = true;
  try {
    await state.roles.resolveRequest(req, !!a, state.me, comentario, deleteDriveItem);
    await loadRequests();
    if (a) { toast(`"${req.nombre}" borrado.`); load(); } else { toast("Solicitud rechazada."); renderRows(); }
  } catch (err) { (a || r).disabled = false; alert("No se pudo resolver la solicitud: " + err.message); }
}

// ---------- compartir con clientes (jefe del proyecto y administrador) ----------
const dayFmt = new Intl.DateTimeFormat("es-CL", { day: "numeric", month: "long", year: "numeric", hour: "2-digit", minute: "2-digit" });
const venceTxt = (iso) => dayFmt.format(new Date(iso));
const sharedMine = () => state.shared.filter((r) => permissions(state.me, null).manageUsers || state.me.projects.some((c) => sameCode(c, r.proyecto)));

function openShare(it) {
  if (!can().shareClient) return;
  const mal = !navigator.onLine ? "Hace falta conexión para compartir." : motivoBloqueo(it, state.query ? it.parentPath : relFolder(), iso);
  if (mal) return alert(`No se puede compartir "${it.name}".\n${mal}`);
  const cfg = compartidosConfig();
  state.shareItem = it;
  $("shareForm").hidden = false; $("shareDone").hidden = true; $("shareMsg").hidden = true;
  $("shareFile").textContent = it.name;
  $("shareMails").value = "";
  $("shareDays").innerHTML = cfg.dias.map((d) => `<option value="${d}"${d === cfg.diasPorDefecto ? " selected" : ""}>${d % 7 ? `${d} días` : d === 7 ? "1 semana" : `${d / 7} semanas`}${d === 21 ? " (máximo)" : ""}</option>`).join("");
  const sinAprobar = [CONFIG.workflow.draft, CONFIG.workflow.review].includes(it.status);
  $("shareWarn").hidden = !sinAprobar;
  $("shareWarn").textContent = sinAprobar ? `Este documento está "${it.status}", todavía no aprobado.` : "";
  $("shareDlg").showModal();
  $("shareMails").focus();
}

async function submitShare(e) {
  e.preventDefault();
  const it = state.shareItem, go = $("shareGo"), msg = $("shareMsg");
  if (go.disabled || !it) return;
  msg.hidden = true; go.disabled = true; go.textContent = "Compartiendo…";
  try {
    const { fila, enlace } = await state.shares.compartir({ driveId: driveId(), itemId: it.id, nombre: it.name, proyecto: state.project.codigo },
      $("shareMails").value, Number($("shareDays").value), state.me);
    state.shared = [fila, ...state.shared];
    showShareLink(fila, enlace);
  } catch (err) { msg.textContent = err.message; msg.hidden = false; }
  finally { go.disabled = false; go.textContent = "Compartir"; }
}

function showShareLink(fila, enlace) {
  $("shareForm").hidden = true; $("shareDone").hidden = false;
  $("shareDoneText").innerHTML = `<b>${esc(fila.nombre)}</b> queda disponible hasta el ${esc(venceTxt(fila.vence))} para ${esc(fila.correos.join(", "))}. Envía este enlace: a otra persona no le abre.`;
  $("shareUrl").value = enlace;
  const m = textoCorreo({ ...fila, enlace }, venceTxt);
  $("shareMail").href = `mailto:${fila.correos.map((c) => encodeURIComponent(c).replace("%40", "@")).join(",")}?subject=${encodeURIComponent(m.asunto)}&body=${encodeURIComponent(m.cuerpo)}`;
  if (!$("shareDlg").open) $("shareDlg").showModal();
}

async function loadShared() {
  state.shared = await state.shares.filas();
  if (permissions(state.me, null).seeShared && await state.shares.limpiarVencidos(sharedMine(), state.me)) state.shared = await state.shares.filas();
  if ($("sharedDlg").open) renderShared();
}

// Copias al día: si el original cambió (aquí, en Word o en SharePoint), la copia del cliente recibe la última versión.
// Quien no tiene acceso al sitio de las copias no las toca: las actualiza el próximo que sí lo tenga.
async function syncShared(itemId = null) {
  if (!state.shares || !navigator.onLine) return;
  try {
    if (!itemId || !state.shared.length) await loadShared();
    for (const r of sharedMine().filter((x) => compartidoVigente(x) && (!itemId || x.itemId === itemId))) {
      try { if (await state.shares.actualizar(r)) toast(`Copia del cliente actualizada: ${r.nombre}`); }
      catch (e) { r.atrasado = e.message; console.warn("No se pudo actualizar la copia compartida", e); }
    }
    if ($("sharedDlg").open) renderShared();
  } catch (e) { console.warn("No se pudieron revisar los documentos compartidos", e); }
}

async function openShared() {
  $("sharedDlg").showModal();
  $("sharedNote").hidden = true;
  renderShared();
  try { await loadShared(); }
  catch (e) { $("sharedNote").textContent = "No se pudo leer el registro: " + e.message; $("sharedNote").hidden = false; return; }
  if (state.shares.lista.status === "missing") {
    $("sharedNote").textContent = `Falta la lista "${state.shares.lista.name}". Un administrador puede crearla en Gestión de usuarios.`;
    $("sharedNote").hidden = false;
  } else syncShared();
}

function renderShared() {
  const row = (r, vivo) => `<li><div class="pinfo"><b>${esc(r.nombre)}</b> <span class="code">${esc(r.proyecto)}</span>
      <div>${esc(r.correos.join(", "))}</div>
      <div class="muted">${vivo ? `Hasta el ${esc(venceTxt(r.vence))}` : `${esc(r.estado)}${r.termino ? ` el ${esc(venceTxt(r.termino))}` : ""}${r.terminadoPor ? ` por ${esc(r.terminadoPor)}` : ""}`} · Compartido por ${esc(r.porNombre)}</div>
      ${vivo && r.atrasado ? `<div class="muted">No se pudo comprobar la última versión: ${esc(r.atrasado)}</div>` : ""}</div>
      ${vivo ? `<div class="pact">${r.estado === ESTADO.ACTIVO ? `<button class="btn ghost" data-link="${esc(r.id)}" type="button">Ver enlace</button>` : ""}
        <button class="btn ghost danger" data-unshare="${esc(r.id)}" type="button">Dejar de compartir</button></div>` : ""}</li>`;
  // «Preparando» = quedó a medias (se cerró la página): también se puede retirar.
  const abierto = (r) => compartidoVigente(r) || (r.estado === ESTADO.PREPARANDO && Date.parse(r.vence) > Date.now());
  const mine = sharedMine(), act = mine.filter(abierto), fin = mine.filter((r) => !abierto(r)).slice(0, 50);
  $("sharedActive").innerHTML = act.length ? act.map((r) => row(r, true)).join("") : '<li class="muted">Ningún documento compartido. Para compartir uno, abre su menú ⋮ y elige «Compartir con cliente».</li>';
  $("sharedDone").innerHTML = fin.length ? fin.map((r) => row(r, false)).join("") : '<li class="muted">Nada todavía.</li>';
}

async function sharedClick(e) {
  const b = e.target.closest("[data-link], [data-unshare]");
  if (!b) return;
  const r = state.shared.find((x) => x.id === (b.dataset.link || b.dataset.unshare));
  if (!r) return;
  if (b.dataset.unshare && !confirm(`¿Dejar de compartir "${r.nombre}"?\n${r.correos.join(", ")} ya no podrá abrirlo. El documento del proyecto no cambia.`)) return;
  b.disabled = true;
  try {
    if (b.dataset.link) { showShareLink(r, await state.shares.enlace(r)); return; }
    await state.shares.retirar(r, state.me);
    await loadShared();
    toast("Ya no está compartido.");
  } catch (err) { alert((b.dataset.link ? "No se pudo obtener el enlace: " : "No se pudo dejar de compartir: ") + err.message); }
  finally { b.disabled = false; }
}

// Borra un archivo por sus ids de Graph (puede ser de otro proyecto o biblioteca).
function deleteDriveItem(driveId, itemId) {
  if (DEMO) return state.lib.remove(itemId);
  return state.regLib.api(`/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`, { method: "DELETE" });
}

// ---------- usuarios (administrador) ----------
function openUsers() {
  $("usersDlg").showModal();
  $("rolesHelp").innerHTML = ROLE_LIST.map((r) => `<li><b>${esc(r)}</b>: ${esc(ROLE_INFO[r])}</li>`).join("");
  $("userForm").elements.rol.innerHTML = ROLE_LIST.map((r) => `<option>${esc(r)}</option>`).join("");
  renderUsers(); resetUserForm();
}

function renderUsers() {
  const reg = state.roles, note = $("usersNote");
  const missing = [reg.users, reg.requests].filter((l) => l.status === "missing").map((l) => `<b>${esc(l.name)}</b>`);
  let html = "";
  if (missing.length) {
    html += `Falta crear ${missing.join(" y ")} en ${esc(reg.location)}.
      <button id="usersCreateLists" class="btn primary" type="button">Crear listas</button>
      <div class="muted">Hace falta ser propietario del sitio.</div>`;
  } else if (reg.users.status === "error") {
    html += "No se pudo leer la lista de usuarios: " + esc(reg.users.error || "error desconocido");
  }
  if (state.me.provisional) {
    html += `<div>Todavía no hay administradores registrados, por eso entras como administrador provisional.
      ${reg.ready ? `<button id="usersSelfAdmin" class="btn primary" type="button">Registrarme como administrador</button>` : "Crea las listas y regístrate."}</div>`;
  }
  note.hidden = !html; note.innerHTML = html;
  $("userForm").querySelectorAll("input,select,button").forEach((el) => { el.disabled = !reg.ready; });
  const projName = (c) => { const p = state.allProjects.find((x) => sameCode(x.codigo, c)); return p ? p.nombre : c; };
  $("userRows").innerHTML = state.users.length ? [...state.users].sort((a, b) => ROLE_LIST.indexOf(b.rol) - ROLE_LIST.indexOf(a.rol) || a.nombre.localeCompare(b.nombre, "es")).map((u) => `<li>
      <div class="pinfo"><b>${esc(u.nombre)}</b> <span class="role-badge" data-role="${esc(u.rol)}">${esc(u.rol)}</span>
        <div class="muted purl">${esc(u.correo)}</div>
        <div class="muted">${u.rol === ROLES.ADMIN ? "Todos los proyectos" : u.proyectos.length ? esc(u.proyectos.map(projName).join(", ")) : "Sin proyectos asignados"}</div></div>
      <div class="pact">
        <button class="icon-btn" data-uedit="${esc(u.id)}" type="button">${ic("pencil")} Editar</button>
        <button class="icon-btn" data-udel="${esc(u.id)}" type="button">Quitar</button></div>
    </li>`).join("") : '<li class="muted">Todavía no hay usuarios registrados. Quien no está en la lista entra como Visita sin proyectos.</li>';
}

function renderUserProjects(selected = []) {
  const rol = $("userForm").elements.rol.value;
  $("userProjects").hidden = rol === ROLES.ADMIN;
  $("userProjects").querySelector("legend").textContent = rol === ROLES.JEFE ? "Proyectos que lleva" : "Proyectos asignados";
  $("userProjectsList").innerHTML = state.allProjects.length ? state.allProjects.map((p) => `<label class="check">
      <input type="checkbox" name="proyectos" value="${esc(p.codigo)}"${selected.some((c) => sameCode(c, p.codigo)) ? " checked" : ""}> ${esc(projLabel(p))}</label>`).join("")
    : '<span class="muted">No hay proyectos. Créalos con «Proyectos».</span>';
}

function resetUserForm(u = null) {
  const f = $("userForm");
  f.reset();
  f.elements.id.value = u?.id || "";
  if (u) { f.elements.nombre.value = u.nombre; f.elements.correo.value = u.correo; f.elements.rol.value = u.rol; }
  else f.elements.rol.value = ROLES.INGENIERO;
  renderUserProjects(u?.proyectos || []);
  $("userFormTitle").textContent = u ? `Editar ${u.nombre}` : "Agregar usuario";
  $("userCancel").hidden = !u;
  $("userMsg").textContent = ""; $("userMsg").className = "muted";
}

async function saveUserForm(e) {
  e.preventDefault();
  const f = e.target, msg = $("userMsg");
  const data = { id: f.elements.id.value || undefined, nombre: f.elements.nombre.value, correo: f.elements.correo.value, rol: f.elements.rol.value,
    proyectos: [...f.querySelectorAll("input[name=proyectos]:checked")].map((i) => i.value) };
  msg.className = "muted"; msg.textContent = "Guardando…";
  try {
    const saved = await state.roles.saveUser(data, state.users);
    await refreshMe();
    renderUsers(); resetUserForm();
    $("userMsg").textContent = `✓ Guardado: ${saved.nombre} (${saved.rol})`;
    syncProjectGroups();
  } catch (err) { msg.className = "err"; msg.textContent = "✗ " + err.message; }
}

async function usersDlgClick(e) {
  const t = e.target;
  if (t.id === "usersCreateLists") {
    t.disabled = true; t.textContent = "Creando…";
    try { await state.roles.createLists(); await refreshMe(); renderUsers(); resetUserForm(); }
    catch (err) { $("usersNote").insertAdjacentHTML("beforeend", `<div class="err">✗ ${esc(err.message)}</div>`); t.disabled = false; t.textContent = "Crear listas"; }
    return;
  }
  if (t.id === "usersSelfAdmin") {
    t.disabled = true;
    try {
      await state.roles.saveUser({ nombre: state.me.name, correo: state.me.email, rol: ROLES.ADMIN }, state.users);
      await refreshMe(); renderUsers(); toast("Quedaste registrado como administrador.");
    } catch (err) { t.disabled = false; $("usersNote").insertAdjacentHTML("beforeend", `<div class="err">✗ ${esc(err.message)}</div>`); }
    return;
  }
  const edit = t.closest("[data-uedit]"), del = t.closest("[data-udel]");
  if (edit) resetUserForm(state.users.find((u) => u.id === edit.dataset.uedit));
  if (del) {
    const u = state.users.find((x) => x.id === del.dataset.udel);
    if (!confirm(`¿Quitar a ${u.nombre} (${u.correo}) de la plataforma?\nVolverá a entrar como Visita sin proyectos.`)) return;
    try { await state.roles.removeUser(u.id, state.users); await refreshMe(); renderUsers(); resetUserForm(); syncProjectGroups(); }
    catch (err) { $("userMsg").className = "err"; $("userMsg").textContent = "✗ " + err.message; }
  }
}

// Vuelve a leer usuarios y recalcula el rol propio (p. ej. si el admin se cambió a sí mismo).
async function refreshMe() {
  const acc = state.account;
  const { user, users } = await state.roles.whoAmI(acc);
  state.me = user; state.users = users;
  state.me = conProyectosCreados(state.me, state.allProjects);
  state.projects = visibleProjects(state.me, state.allProjects);
  if (state.project && !state.projects.some((p) => p.codigo === state.project.codigo)) {
    renderProjectSelect();
    return switchProject(state.projects[0]?.codigo || ALL);
  }
  renderProjectSelect(); applyPermissions(); renderRows();
  loadRequests().then(renderRows).catch(() => {});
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
        <button class="icon-btn" data-vid="${esc(v.id)}" data-current="${i === 0 ? 1 : ""}" title="Descargar esta versión" aria-label="Descargar esta versión">${ic("download")}</button>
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
    const flat = await withCommentsChoice(it, vid);
    if (flat === "cancel") return;
    if (flat) return await saveFile(flat);
    const blob = await state.lib.versionBlob(id, vid);
    const name = withVersion(it.name, vid);
    await saveFile(new File([blob], name, { type: blob.type || it.mimeType || "application/octet-stream" }));
  } catch (e) {
    $("versionsList").insertAdjacentHTML("afterbegin", `<li class="empty">No se pudo descargar v${esc(vid)}: ${esc(e.message)}</li>`);
  }
}

function startSearch() {
  // En todo el proyecto busca el texto (o, si no hay, el código de la búsqueda avanzada);
  // los filtros avanzados se aplican después sobre los resultados.
  const q = $("search").value.trim() || $("codeFilter").value.trim();
  if (q.length < 2) return false;
  state.query = q;
  load();
  return true;
}

function clearSearch() {
  state.query = ""; resetFilters();
  load();
}

// ---------- búsqueda (lupa): básica y avanzada ----------
const TYPE_RE = { pdf: /\.pdf$/i, word: /\.(docx?|rtf|odt)$/i, excel: /\.(xlsx?|xlsm|csv|ods)$/i,
  img: /\.(png|jpe?g|gif|webp|heic|heif|bmp|tiff?)$/i, cad: /\.(dwg|dxf|nwd|nwc|ifc|rvt)$/i };
function advFilters() {
  return { type: $("typeFilter").value, code: $("codeFilter").value.trim().toLowerCase(), by: $("byFilter").value.trim().toLowerCase(),
    from: $("fromFilter").value, to: $("toFilter").value };
}
function matchesAdv(it, a) {
  if (a.type === "folder" && !it.isFolder) return false;
  if (a.type && a.type !== "folder" && (it.isFolder || !TYPE_RE[a.type].test(it.name))) return false;
  if (a.code && !String(it.code || it.name).toLowerCase().includes(a.code)) return false;
  if (a.by && !String(it.modifiedBy || "").toLowerCase().includes(a.by)) return false;
  if (a.from || a.to) {
    if (!it.modified) return false;
    const d = new Date(it.modified), day = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
    if (a.from && day < a.from) return false;
    if (a.to && day > a.to) return false;
  }
  return true;
}
function resetFilters() {
  for (const id of ["search", "statusFilter", "typeFilter", "codeFilter", "byFilter", "fromFilter", "toFilter"]) $(id).value = "";
  renderFilterChip();
}
// Resumen de lo que está filtrando, junto a la lupa (con ✕ para quitarlo).
function filterSummary() {
  const a = advFilters(), st = $("statusFilter").value, txt = state.query ? "" : $("search").value.trim();
  const tipo = a.type ? $("typeFilter").selectedOptions[0].textContent : "";
  const f = (s) => s.split("-").reverse().join("-");
  return [txt && `“${txt}”`, st, tipo, a.code && `código ${$("codeFilter").value.trim()}`, a.by && `por ${$("byFilter").value.trim()}`,
    a.from && a.to ? `${f(a.from)} a ${f(a.to)}` : a.from ? `desde ${f(a.from)}` : a.to ? `hasta ${f(a.to)}` : ""].filter(Boolean);
}
function renderFilterChip() {
  const parts = filterSummary();
  $("filterChip").hidden = !parts.length;
  $("filterChipEdit").textContent = parts.join(" · ");
  $("searchDot").hidden = !parts.length && !state.query;
  $("btnSearchOpen").classList.toggle("on", !!(parts.length || state.query));
}
function updateSearchCount() {
  if (state.query || searchScope() === "all") { $("searchCount").textContent = ""; return; }
  const n = visibleItems().length;
  $("searchCount").textContent = `${n} de ${state.items.length}`;
}
const searchScope = () => $("searchForm").elements.scope.value;
function openSearch() {
  const dlg = $("searchDlg");
  $("scopeAllLbl").textContent = state.project ? "Todo el proyecto" : "Toda la biblioteca";
  $("searchForm").elements.scope.value = state.query ? "all" : "folder";
  if (state.query) $("search").value = state.query;
  if (advFilters().type || advFilters().code || advFilters().by || advFilters().from || advFilters().to || $("statusFilter").value) $("advSearch").open = true;
  dlg.showModal();
  placeMenu(dlg, PHONE() ? null : $("btnSearchOpen"), "left");
  updateSearchCount();
  $("search").focus();
}
function submitSearch(e) {
  e?.preventDefault();
  if (searchScope() === "all") {
    if (!startSearch()) { $("searchCount").textContent = "Escribe al menos 2 letras o un código."; $("search").focus(); return; }
  } else if (state.query) { state.query = ""; load(); }
  else renderRows();
  $("searchDlg").close();
  renderFilterChip();
}
function clearAllFilters() {
  const had = state.query;
  state.query = ""; resetFilters();
  if (had) load(); else renderRows();
  updateSearchCount();
}

// Ubica un diálogo como menú desplegable junto a su botón (en el celular queda con su estilo de hoja).
function placeMenu(dlg, anchor, align = "right") {
  dlg.classList.toggle("as-menu", !!anchor);
  dlg.style.left = dlg.style.top = "";
  if (!anchor) return;
  const r = anchor.getBoundingClientRect(), w = dlg.offsetWidth, h = dlg.offsetHeight, m = 8;
  const x = Math.min(align === "left" ? r.left : r.right - w, innerWidth - w - m);
  let y = r.bottom + 4; if (y + h > innerHeight - m) y = Math.max(m, r.top - h - 4);
  dlg.style.left = Math.max(m, x) + "px"; dlg.style.top = y + "px";
}

// ---------- botón único "Agregar" ----------
function openAddMenu() {
  const perm = can(), dlg = $("addMenu");
  $("addWhere").textContent = "En " + [rootLabel(), ...state.path.map((p) => p.name)].join(" / ");
  const sinSenal = !navigator.onLine;
  for (const b of dlg.querySelectorAll("[data-add]")) {
    b.closest("li").hidden = b.dataset.add === "folder" ? !perm.createFolder : !perm.upload || (b.dataset.add === "snip" && !recorteDisponible());
    // Sin señal sólo se puede crear carpetas, sacar o elegir fotos y escribir notas (quedan en el equipo).
    const offOk = ["folder", "photo", "camera", "snip", "nota"].includes(b.dataset.add);
    b.disabled = sinSenal && !offOk;
    b.closest("li").classList.toggle("needs-net", sinSenal && !offOk);
  }
  $("addOffline").hidden = !sinSenal;
  $("addSnipHint").textContent = appRecorta() ? "Marca la zona en cualquier pantalla"
    : enWindows() ? "Más rápido: Win + Shift + S y aquí Ctrl + V" : "Elige una ventana o pantalla y marca la zona";
  dlg.showModal();
  placeMenu(dlg, PHONE() ? null : $("btnAdd"));
}
async function addAction(act) {
  $("addMenu").close();
  if (state.query) { toast("Cierra la búsqueda para agregar en una carpeta."); return; }
  if (act === "folder") return newFolder();
  if (act === "upload") return $("fileInput").click();
  if (act === "photo") return $("photoInput").click();
  if (act === "camera") return takePhoto();
  if (act === "snip") return takeSnip();
  if (act === "word") return uploadFiles([blankDocx()], { open: true });
  if (act === "nota") return openNote(null);
  if (act === "excel") {
    const name = prompt("Nombre del Excel nuevo:", "Libro nuevo");
    if (!name?.trim()) return;
    return uploadFiles([blankXlsx(/\.xlsx$/i.test(name.trim()) ? name.trim() : name.trim() + ".xlsx")], { open: true });
  }
}

// Recorte de pantalla (computador). Queda como PNG en la carpeta actual: RECORTE_fecha_hora_PERSONA_PROYECTO.png.
// Como las fotos, no pasa por la revisión ISO.
//  - App de Windows: se marca la zona directo sobre cualquier pantalla y se guarda al soltar.
//  - Navegador: obliga a elegir qué compartir y luego se marca la zona. Para saltarse eso, Win+Shift+S y Ctrl+V.
function snipFileName(fecha) {
  const p = state.project;
  return snipName(fecha, initialsOf(state.me?.name, state.me?.email), p ? p.iniciales || projectSegmentValue(iso, p.codigo) || p.codigo : "");
}
const saveSnip = (blob, fecha) =>
  uploadFiles([new File([blob], snipFileName(fecha), { type: "image/png", lastModified: fecha.getTime() })], { skipIso: true, photo: true });
async function cropAndSave(captura, opts = {}) {
  const fecha = new Date();
  const zona = await elegirZona(captura, { ...opts, donde: `${snipFileName(fecha)} · en ${[rootLabel(), ...state.path.map((x) => x.name)].join(" / ")}` });
  if (!zona || zona === "repetir") return zona;
  const blob = await new Promise((r) => zona.toBlob(r, "image/png"));
  if (!blob) throw new Error("no se pudo crear la imagen");
  await saveSnip(blob, fecha);
}
async function takeSnip() {
  if (appSinRecorte()) { banner("Para sacar recortes, actualiza la app de Windows: descárgala de nuevo en documentos.abscontrol.cl/descargar-app y ábrela otra vez.", true); return; }
  try {
    if (appRecorta()) {
      await new Promise((r) => setTimeout(r, 200)); // que el menú Agregar no salga en la imagen
      const png = await window.AbsoluteEscritorio.recortar();
      if (png) await saveSnip(new Blob([png], { type: "image/png" }), new Date());
      return;
    }
    let r;
    do {
      const captura = await capturarPantalla();
      if (!captura) return;
      r = await cropAndSave(captura);
    } while (r === "repetir");
  } catch (e) { banner("No se pudo sacar el recorte: " + e.message, true); }
}
// Ctrl+V sobre la carpeta con una imagen copiada (Win+Shift+S): se confirma y se guarda como recorte.
async function pasteSnip(e) {
  if (state.query || document.querySelector("dialog[open]") || e.target.closest?.("input, textarea, select, [contenteditable]")) return;
  const f = archivoPegado(e);
  if (!f) return;
  e.preventDefault();
  if (!can().upload) { banner("Tu rol no permite subir archivos en este proyecto.", true); return; }
  try { await cropAndSave(await imagenPegada(f), { pegada: true }); }
  catch (err) { banner("No se pudo guardar la imagen pegada: " + err.message, true); }
}

// Sacar foto: en celular y tablet abre la cámara del sistema; en el computador, la cámara web en la página.
function takePhoto() {
  if (TOUCH() || !navigator.mediaDevices?.getUserMedia) return $("cameraInput").click();
  openWebcam();
}
let camStream = null;
async function openWebcam() {
  const dlg = $("camDlg"), v = $("camVideo");
  $("camMsg").textContent = "Conectando con la cámara…"; $("camShot").disabled = true;
  dlg.showModal();
  try {
    camStream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment", width: { ideal: 1920 } }, audio: false });
    v.srcObject = camStream; await v.play();
    $("camMsg").textContent = ""; $("camShot").disabled = false;
  } catch (e) {
    $("camMsg").textContent = "No se pudo usar la cámara (" + (e.name === "NotAllowedError" ? "permiso denegado" : e.message) + "). Elige una foto del equipo.";
    dlg.close();
    $("cameraInput").click();
  }
}
function closeWebcam() {
  camStream?.getTracks().forEach((t) => t.stop()); camStream = null;
  $("camVideo").srcObject = null;
}
async function webcamShot() {
  const v = $("camVideo"), cv = document.createElement("canvas");
  cv.width = v.videoWidth; cv.height = v.videoHeight;
  cv.getContext("2d").drawImage(v, 0, 0);
  const blob = await new Promise((r) => cv.toBlob(r, "image/jpeg", 0.95));
  $("camDlg").close();
  await uploadPhotos([new File([blob], "camara.jpg", { type: "image/jpeg" })], true);
}
// Fotos: las sacadas llevan marca de agua y nombre FOTO_fecha_hora_INICIALES.jpg; las subidas van tal cual.
// No pasan por la revisión del código ISO (son registros de obra, no documentos controlados).
async function uploadPhotos(files, taken) {
  if (!files.length) return;
  if (!taken) return uploadFiles(files, { skipIso: true, photo: true });
  const ini = initialsOf(state.me?.name, state.me?.email), out = [];
  for (const f of files) {
    const fecha = new Date(Date.now() + out.length * 1000); // varias a la vez: nombres distintos
    try { out.push(await stampPhoto(f, { fecha, iniciales: ini, proyecto: state.project?.codigo || "" })); }
    catch (e) { banner(`No se pudo procesar la foto ${f.name}: ${e.message}`, true); }
  }
  return uploadFiles(out, { skipIso: true, photo: true });
}

// opts.skipIso: no revisa el código ISO (fotos). opts.open: deja un enlace para abrir el archivo en Office.
async function uploadFiles(files, opts = {}) {
  if (!files.length) return;
  if (!can().upload) { banner("Tu rol no permite subir archivos en este proyecto.", true); return; }
  const folder = currentFolderId();
  // Sin señal: las fotos quedan en el equipo y se suben solas al volver la conexión.
  if (!navigator.onLine || cola.esLocal(folder)) {
    if (!opts.photo) { banner("Sin conexión: subir documentos necesita señal. Sin señal puedes agregar carpetas y fotos.", true); return; }
    for (const f of files) await enqueue("archivo", f.name, f);
    return;
  }
  // PDF y Word: pantalla de carga con casillas que arma el nombre con el código.
  const assisted = files.filter((f) => (iso.codigo.asistente || []).includes(splitExt(f.name).ext));
  if (assisted.length) {
    files = files.filter((f) => !assisted.includes(f));
    const picked = await openUploadWizard({
      cfg: iso, files: assisted, projectCode: state.project?.codigo,
      folderLabel: [state.project ? projLabel(state.project) : "Biblioteca", ...state.path.map((p) => p.name)].join(" / "),
      defaults: { proyecto: projectSegmentValue(iso, state.project?.codigo), disciplina: folderRules(iso, relFolder()).disciplina },
      lookup: (prefix) => sameCodeFiles(prefix),
    });
    if (picked) await uploadAssisted(folder, picked, opts);
  }
  if (!files.length) return;
  const box = $("uploads"), list = $("uploadList");
  box.hidden = false;
  for (const file of files) {
    // Nombre repetido en esta carpeta: preguntar si es una versión nueva o una copia aparte.
    const same = !state.query && state.items.find((i) => !i.isFolder && i.name.toLowerCase() === file.name.toLowerCase());
    if (same) {
      const choice = await askDuplicate(file, same);
      if (choice === "skip") continue;
      if (choice === "version") { await doNewVersion(same, file); continue; }
    }
    // ISO 9001: el nombre debe empezar con un código válido, del proyecto y no repetido.
    let upFile = file, parsed = null;
    if (state.project && !opts.skipIso) {
      const r = await isoCheck(file.name, { selfId: same?.id });
      parsed = r.parsed;
      if (r.issues.length) {
        const res = await askIso(file.name, r, { selfId: same?.id });
        if (res.action === "skip") continue;
        if (res.action === "version") { await doNewVersion(res.target, file); continue; }
        parsed = res.parsed;
        if (res.name !== file.name) upFile = new File([file], res.name, { type: file.type, lastModified: file.lastModified });
      }
    }
    const li = document.createElement("li");
    li.innerHTML = `${esc(upFile.name)} <span class="muted">${fmtSize(file.size)}</span><div class="bar"><span></span></div>`;
    list.prepend(li);
    const bar = li.querySelector(".bar span");
    try {
      const up = await state.lib.upload(folder, upFile, (p) => { bar.style.width = `${Math.round(p * 100)}%`; });
      li.querySelector(".muted").textContent = "✓ subido";
      track(ACCIONES.SUBIR, { id: up?.id, name: upFile.name });
      if (opts.open) officeLink(li, up);
      if (parsed && up?.id) await writeCodeFields(up.id, parsed);
    } catch (e) {
      // Se cortó la señal a mitad de camino: la foto queda en el equipo y se sube después.
      if (e.offline && opts.photo) { li.remove(); await enqueue("archivo", upFile.name, upFile); continue; }
      li.classList.add("err");
      li.querySelector(".muted").textContent = "✗ " + e.message;
    }
  }
  if (folder === currentFolderId()) load();
}

// Sube lo que devolvió la pantalla de carga: con el nombre del código y las columnas completas.
async function uploadAssisted(folder, picked, opts = {}) {
  const box = $("uploads"), list = $("uploadList");
  box.hidden = false;
  for (const p of picked) {
    if (p.version) { await doNewVersion(p.version, p.file, true); continue; }
    const upFile = new File([p.file], p.name, { type: p.file.type, lastModified: p.file.lastModified });
    const li = document.createElement("li");
    li.innerHTML = `${esc(p.name)} <span class="muted">${fmtSize(p.file.size)}</span><div class="bar"><span></span></div>`;
    list.prepend(li);
    const bar = li.querySelector(".bar span");
    try {
      const up = await state.lib.upload(folder, upFile, (x) => { bar.style.width = `${Math.round(x * 100)}%`; });
      li.querySelector(".muted").textContent = "✓ subido";
      track(ACCIONES.SUBIR, { id: up?.id, name: upFile.name });
      if (opts.open) officeLink(li, up);
      if (up?.id) await writeCodeFields(up.id, p.parsed, { Title: p.original, Revision: p.revision });
    } catch (e) {
      li.classList.add("err");
      li.querySelector(".muted").textContent = "✗ " + e.message;
    }
  }
  if (folder === currentFolderId()) load();
}

// Archivo de Office recién creado: enlace para abrirlo en Word o Excel para la web.
function officeLink(li, up) {
  const app = /\.xlsx$/i.test(up?.name || "") ? "Excel" : "Word";
  toast(`${app} creado: ${up?.name || ""}`);
  if (!up?.webUrl || up.webUrl === "#") return;
  li.insertAdjacentHTML("beforeend", ` <a class="btn ghost open-office" href="${esc(up.webUrl)}" target="_blank" rel="noopener">Abrir en ${app} ${ic("external")}</a>`);
}

// ---------- nueva versión ----------
// Sube un archivo encima del existente (mismo driveItem): SharePoint guarda la versión
// anterior en el historial y crea la siguiente (v1.0 -> v2.0), con el mismo nombre y columnas.
function pickNewVersion(id) {
  if (!can().upload) { banner("Tu rol no permite subir archivos en este proyecto.", true); return; }
  const it = state.items.find((i) => i.id === id);
  if (!it) return;
  if (it.status === CONFIG.workflow.review) {
    banner(`"${it.name}" está en revisión. Espera a que se apruebe o se rechace antes de subir una versión nueva.`, true);
    return;
  }
  state.versionTarget = id;
  const inp = $("versionInput");
  inp.value = "";
  inp.click();
}

const extOf = (n) => (String(n).match(/\.([^./]+)$/)?.[1] || "").toLowerCase();

async function uploadNewVersion(file) {
  const it = state.items.find((i) => i.id === state.versionTarget);
  state.versionTarget = null;
  if (!it || !file) return;
  return doNewVersion(it, file, true);
}

// Al subir un archivo con el mismo nombre que uno de la carpeta. Devuelve "version" | "copy" | "skip".
function askDuplicate(file, it) {
  const dlg = $("dupDlg");
  const inReview = it.status === CONFIG.workflow.review;
  const approved = it.status && it.status !== CONFIG.workflow.draft && !inReview;
  $("dupText").innerHTML = `Ya existe <b>${esc(it.name)}</b>${it.version ? ` (v${esc(it.version)})` : ""} en esta carpeta.`;
  $("dupNote").textContent = inReview
    ? `Está "${it.status}": no se puede subir una versión nueva hasta que se apruebe o se rechace.`
    : approved ? `Está "${it.status}": si lo subes como versión nueva, pasará a "${CONFIG.workflow.draft}" y habrá que enviarlo a revisión de nuevo.` : "";
  $("dupNote").hidden = !$("dupNote").textContent;
  $("dupVersion").disabled = inReview;
  const major = parseInt(it.version, 10);
  $("dupVersion").innerHTML = ic("upload") + (Number.isFinite(major) ? ` Nueva versión (v${major + 1}.0)` : " Nueva versión");
  return new Promise((resolve) => {
    const done = (v) => { dlg.close(); resolve(v); };
    $("dupVersion").onclick = () => done("version");
    $("dupCopy").onclick = () => done("copy");
    $("dupSkip").onclick = () => done("skip");
    dlg.oncancel = (e) => { e.preventDefault(); done("skip"); };
    dlg.showModal();
    if (!inReview) $("dupVersion").focus();
  });
}

async function doNewVersion(it, file, ask = false) {
  const approved = it.status && it.status !== CONFIG.workflow.draft;
  if (it.status === CONFIG.workflow.review) {
    banner(`"${it.name}" está en revisión. Espera a que se apruebe o se rechace antes de subir una versión nueva.`, true);
    return;
  }
  if (ask && !confirmNewVersion(it, file, approved)) return;
  return uploadVersionNow(it, file, approved);
}

function confirmNewVersion(it, file, approved) {
  const msgs = [`Subir "${file.name}" como nueva versión de "${it.name}"?`, "El archivo conserva su nombre y la versión actual queda en el historial."];
  if (extOf(file.name) !== extOf(it.name)) msgs.push(`Ojo: el archivo elegido es .${extOf(file.name) || "?"} y el original es .${extOf(it.name) || "?"}.`);
  if (approved) msgs.push(`Está "${it.status}": pasará a "${CONFIG.workflow.draft}" y habrá que enviarlo a revisión de nuevo.`);
  return confirm(msgs.join("\n\n"));
}

async function uploadVersionNow(it, file, approved) {
  const box = $("uploads"), list = $("uploadList");
  box.hidden = false;
  const li = document.createElement("li");
  li.innerHTML = `${esc(it.name)} <span class="muted">nueva versión · ${fmtSize(file.size)}</span><div class="bar"><span></span></div>`;
  list.prepend(li);
  const bar = li.querySelector(".bar span");
  try {
    const r = await state.lib.uploadVersion(it.id, file, (p) => { bar.style.width = `${Math.round(p * 100)}%`; });
    track(ACCIONES.MODIFICAR, it);
    syncShared(it.id);
    if (approved) {
      await state.lib.updateFields(it, { [CONFIG.columns.status]: CONFIG.workflow.draft });
      // Para que el historial del control documental quede completo (acción "Nueva revisión iniciada").
      state.lib.addHistory({ title: "Nueva revisión iniciada", docId: it.id, action: "new_revision", from: it.status,
        to: CONFIG.workflow.draft, revision: it.fields?.Revision ?? "", email: state.me?.email || "",
        comment: `Nueva versión subida desde el explorador: ${file.name}` })
        .catch((e) => console.warn("No se pudo registrar en el historial", e));
    }
    li.querySelector(".muted").textContent = "✓ nueva versión subida";
    await load();
    const now = state.items.find((i) => i.id === it.id);
    if (now?.version) li.querySelector(".muted").textContent = `✓ ahora v${now.version}`;
    if ($("preview").open && state.previewId === it.id) preview(it.id);
    return r;
  } catch (e) {
    li.classList.add("err");
    li.querySelector(".muted").textContent = "✗ " + e.message;
  }
}

async function newFolder() {
  if (!can().createFolder) return;
  const name = prompt("Nombre de la nueva carpeta:");
  if (!name?.trim()) return;
  const folder = currentFolderId();
  if (!navigator.onLine || cola.esLocal(folder)) {
    if (state.items.some((i) => i.isFolder && i.name.toLowerCase() === name.trim().toLowerCase())) {
      return toast(`Ya hay una carpeta "${name.trim()}" aquí.`);
    }
    return enqueue("carpeta", name.trim());
  }
  try { await state.lib.createFolder(folder, name.trim()); load(); }
  catch (e) {
    if (e.offline) return enqueue("carpeta", name.trim());
    banner("No se pudo crear la carpeta: " + e.message, true);
  }
}

// ---------- ISO 9001: código en el nombre, carpetas estándar y permisos reales ----------
const iso = isoConfig();
const relFolder = () => state.path.map((p) => p.name).join("/");
const isoLead = () => can().delete === "direct"; // jefe del proyecto o administrador

// Otros archivos del proyecto que podrían tener el mismo código: la carpeta actual + la búsqueda.
async function sameCodeFiles(code) {
  const here = state.items.map((i) => ({ ...i, parentPath: relFolder() }));
  if (!code) return here;
  let found = [];
  try { found = await state.lib.search(code); } catch (e) { console.warn("Búsqueda de código", e); }
  const ids = new Set(here.map((i) => i.id));
  return [...here, ...found.filter((f) => !ids.has(f.id))];
}

async function isoCheck(name, opts = {}) {
  const parsed = parseNameCode(iso, name);
  const others = await sameCodeFiles(parsed?.code);
  return checkFile(iso, name, { projectCode: state.project?.codigo, folderPath: relFolder(), others, selfId: opts.selfId });
}

// Diálogo de revisión del nombre. mode "upload" | "rename". Devuelve { action: "ok"|"skip"|"version", name, target }.
function askIso(name, first, { mode = "upload", selfId = null } = {}) {
  const dlg = $("isoDlg"), input = $("isoName");
  const rules = folderRules(iso, relFolder());
  // Una casilla por segmento del código (menos el correlativo, que se asigna solo).
  const p0 = first.parsed;
  const start = p0?.values || { proyecto: projectSegmentValue(iso, state.project?.codigo), disciplina: rules.disciplina };
  $("isoAssignFields").innerHTML = isoSegments(iso).filter((sg) => sg.tipo !== "fijo" && sg.tipo !== "numero")
    .map((sg) => segmentControl(sg, start[sg.clave] || "", { compact: false })).join("");
  $("isoTitle").textContent = mode === "rename" ? "Renombrar (ISO 9001)" : "Revisar el nombre (ISO 9001)";
  input.value = name;
  let current = first, seq = 0;
  const render = () => {
    const r = current;
    $("isoIssues").innerHTML = r.issues.length
      ? r.issues.map((i) => `<li class="${BLOCKING.has(i.kind) ? "bad" : "warn"}">${esc(i.msg)}</li>`).join("")
      : `<li class="good">El nombre cumple el código de documentos.</li>`;
    const dup = r.issues.find((i) => i.kind === "duplicado")?.ref;
    $("isoVersion").hidden = !(mode === "upload" && dup);
    if (dup) $("isoVersion").innerHTML = `${ic("upload")} Nueva versión de "${esc(dup.name)}"`;
    const ok = $("isoOk");
    ok.disabled = r.blocking;
    ok.textContent = mode === "rename" ? (r.issues.length ? "Renombrar igual" : "Renombrar") : (r.issues.length ? "Subir igual" : "Subir");
    $("isoHint").textContent = r.blocking ? "La configuración exige un código válido y no repetido para subir (modo bloquear)."
      : r.issues.length ? "Puedes corregir el nombre aquí, asignar un código o continuar igual." : "";
  };
  const recheck = async () => {
    const my = ++seq;
    const r = await isoCheck(input.value.trim(), { selfId });
    if (my === seq) { current = r; render(); }
  };
  let t;
  input.oninput = () => { clearTimeout(t); t = setTimeout(recheck, 350); };
  $("isoAssign").onclick = async () => {
    const parts = {};
    $("isoAssignFields").querySelectorAll("[data-k]").forEach((el) => { parts[el.dataset.k] = el.value.trim().toUpperCase(); });
    const prefix = codePrefix(iso, parts);
    if (prefix == null) { $("isoHint").textContent = "Completa todas las casillas del código para asignar el número."; return; }
    $("isoAssign").disabled = true;
    try {
      const files = await sameCodeFiles(prefix);
      input.value = withCode(iso, input.value.trim() || name, buildCode(iso, parts, nextNumber(iso, files, parts)));
      await recheck();
    } finally { $("isoAssign").disabled = false; }
  };
  render();
  return new Promise((resolve) => {
    const done = (v) => { clearTimeout(t); dlg.close(); resolve(v); };
    $("isoForm").onsubmit = (e) => { e.preventDefault(); if (!current.blocking && input.value.trim()) done({ action: "ok", name: input.value.trim(), parsed: current.parsed }); };
    $("isoSkip").onclick = () => done({ action: "skip" });
    $("isoVersion").onclick = () => done({ action: "version", target: current.issues.find((i) => i.kind === "duplicado")?.ref });
    dlg.oncancel = (e) => { e.preventDefault(); done({ action: "skip" }); };
    dlg.showModal();
    input.focus();
  });
}

// Completa Codigo y la columna de cada segmento (Fase, Servicio, WBS, Disciplina, TipoDocumento…) si la biblioteca
// las tiene. Proyecto = código del proyecto de la plataforma (lo usa el control documental). extra = { Title, Revision }.
async function writeCodeFields(itemId, parsed, extra = {}) {
  const fields = codeFields(parsed, iso);
  if (state.project?.codigo && parsed) fields.Proyecto = state.project.codigo;
  for (const [k, v] of Object.entries(extra)) if (v) fields[k] = v;
  if (!Object.keys(fields).length || !state.lib.setFieldsById) return;
  try {
    const cols = await state.lib.columnDefs();
    const ok = ([k]) => !cols.size || (cols.has(k) && !cols.get(k).readOnly);
    const main = Object.fromEntries(Object.entries(fields).filter((e) => e[0] !== "Revision" && ok(e)));
    if (Object.keys(main).length) await state.lib.setFieldsById(itemId, main);
    // La revisión aparte: si la columna es numérica y la revisión es una letra, no se pierde lo demás.
    if (fields.Revision && ok(["Revision"])) {
      await state.lib.setFieldsById(itemId, { Revision: fields.Revision }).catch((e) => console.warn("No se pudo guardar la revisión", e));
    }
  } catch (e) { console.warn("No se pudieron guardar las columnas del código", e); }
}

// ---- panel ISO ----
// Recorre la carpeta del proyecto. onlyFolders + maxDepth para mirar la estructura; si no, todo (hasta maxItems).
async function walkProject({ onlyFolders = false, maxDepth = 99, maxItems = 5000, onProgress } = {}) {
  const out = [];
  let queue = [{ id: null, path: "", depth: 0 }];
  while (queue.length && out.length < maxItems) {
    const batch = queue.splice(0, 4);
    const lists = await Promise.all(batch.map((f) => state.lib.listChildren(f.id).then((items) => ({ f, items }))));
    for (const { f, items } of lists) {
      for (const it of items) {
        if (onlyFolders && !it.isFolder) continue;
        const path = f.path ? `${f.path}/${it.name}` : it.name;
        out.push({ ...it, parentPath: f.path, path });
        if (it.isFolder && f.depth + 1 < maxDepth) queue.push({ id: it.id, path, depth: f.depth + 1 });
      }
    }
    onProgress?.(out.length);
  }
  return { items: out, truncated: queue.length > 0 };
}

const ACCESS_LABEL = { restringida: "Solo jefe de proyecto y administrador", "solo-lectura": "Solo lectura (el jefe mueve aquí lo reemplazado)", normal: "" };
const normKey = (s) => String(s).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");

async function openIsoPanel() {
  if (!permissions(state.me, null).auditIso) return;
  if (!state.project) { banner("Elige un proyecto para revisar su estructura ISO.", true); return; }
  state.isoDraft = null; state.isoFolders = null;
  renderIsoTemplate();
  $("isoPanelTitle").textContent = `ISO 9001 · ${projLabel(state.project)}`;
  $("isoReport").innerHTML = ""; $("isoReviewMsg").textContent = ""; $("isoPermOut").innerHTML = ""; $("isoPermMsg").textContent = "";
  $("isoPermApply").hidden = true;
  $("isoPermSec").hidden = !permissions(state.me, null).manageUsers;
  renderMatrix();
  $("isoPanel").showModal();
  await renderIsoTree();
}

async function renderIsoTree() {
  const ul = $("isoTree");
  ul.innerHTML = `<li class="muted">Revisando carpetas…</li>`;
  // Si el administrador está probando otra plantilla (sin guardar), se muestra ésa.
  const cfg = isoDraftCfg(), dirty = isoDraftDirty();
  const depth = Math.max(1, ...templatePaths(cfg).map((t) => t.path.split("/").length));
  try {
    if (!state.isoFolders || state.isoFoldersDepth < depth) {
      const { items } = await walkProject({ onlyFolders: true, maxDepth: depth });
      state.isoFolders = new Map(items.map((i) => [normKey(i.path), i]));
      state.isoFoldersDepth = depth;
    }
    const items = [...state.isoFolders.values()];
    const miss = missingFolders(cfg, items.map((i) => i.path));
    const notes = new Map();
    const walkNotes = (nodes, prefix) => (nodes || []).forEach((n) => { const pth = prefix ? `${prefix}/${n.nombre}` : n.nombre; if (n.nota) notes.set(pth, n.nota); walkNotes(n.subcarpetas, pth); });
    walkNotes(cfg.estructura, "");
    ul.innerHTML = templatePaths(cfg).map((t) => {
      const has = !miss.includes(t.path), lvl = t.path.split("/").length - 1;
      const nota = notes.get(t.path);
      return `<li class="${has ? "" : "missing"}" style="padding-left:${12 + lvl * 18}px"><span>${ic(has ? "check" : "plus")} ${esc(t.path.split("/").pop())}${t.disciplina ? ` <span class="muted">· ${esc(t.disciplina)}</span>` : ""}${t.externo ? ` <span class="muted">· externos, sin código</span>` : ""}${nota ? `<br><span class="muted small">${esc(nota)}</span>` : ""}</span><span class="muted">${has ? "" : "falta "}${esc(ACCESS_LABEL[t.acceso] || "")}</span></li>`;
    }).join("") || `<li class="muted">La plantilla está vacía.</li>`;
    // Carpetas principales que ya existen y no son de la plantilla: se dejan tal cual.
    const top = new Set(cfg.estructura.map((n) => normKey(n.nombre)));
    const extra = items.filter((i) => !i.path.includes("/") && !top.has(normKey(i.path))).map((i) => i.path);
    $("isoExtra").hidden = !extra.length;
    $("isoExtra").textContent = extra.length ? `Otras carpetas del proyecto, fuera de la plantilla (no se tocan): ${extra.join(", ")}.` : "";
    const canCreate = can().createFolder && isoLead();
    $("isoCreate").hidden = !miss.length || !canCreate || dirty;
    $("isoCreate").textContent = `Crear ${miss.length} carpeta${miss.length === 1 ? "" : "s"} que faltan`;
    $("isoCreateMsg").textContent = !miss.length ? "La estructura está completa." : dirty ? "Guarda la plantilla del proyecto para crear sus carpetas."
      : canCreate ? "" : "Solo el jefe de proyecto o el administrador puede crearlas.";
  } catch (e) { ul.innerHTML = `<li class="err">No se pudo leer la carpeta del proyecto: ${esc(e.message)}</li>`; }
}

// ---- plantilla del proyecto (panel ISO) ----
// Borrador: plantilla y opcionales elegidas en el panel y aún no guardadas en el proyecto.
const isoDraftProject = () => state.isoDraft ? { ...state.project, ...state.isoDraft } : state.project;
const isoDraftCfg = () => {
  const p = isoDraftProject();
  return { ...iso, estructura: resolveStructure(findTemplate(iso, projectTemplateCode(iso, p)).estructura, p?.opcionales) };
};
const isoDraftDirty = () => {
  if (!state.isoDraft) return false;
  const p = state.project;
  return state.isoDraft.plantilla !== projectTemplateCode(iso, p) || joinOptionals(state.isoDraft.opcionales) !== joinOptionals(p.opcionales);
};

function renderIsoTemplate() {
  const p = isoDraftProject(), code = projectTemplateCode(iso, p), t = findTemplate(iso, code);
  const sel = $("isoTplSel");
  sel.innerHTML = iso.plantillas.map((x) => `<option value="${esc(x.codigo)}">${esc(x.nombre)}</option>`).join("");
  sel.value = code;
  const isAdmin = permissions(state.me, null).manageUsers;
  const canSave = isAdmin && state.project.origen === "lista";
  sel.disabled = !isAdmin;
  $("isoTplEdit").hidden = !isAdmin;
  const unset = !state.project.plantilla;
  $("isoTplDesc").textContent = [t.descripcion,
    unset && !state.isoDraft ? "Este proyecto ya existía y sigue con su estructura de siempre; puedes cambiarle la plantilla aquí." : "",
    state.project.origen !== "lista" ? "Este proyecto está en /config/proyectos.js: para cambiarle la plantilla agrégalo a la lista (⚙ Proyectos › Cambiar carpeta)." : ""].filter(Boolean).join(" ");
  const opts = optionalPaths(t.estructura), on = new Set(parseOptionals(p.opcionales).map(normKey));
  $("isoTplOpt").innerHTML = opts.length ? `<div class="muted small">Carpetas opcionales para este proyecto:</div>` + opts.map((o) =>
    `<label class="chk"><input type="checkbox" value="${esc(o.path)}"${on.has(normKey(o.path)) ? " checked" : ""}${isAdmin ? "" : " disabled"}> ${esc(o.path.replace(/\//g, " › "))}</label>`).join("") : "";
  const dirty = isoDraftDirty();
  $("isoTplSaveRow").hidden = !dirty;
  $("isoTplSave").hidden = false;
  $("isoTplSave").disabled = !canSave;
  $("isoTplMsg").textContent = dirty && !canSave ? "Sólo se puede guardar en proyectos de la lista." : "";
}

async function saveIsoTemplate() {
  const p = state.project, d = state.isoDraft, btn = $("isoTplSave"), msg = $("isoTplMsg");
  if (!d || p.origen !== "lista") return;
  btn.disabled = true; msg.textContent = "Guardando…";
  try {
    await state.registry.setTemplate(p.id, d.plantilla, joinOptionals(d.opcionales));
    await reloadProjects();
    state.isoDraft = null;
    renderIsoTemplate();
    await renderIsoTree();
    renderMatrix();
    $("isoTplSaveRow").hidden = false; $("isoTplSave").hidden = true;
    msg.textContent = "✓ Plantilla guardada. Las carpetas que ya existían no se tocaron.";
  } catch (e) { msg.textContent = "✗ " + e.message; }
  finally { btn.disabled = false; }
}

// ---- plantillas guardadas por el administrador (lista PlantillasCarpetas) ----
function applyStoredTemplates(stored) {
  state.storedTemplates = stored || [];
  Object.assign(iso, withStoredTemplates(iso, state.storedTemplates));
  useProjectStructure(iso, state.project);
}

const tplEd = { cur: null, isNew: false };
const clone = (x) => JSON.parse(JSON.stringify(x ?? null));
const ACCESS_OPTS = [["normal", "Todos"], ["restringida", "Restringida"], ["solo-lectura", "Sólo lectura"]];

function openTemplates(code) {
  if (!permissions(state.me, null).manageUsers) return;
  $("tplDisc").innerHTML = (isoSegment(iso, "disciplina")?.opciones || []).map((o) => `<option value="${esc(o.codigo)}">${esc(o.nombre)}</option>`).join("");
  $("tplMsg").textContent = "";
  selectTemplate(code || iso.plantillaPorDefecto);
  $("tplDlg").showModal();
}

function renderTplSelect(code) {
  $("tplSel").innerHTML = iso.plantillas.map((t) => `<option value="${esc(t.codigo)}">${esc(t.nombre)}${t.origen === "lista" && t.base ? " (editada)" : ""}${t.codigo === iso.plantillaPorDefecto ? " · por defecto" : ""}</option>`).join("")
    + (tplEd.isNew ? `<option value="">${esc(tplEd.cur.nombre || "Plantilla nueva")} (sin guardar)</option>` : "");
  $("tplSel").value = tplEd.isNew ? "" : code;
}

function selectTemplate(code) {
  if (!code) return;
  const t = findTemplate(iso, code);
  tplEd.isNew = false;
  tplEd.cur = { codigo: t.codigo, nombre: t.nombre, descripcion: t.descripcion, porDefecto: t.codigo === iso.plantillaPorDefecto, estructura: clone(t.estructura), origen: t.origen, base: t.base, id: t.id };
  renderTplForm();
}

function newTemplate() {
  const src = tplEd.cur;
  tplEd.isNew = true;
  tplEd.cur = { codigo: "", nombre: `${src.nombre} (copia)`, descripcion: src.descripcion, porDefecto: false, estructura: clone(src.estructura), origen: "nueva" };
  renderTplForm();
  $("tplForm").elements.codigo.focus();
}

function renderTplForm() {
  const f = $("tplForm"), t = tplEd.cur;
  renderTplSelect(t.codigo);
  f.elements.codigo.value = t.codigo; f.elements.codigo.readOnly = !tplEd.isNew;
  f.elements.nombre.value = t.nombre; f.elements.descripcion.value = t.descripcion || ""; f.elements.porDefecto.checked = !!t.porDefecto;
  $("tplReset").hidden = tplEd.isNew || !(t.origen === "lista" && t.base);
  $("tplDel").hidden = tplEd.isNew || !(t.origen === "lista" && !t.base);
  $("tplErrs").hidden = true;
  renderTplTree();
}

const tplNodeAt = (path) => {
  const idx = path.split(".").map(Number);
  let list = tplEd.cur.estructura, node = null;
  for (let i = 0; i < idx.length; i++) { node = list[idx[i]]; if (i < idx.length - 1) list = node.subcarpetas ||= []; }
  return { node, list, i: idx[idx.length - 1] };
};

function renderTplTree(focusLast = false) {
  const rows = [];
  const walk = (nodes, prefix, lvl) => nodes.forEach((n, i) => {
    const p = prefix ? `${prefix}.${i}` : String(i);
    rows.push(`<li class="tpl-row${n.opcional ? " opt" : ""}" data-p="${p}" style="--lvl:${lvl}">
      <input class="tpl-name" data-f="nombre" value="${esc(n.nombre || "")}" aria-label="Nombre de la carpeta" placeholder="Nombre de la carpeta">
      <span class="tpl-props">
        <select data-f="acceso" aria-label="Acceso">${ACCESS_OPTS.map(([v, l]) => `<option value="${v}"${(n.acceso || "normal") === v ? " selected" : ""}>${l}</option>`).join("")}</select>
        <input data-f="disciplina" list="tplDisc" value="${esc(n.disciplina || "")}" placeholder="Disc." aria-label="Disciplina" maxlength="8" size="5">
        <label class="chk" title="No se crea salvo que el proyecto la active"><input type="checkbox" data-f="opcional"${n.opcional ? " checked" : ""}> Opcional</label>
        <label class="chk" title="Documentos de origen externo: no exigen código"><input type="checkbox" data-f="externo"${n.externo ? " checked" : ""}> Externos</label>
        <span class="tpl-acts">
          <button type="button" class="icon-btn" data-a="sub" title="Agregar subcarpeta" aria-label="Agregar subcarpeta">${ic("plus")}</button>
          <button type="button" class="icon-btn" data-a="up" title="Subir" aria-label="Subir"${i === 0 ? " disabled" : ""}>${ic("arrow-up")}</button>
          <button type="button" class="icon-btn" data-a="down" title="Bajar" aria-label="Bajar"${i === nodes.length - 1 ? " disabled" : ""}>${ic("arrow-down")}</button>
          <button type="button" class="icon-btn danger" data-a="del" title="Quitar de la plantilla" aria-label="Quitar de la plantilla">${ic("trash")}</button>
        </span>
      </span>
    </li>`);
    if (n.subcarpetas?.length) walk(n.subcarpetas, p, lvl + 1);
  });
  walk(tplEd.cur.estructura, "", 0);
  $("tplTree").innerHTML = rows.join("") || `<li class="muted">Sin carpetas.</li>`;
  if (typeof focusLast === "string") $("tplTree").querySelector(`[data-p="${focusLast}"] .tpl-name`)?.select();
  else if (focusLast) [...$("tplTree").querySelectorAll(".tpl-name")].pop()?.select();
}

function tplInput(e) {
  const el = e.target;
  if (["codigo", "nombre", "descripcion", "porDefecto"].includes(el.name)) {
    tplEd.cur[el.name] = el.type === "checkbox" ? el.checked : el.name === "codigo" ? el.value.toUpperCase() : el.value;
    if (el.name === "codigo" && el.value !== el.value.toUpperCase()) { const pos = el.selectionStart; el.value = el.value.toUpperCase(); el.setSelectionRange(pos, pos); }
    return;
  }
  const row = el.closest("[data-p]");
  if (!row || !el.dataset.f) return;
  const { node } = tplNodeAt(row.dataset.p), k = el.dataset.f;
  if (el.type === "checkbox") { if (el.checked) node[k] = true; else delete node[k]; row.classList.toggle("opt", !!node.opcional); }
  else if (k === "acceso") { if (el.value === "normal") delete node.acceso; else node.acceso = el.value; }
  else if (k === "disciplina") { const v = el.value.trim().toUpperCase(); if (v) node.disciplina = v; else delete node.disciplina; }
  else node[k] = el.value;
}

function tplClick(e) {
  const b = e.target.closest("[data-a]");
  if (!b) return;
  const p = b.closest("[data-p]").dataset.p, { node, list, i } = tplNodeAt(p);
  if (b.dataset.a === "sub") { (node.subcarpetas ||= []).push({ nombre: "Subcarpeta nueva" }); renderTplTree(`${p}.${node.subcarpetas.length - 1}`); }
  if (b.dataset.a === "up" && i > 0) { [list[i - 1], list[i]] = [list[i], list[i - 1]]; renderTplTree(); }
  if (b.dataset.a === "down" && i < list.length - 1) { [list[i + 1], list[i]] = [list[i], list[i + 1]]; renderTplTree(); }
  if (b.dataset.a === "del") {
    const n = (node.subcarpetas || []).length;
    if (n && !confirm(`¿Quitar "${node.nombre}" y sus ${n} subcarpeta${n === 1 ? "" : "s"} de la plantilla?\nEn SharePoint no se borra nada.`)) return;
    list.splice(i, 1); renderTplTree();
  }
}

async function saveTemplate(e) {
  e.preventDefault();
  const t = { ...tplEd.cur, codigo: String(tplEd.cur.codigo || "").trim().toUpperCase(), estructura: cleanStructure(tplEd.cur.estructura) };
  const errs = checkTemplate(t, iso);
  if (tplEd.isNew && iso.plantillas.some((x) => x.codigo === t.codigo)) errs.unshift(`Ya existe una plantilla con el código ${t.codigo}.`);
  $("tplErrs").hidden = !errs.length;
  $("tplErrs").innerHTML = errs.map((m) => `<li class="bad">${esc(m)}</li>`).join("");
  if (errs.length) return;
  const msg = $("tplMsg");
  msg.textContent = "Guardando…";
  try {
    await state.tplStore.save(t, iso.plantillas);
    applyStoredTemplates(await state.tplStore.load());
    tplEd.isNew = false;
    selectTemplate(t.codigo);
    msg.textContent = "✓ Plantilla guardada. Las carpetas que ya existen en los proyectos no se tocaron.";
    afterTemplatesChanged();
  } catch (err) { msg.textContent = "✗ " + err.message + (state.tplStore.location ? ` (${state.tplStore.location})` : ""); }
}

// reset: volver a la de fábrica (borra la versión editada). Si no: eliminar una plantilla creada por el administrador.
async function removeTemplate(reset) {
  const t = tplEd.cur, msg = $("tplMsg");
  if (!t.id) return;
  const using = state.allProjects.filter((p) => projectTemplateCode(iso, p) === t.codigo);
  if (!reset && using.length) { msg.textContent = `✗ La usan ${using.length} proyecto${using.length === 1 ? "" : "s"} (${using.map((p) => p.nombre).join(", ")}). Cámbiales la plantilla primero.`; return; }
  if (!confirm(reset ? `¿Volver "${t.nombre}" a como venía de fábrica? Se pierden los cambios hechos aquí.` : `¿Eliminar la plantilla "${t.nombre}"?`)) return;
  try {
    await state.tplStore.remove(t.id);
    applyStoredTemplates(await state.tplStore.load());
    selectTemplate(reset ? t.codigo : iso.plantillaPorDefecto);
    msg.textContent = reset ? "✓ Restablecida." : "✓ Eliminada.";
    afterTemplatesChanged();
  } catch (err) { msg.textContent = "✗ " + err.message; }
}

// Refresca el panel ISO (si está abierto) con las plantillas nuevas.
function afterTemplatesChanged() {
  if ($("isoPanel").open && state.project) { renderIsoTemplate(); renderIsoTree(); renderMatrix(); }
}

async function createIsoFolders() {
  const btn = $("isoCreate"), msg = $("isoCreateMsg");
  btn.disabled = true;
  try {
    const miss = missingFolders(iso, [...state.isoFolders.values()].map((i) => i.path));
    let n = 0;
    for (const path of miss) {
      const parentPath = path.includes("/") ? path.slice(0, path.lastIndexOf("/")) : "";
      const parent = parentPath ? state.isoFolders.get(normKey(parentPath)) : null;
      if (parentPath && !parent) continue;
      msg.textContent = `Creando ${path}…`;
      const created = await state.lib.createFolder(parent?.id || null, path.split("/").pop());
      state.isoFolders.set(normKey(path), { ...created, isFolder: true, path });
      n++;
    }
    await renderIsoTree();
    msg.textContent = `✓ ${n} carpeta${n === 1 ? "" : "s"} creada${n === 1 ? "" : "s"}.`;
    load();
  } catch (e) { msg.textContent = "✗ " + e.message; }
  finally { btn.disabled = false; }
}

async function runIsoReview() {
  const msg = $("isoReviewMsg"), out = $("isoReport"), btn = $("isoReview");
  btn.disabled = true; out.innerHTML = "";
  try {
    const { items, truncated } = await walkProject({ onProgress: (n) => { msg.textContent = `Leyendo… ${n} elementos`; } });
    const r = reviewReport(iso, items, state.project.codigo);
    msg.textContent = `${r.total} documentos revisados${truncated ? " (se detuvo en 5.000 elementos)" : ""}.`;
    const pct = r.total ? Math.round((r.ok / r.total) * 100) : 100;
    const where = (f) => esc(f.parentPath ? `${f.parentPath} / ` : "");
    const group = (title, list, row) => list.length
      ? `<details class="iso-group"><summary><b>${list.length}</b> ${esc(title)}</summary><ul>${list.slice(0, 300).map(row).join("")}</ul></details>` : "";
    const fileRow = (f) => `<li><span class="muted">${where(f)}</span>${esc(f.name)}</li>`;
    out.innerHTML = `<p class="iso-score"><b>${pct}%</b> de los documentos cumple el código (${r.ok} de ${r.total}).</p>` +
      group("sin código", r.sinCodigo, fileRow) +
      group("con código inválido o de otro proyecto", r.invalidos, (f) => `<li><span class="muted">${where(f)}</span>${esc(f.name)}<br><span class="muted">${esc(f.issues.map((i) => i.msg).join(" "))}</span></li>`) +
      group("códigos repetidos", r.duplicados, (d) => `<li><b>${esc(d.code)}</b><ul>${d.files.map(fileRow).join("")}</ul></li>`) +
      group("con nombre de copia o versión suelta", r.copias, fileRow) +
      group("en la carpeta de otra disciplina", r.fueraDeCarpeta, fileRow) +
      (r.ok === r.total ? `<p class="muted">Sin observaciones.</p>` : "");
  } catch (e) { msg.textContent = "✗ " + e.message; }
  finally { btn.disabled = false; }
}

function renderMatrix() {
  const roles = [ROLES.VISITA, ROLES.INGENIERO, ROLES.JEFE, ROLES.ADMIN];
  const rows = [["Carpetas del proyecto", "normal"], ...templatePaths(iso).filter((t) => t.acceso !== "normal" && !t.path.includes("/")).map((t) => [t.path, t.acceso])];
  $("isoMatrix").innerHTML = `<div class="table-scroll"><table class="iso-matrix"><thead><tr><th>Carpeta</th>${roles.map((r) => `<th>${esc(r)}</th>`).join("")}</tr></thead><tbody>${
    rows.map(([path, acc]) => `<tr><td>${esc(path)}</td>${roles.map((r) => `<td>${esc(iso.acceso[acc]?.[r] || "Sin acceso")}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}

function permClient() {
  if (DEMO) return (state.mockPerms ||= new MockPermissions(["carlos@absolute.example", "externo@otra.example"]));
  const url = state.lib.site?.webUrl;
  if (!url) throw new Error("No se conoce la URL del sitio del proyecto.");
  return new SharePointPermissions(state.auth, url);
}
const serverRel = (it, path) => (it?.webUrl && it.webUrl !== "#") ? decodeURIComponent(new URL(it.webUrl).pathname) : `/demo/${state.project.codigo}/${path}`;

async function previewPermissions() {
  const msg = $("isoPermMsg"), out = $("isoPermOut"), btn = $("isoPermPreview");
  btn.disabled = true; $("isoPermApply").hidden = true; out.innerHTML = "";
  try {
    msg.textContent = "Leyendo usuarios y permisos actuales…";
    const who = await state.roles.whoAmI(state.account);
    state.users = who.users;
    const code = state.project.codigo;
    const members = desiredMembers(code, state.users);
    const client = permClient();
    const owner = await client.ownerGroup();
    const ownerEmails = new Set((await client.groupMembers(owner.Id)).map((u) => u.email));
    if (!state.isoFolders) await renderIsoTree();
    const root = DEMO ? { webUrl: "#" } : await state.lib.rootItem();
    const plan = planFolders(iso, code).map((p) => ({ ...p, item: p.path ? state.isoFolders.get(normKey(p.path)) : root }));
    const folders = [];
    for (const p of plan) {
      if (!p.item) { folders.push({ ...p, missing: true }); continue; }
      const url = serverRel(p.item, p.path);
      const acc = await client.folderAccess(url);
      const current = acc.assignments.flatMap((a) => a.users.map((u) => ({ ...u, via: a.title })));
      const planned = new Set(Object.keys(p.assignments).flatMap((g) => members[g] || []));
      folders.push({ ...p, url, unique: acc.unique, current: acc.assignments, ...previewChanges(current, planned, ownerEmails) });
    }
    state.permPlan = { code, members, folders, client };
    const noLead = !members[groupNames(code)[ROLES.JEFE]].length;
    out.innerHTML = `<div class="versions-head">Grupos de SharePoint del proyecto</div><ul class="proj-list">${
      Object.entries(members).map(([g, list]) => `<li><span><b>${esc(g)}</b></span><span class="muted">${list.length ? esc(list.join(", ")) : "nadie"}</span></li>`).join("")}</ul>` +
      (noLead ? `<p class="banner">El proyecto no tiene jefe de proyecto en «Usuarios»: la carpeta 00 Gestión quedará solo para administradores y propietarios del sitio.</p>` : "") +
      folders.map((f) => `<div class="iso-folder"><div><b>${esc(f.path || "Carpeta del proyecto")}</b> <span class="muted">${f.missing ? "· no existe todavía (créala en el punto 1)" : f.unique ? "· ya tiene permisos propios" : "· hoy hereda los permisos del sitio"}</span></div>${
        f.missing ? "" : `<div class="muted">Quedará: ${esc(Object.entries(f.assignments).map(([g, l]) => `${g} (${l})`).join(", "))} y propietarios del sitio (Control total).</div>` +
        (f.lose.length ? `<div class="lose">Pierden acceso (${f.lose.length}): ${esc(f.lose.map((p) => `${p.name || p.email}${p.via?.length ? ` [${p.via.join(", ")}]` : ""}`).join("; "))}</div>` : `<div class="muted">Nadie pierde acceso.</div>`) +
        (f.gain.length ? `<div class="gain">Ganan acceso (${f.gain.length}): ${esc(f.gain.map((p) => p.email).join(", "))}</div>` : "")}</div>`).join("");
    const lose = folders.reduce((n, f) => n + (f.lose?.length || 0), 0);
    msg.textContent = lose ? `Ojo: ${lose} acceso${lose === 1 ? "" : "s"} se quitarían. Si alguien debe seguir viendo el proyecto, regístralo antes en «Usuarios».` : "";
    $("isoPermApply").hidden = !folders.some((f) => !f.missing);
  } catch (e) {
    msg.textContent = "";
    out.innerHTML = `<p class="banner error">${esc(e.message)}</p>`;
  } finally { btn.disabled = false; }
}

async function applyPermissionsPlan() {
  const plan = state.permPlan;
  if (!plan) return;
  const lose = plan.folders.reduce((n, f) => n + (f.lose?.length || 0), 0);
  if (!confirm(`Aplicar los permisos de ${plan.code} en SharePoint?\n\n• Se crean o actualizan ${Object.keys(plan.members).length} grupos.\n• ${plan.folders.filter((f) => !f.missing).length} carpetas dejan de heredar permisos y reciben los de la matriz.\n• ${lose} acceso${lose === 1 ? "" : "s"} se quitan.\n\nSe puede deshacer en SharePoint (Administrar acceso › Eliminar permisos únicos).`)) return;
  const msg = $("isoPermMsg"), btn = $("isoPermApply");
  btn.disabled = true;
  try {
    for (const [g, list] of Object.entries(plan.members)) { msg.textContent = `Grupo ${g}…`; await plan.client.syncGroup(g, list); }
    for (const f of plan.folders) {
      if (f.missing) continue;
      msg.textContent = `Permisos de ${f.path || "la carpeta del proyecto"}…`;
      await plan.client.applyFolder(f.url, f.assignments);
    }
    msg.textContent = "✓ Permisos aplicados. Desde ahora, al guardar un usuario en «Usuarios» se actualizan los grupos de este proyecto.";
    btn.hidden = true;
    await previewPermissions();
    msg.textContent = "✓ Permisos aplicados.";
  } catch (e) { msg.textContent = "✗ " + e.message; }
  finally { btn.disabled = false; }
}

// Tras guardar un usuario: si el proyecto activo ya tiene sus grupos, se ponen al día.
// /usuarios/ guarda la hora del último cambio de usuarios; aquí, la última sincronización por proyecto.
function usuariosCambiados() {
  try {
    const cambio = Number(localStorage.getItem("absolute.usuariosCambiados") || 0);
    const hecho = Number(localStorage.getItem("absolute.gruposSincronizados." + (state.project?.codigo || "")) || 0);
    return cambio > hecho;
  } catch { return false; }
}
function marcarGruposSincronizados() {
  try { localStorage.setItem("absolute.gruposSincronizados." + (state.project?.codigo || ""), String(Date.now())); } catch {}
}

// Un jefe que agregó un proyecto queda asignado a él en su fila de usuarios (él no puede escribir esa lista):
// lo hace el primer administrador que abre el explorador. Así sus grupos de SharePoint y las demás apps lo ven.
async function asignarCreadores() {
  if (!state.me || !permissions(state.me, null).manageUsers) return;
  const pend = asignacionesPendientes(state.allProjects, state.users);
  if (!pend.length) return;
  try {
    for (const { user: u, proyectos } of pend) await state.roles.saveUser({ id: u.id, nombre: u.nombre, correo: u.correo, rol: u.rol, proyectos }, state.users);
    const who = await state.roles.whoAmI(state.account);
    state.users = who.users;
    try { localStorage.setItem("absolute.usuariosCambiados", String(Date.now())); } catch {}
    toast(`Proyectos agregados por jefes asignados a ${pend.map((x) => x.user.nombre).join(", ")}.`);
    await syncProjectGroups();
    marcarGruposSincronizados();
  } catch (e) { console.warn("No se pudo asignar a los jefes sus proyectos nuevos", e); }
}

async function syncProjectGroups() {
  if (!state.project || !permissions(state.me, null).manageUsers) return;
  try {
    const client = permClient(), code = state.project.codigo;
    if (!(await client.findGroup(groupNames(code)[ROLES.JEFE]))) return; // permisos aún no aplicados
    const members = desiredMembers(code, state.users);
    let changes = 0;
    for (const [g, list] of Object.entries(members)) {
      const r = await client.syncGroup(g, list);
      changes += r.added.length + r.removed.length;
    }
    if (changes) toast(`Grupos de SharePoint de ${code} actualizados.`);
  } catch (e) { toast("No se pudieron actualizar los grupos de SharePoint: " + e.message); }
}

// ---------- eventos ----------
// ---------- celular: toque corto abre, mantener presionado muestra las acciones ----------
const PHONE = () => matchMedia("(max-width: 720px)").matches;
// Pantalla táctil (celular o tablet): mantener presionado abre el menú de acciones.
const TOUCH = () => PHONE() || matchMedia("(pointer: coarse)").matches;
const LONG_PRESS_MS = 500;

function wireTouchMenu() {
  const rows = $("rows");
  let timer = null, start = null;
  const cancel = () => { clearTimeout(timer); timer = null; rows.querySelector("tr.pressing")?.classList.remove("pressing"); };
  rows.addEventListener("pointerdown", (e) => {
    if (!TOUCH() || e.button > 0) return;
    const tr = e.target.closest("tr[data-id]");
    if (!tr || e.target.closest("[data-more]")) return;
    start = { x: e.clientX, y: e.clientY };
    tr.classList.add("pressing");
    timer = setTimeout(() => {
      timer = null; tr.classList.remove("pressing");
      state.suppressClick = true; // el clic que llega al soltar no debe abrir el documento
      setTimeout(() => { state.suppressClick = false; }, 800);
      navigator.vibrate?.(15);
      openSheet(tr.dataset.id);
    }, LONG_PRESS_MS);
  });
  rows.addEventListener("pointermove", (e) => {
    if (timer && start && Math.hypot(e.clientX - start.x, e.clientY - start.y) > 10) cancel();
  });
  for (const ev of ["pointerup", "pointercancel", "pointerleave"]) rows.addEventListener(ev, cancel);
  rows.addEventListener("scroll", cancel, { passive: true });
  // Android dispara "contextmenu" al mantener presionado: se usa nuestro menú en vez del del navegador.
  rows.addEventListener("contextmenu", (e) => {
    if (!TOUCH()) return;
    const tr = e.target.closest("tr[data-id]");
    if (!tr) return;
    e.preventDefault();
  });
  $("sheet").addEventListener("click", (e) => {
    if (e.target === $("sheet")) return $("sheet").close(); // toque fuera del panel
    const b = e.target.closest("[data-act]");
    if (!b) return;
    const id = $("sheet").dataset.id;
    $("sheet").close();
    sheetAction(b.dataset.act, id);
  });
}

// En el celular el menú sale desde abajo; en pantallas grandes se abre junto al botón ⋮
// (o al puntero, con clic derecho) como menú desplegable.
function openSheet(id, anchor = null) {
  const it = state.items.find((i) => i.id === id);
  if (!it || it.queued) return;
  const perm = can(), pend = pendingFor(it.id);
  const ost = offState(it), web = it.webUrl && it.webUrl !== "#";
  const del = perm.delete && !pend && (perm.delete === "request" ? ["delete", "trash", "Solicitar borrado", "danger"] : ["delete", "trash", "Eliminar", "danger"]);
  // Botones grandes arriba (como en el explorador del celular) y el resto en lista.
  const tiles = (it.isFolder
    ? [["open", "folder-open", "Abrir"], web && ["share", "link", "Compartir"]]
    : [["download", "download", "Descargar"], web && ["share", "link", "Compartir"], del]).filter(Boolean).slice(0, 3);
  const inTiles = new Set(tiles.map((t) => t[0]));
  const mv = canMove() && ["move", "folder-move", "Mover a…"];
  const acts = (it.isFolder ? [["offline", "offline", "Disponible sin conexión", "switch"], mv, perm.rename && ["rename", "pencil", "Cambiar nombre"]] : [
    ["offline", "offline", "Disponible sin conexión", "switch"],
    ["view", "eye", "Ver"],
    perm.editProps && ["desc", "pencil", it.description ? "Editar descripción" : "Agregar descripción"],
    perm.upload && ["version", "upload", "Subir nueva versión"],
    perm.rename && ["rename", "pencil", "Cambiar nombre"],
    mv,
    ["props", "info", "Detalles y propiedades"],
    ["versions", "history", "Historial de versiones"],
    perm.shareClient && ["shareClient", "users", "Compartir con cliente"],
    web && ["sharepoint", "external", "Abrir en SharePoint"],
    del,
  ]).filter((a) => a && !inTiles.has(a[0]));
  const sh = $("sheet");
  sh.dataset.id = id;
  $("sheetIco").innerHTML = fileIco(it);
  $("sheetTitle").textContent = it.name;
  $("sheetMeta").textContent = [subLine(it), pend && "Borrado pendiente"].filter(Boolean).join(" · ");
  $("sheetBadges").innerHTML = [
    it.status && `<span class="badge ${badgeClass(it.status)}">${esc(it.status)}</span>`,
    it.code && `<span class="code">${esc(it.code)}</span>`,
    ost === "local" && `<span class="off-badge ok">${ic("check")} En el equipo</span>`,
    ost === "desactualizado" && '<span class="off-badge old">${ic("refresh")} Copia anterior</span>'].filter(Boolean).join("");
  $("sheetTiles").innerHTML = tiles.map(([a, ico, label, cls]) =>
    `<button type="button" data-act="${a}"${cls ? ` class="${cls}"` : ""}><span class="ti" aria-hidden="true">${ic(ico)}</span>${esc(label)}</button>`).join("");
  $("sheetTiles").style.setProperty("--n", tiles.length);
  $("sheetActs").innerHTML = acts.map(([a, ico, label, cls]) => cls === "switch"
    ? `<li><button type="button" data-act="${a}" role="switch" aria-checked="${!!ost}"><span class="si" aria-hidden="true">${ic(ico)}</span><span class="sl">${esc(label)}</span><span class="sw${ost ? " on" : ""}" aria-hidden="true"></span></button></li>`
    : `<li><button type="button" data-act="${a}"${cls ? ` class="${cls}"` : ""}><span class="si" aria-hidden="true">${ic(ico)}</span>${esc(label)}</button></li>`).join("");
  const asMenu = !!anchor && !PHONE();
  sh.classList.toggle("as-menu", asMenu);
  sh.style.left = sh.style.top = "";
  sh.showModal();
  if (asMenu) {
    const pt = anchor.x != null;
    const r = pt ? { left: anchor.x, right: anchor.x, top: anchor.y, bottom: anchor.y } : anchor.getBoundingClientRect();
    const w = sh.offsetWidth, h = sh.offsetHeight, m = 8;
    const x = Math.min(pt ? r.left : r.right - w, innerWidth - w - m);
    let y = r.bottom + 4; if (y + h > innerHeight - m) y = Math.max(m, r.top - h - 4);
    sh.style.left = Math.max(m, x) + "px"; sh.style.top = y + "px";
  }
}

// Compartir: hoja del sistema con el enlace de SharePoint, o copiarlo si no hay.
async function shareItem(it) {
  if (!it.webUrl || it.webUrl === "#") return;
  if (navigator.share) {
    try { await navigator.share({ title: it.name, url: it.webUrl }); return; }
    catch (e) { if (e.name === "AbortError") return; }
  }
  try { await navigator.clipboard.writeText(it.webUrl); toast("Enlace copiado. Sólo lo abren quienes tienen acceso en SharePoint."); }
  catch { prompt("Copia el enlace:", it.webUrl); }
}

async function sheetAction(act, id) {
  const it = state.items.find((i) => i.id === id);
  if (!it) return;
  if (act === "open") return openFolder(id);
  if (act === "share") return shareItem(it);
  if (act === "shareClient") return openShare(it);
  if (act === "offline") return toggleOffline(id);
  if (act === "view") return preview(id);
  if (act === "desc") return openDescription(it);
  if (act === "download") return download(id);
  if (act === "version") return pickNewVersion(id);
  if (act === "sharepoint") { window.open(it.webUrl, "_blank", "noopener"); return; }
  if (act === "props") { await preview(id); return toggleProps(); }
  if (act === "versions") { await preview(id); return toggleVersions(); }
  if (act === "move") return openMove(it);
  // Renombrar y eliminar trabajan sobre el documento "actual" (state.previewId).
  state.previewId = id;
  if (act === "rename") return renameItem();
  if (act === "delete") return deleteItem();
}

// ---------- mover documentos y carpetas ----------
// Sólo dentro del proyecto abierto (la raíz del proyecto es el límite) y para quienes pueden
// renombrar (Ingeniero, Jefe de proyecto, Administrador). Graph mueve con PATCH parentReference:
// el documento conserva su id, así que sus comentarios del visor PDF, el historial, las versiones y
// la copia sin conexión siguen con él.
const canMove = () => !!state.project && !!can().rename;
const moveFromId = () => (state.query ? undefined : currentFolderId()); // carpeta de origen (desconocida en búsquedas)

// ¿Se puede soltar `it` en la carpeta `destId` (null = raíz del proyecto)?
function moveBlocked(it, destId) {
  if (!it) return "No se encontró el elemento.";
  if (it.id === destId) return "Es la misma carpeta.";
  if (destId === moveFromId()) return "Ya está en esa carpeta.";
  if (it.isFolder && destId && state.tree?.within(destId, it.id)) return "No se puede mover una carpeta dentro de sí misma.";
  return "";
}

async function moveItem(it, dest) {
  if (!canMove()) return;
  const why = moveBlocked(it, dest.id);
  if (why) { toast(why); return; }
  if (!navigator.onLine) { banner("Sin conexión: para mover se necesita señal.", true); return; }
  const from = moveFromId();
  try {
    await state.lib.move(it.id, dest.id);
  } catch (err) {
    const msg = err.status === 409 || /nameAlreadyExists|already exists|ya existe/i.test(err.code + " " + err.message)
      ? `Ya hay un elemento llamado "${it.name}" en "${dest.name}". Cámbiale el nombre antes de moverlo.`
      : err.message;
    alert(`No se pudo mover "${it.name}": ${msg}`);
    return;
  }
  if (!it.isFolder) {
    const origen = [rootLabel(), ...state.path.map((p) => p.name)].join(" / ");
    state.lib.addHistory?.({ title: "Movido", docId: it.id, action: "move", from: it.status || "", to: it.status || "",
      comment: state.query ? `→ ${dest.name}` : `${origen} → ${dest.name}`, email: state.account?.email || "" }).catch(() => {});
  }
  toast(`"${it.name}" se movió a "${dest.name}".`);
  await load();
  state.tree?.invalidate([from, dest.id, it.isFolder ? it.id : undefined].filter((x) => x !== undefined))
    .then(() => state.tree.setPath(state.path, { select: !state.query })).catch(() => {});
}

// "Mover a…": árbol de carpetas del proyecto para elegir el destino (celular, tablet y PC).
let moveTree = null;
function openMove(it) {
  if (!canMove()) return;
  const dlg = $("moveDlg");
  state.moving = { it, dest: null };
  $("moveName").textContent = it.name;
  if (!moveTree) moveTree = new FolderTree($("moveTree"), {
    listFolders: async (id) => (await state.lib.listChildren(id)).filter((i) => i.isFolder),
    onSelect: (path) => pickMoveDest(path),
  });
  moveTree.reset(rootLabel());
  const start = state.query ? [] : state.path.filter((p) => !String(p.id).startsWith("local-"));
  moveTree.invalidate([null]).then(() => moveTree.setPath(start)).then(() => pickMoveDest(start)).catch(() => {});
  pickMoveDest(start);
  dlg.showModal();
}

function pickMoveDest(path) {
  const m = state.moving;
  if (!m) return;
  const last = path.at(-1);
  const dest = { id: last?.id || null, name: last?.name || rootLabel() };
  const inside = m.it.isFolder && path.some((p) => p.id === m.it.id);
  const why = inside ? "No se puede mover una carpeta dentro de sí misma." : moveBlocked(m.it, dest.id);
  m.dest = why ? null : dest;
  $("moveTo").textContent = why || `Destino: ${[rootLabel(), ...path.map((p) => p.name)].join(" / ")}`;
  $("moveTo").classList.toggle("warn", !!why);
  $("moveGo").disabled = !!why;
}

// PC: arrastrar una fila y soltarla en una carpeta de la lista, de la ruta o del árbol.
function dropTarget(el) {
  const row = el.closest?.("#rows tr[data-folder]");
  if (row) { const f = state.items.find((i) => i.id === row.dataset.id); return f && { el: row, id: f.id, name: f.name }; }
  const crumb = el.closest?.("#breadcrumb button[data-depth]");
  if (crumb) {
    const d = Number(crumb.dataset.depth), p = d ? state.path[d - 1] : null;
    return { el: crumb, id: p?.id || null, name: p?.name || rootLabel() };
  }
  const tr = el.closest?.("#tree .tree-row");
  if (tr) {
    const id = tr.dataset.id || null, n = state.tree?.nodes.get(tr.dataset.id);
    return { el: tr, id, name: id ? n?.name || "" : rootLabel() };
  }
  return null;
}

function wireMove() {
  let over = null;
  const clear = () => { over?.classList.remove("drop-over"); over = null; };
  $("rows").addEventListener("dragstart", (e) => {
    const tr = e.target.closest?.("tr[data-id][draggable]");
    if (!tr || !canMove()) return;
    state.dragId = tr.dataset.id;
    e.dataTransfer.effectAllowed = "move";
    e.dataTransfer.setData("text/plain", state.items.find((i) => i.id === tr.dataset.id)?.name || "");
    tr.classList.add("drag-src");
    document.body.classList.add("moving");
  });
  document.addEventListener("dragend", () => {
    state.dragId = null; clear();
    document.body.classList.remove("moving");
    document.querySelectorAll(".drag-src").forEach((x) => x.classList.remove("drag-src"));
  });
  document.addEventListener("dragover", (e) => {
    if (!state.dragId) return;
    const t = dropTarget(e.target), it = state.items.find((i) => i.id === state.dragId);
    if (!t || moveBlocked(it, t.id)) { clear(); e.dataTransfer.dropEffect = "none"; return; }
    e.preventDefault();
    e.dataTransfer.dropEffect = "move";
    if (over !== t.el) { clear(); over = t.el; over.classList.add("drop-over"); }
  });
  document.addEventListener("drop", (e) => {
    if (!state.dragId) return;
    e.preventDefault();
    const t = dropTarget(e.target), it = state.items.find((i) => i.id === state.dragId);
    state.dragId = null; clear(); document.body.classList.remove("moving");
    if (t && it) moveItem(it, t);
  });
  $("moveGo").addEventListener("click", () => {
    const m = state.moving;
    $("moveDlg").close();
    if (m?.dest) moveItem(m.it, m.dest);
  });
  $("moveDlg").addEventListener("close", () => { state.moving = null; });
}

// ---------- árbol de carpetas (panel izquierdo) ----------
// Celular o tablet en vertical: el árbol de carpetas se abre encima de la lista.
const MOBILE = () => matchMedia("(max-width: 760px), (pointer: coarse) and (max-width: 1000px)").matches;
function setTreeOpen(open) {
  const layout = $("layout");
  layout.classList.toggle(MOBILE() ? "tree-show" : "tree-hidden", MOBILE() ? open : !open);
  $("btnTree").setAttribute("aria-expanded", String(isTreeOpen()));
  if (!MOBILE()) try { localStorage.setItem("explorador.arbol", open ? "1" : "0"); } catch { /* sin almacenamiento */ }
}
const isTreeOpen = () => MOBILE() ? $("layout").classList.contains("tree-show") : !$("layout").classList.contains("tree-hidden");

function wireTree() {
  state.tree = new FolderTree($("tree"), {
    listFolders: async (id) => (await state.lib.listChildren(id)).filter((i) => i.isFolder),
    onSelect: (path) => {
      state.query = ""; resetFilters();
      state.path = path;
      if (MOBILE()) setTreeOpen(false);
      load();
    },
  });
  const layout = $("layout");
  try {
    if (localStorage.getItem("explorador.arbol") === "0") layout.classList.add("tree-hidden");
    const w = Number(localStorage.getItem("explorador.arbolAncho"));
    if (w) layout.style.setProperty("--tree-w", `${w}px`);
  } catch { /* sin almacenamiento */ }
  $("btnTree").setAttribute("aria-expanded", String(isTreeOpen()));
  $("btnTree").addEventListener("click", () => setTreeOpen(!isTreeOpen()));
  $("treeBackdrop").addEventListener("click", () => setTreeOpen(false));
  // Ancho ajustable arrastrando el separador (o con ← → cuando tiene el foco).
  const handle = $("treeResizer");
  const clamp = (w) => Math.max(180, Math.min(w, Math.round(innerWidth * 0.6)));
  const setW = (w) => {
    w = clamp(w); layout.style.setProperty("--tree-w", `${w}px`);
    handle.setAttribute("aria-valuenow", String(w));
    try { localStorage.setItem("explorador.arbolAncho", String(w)); } catch { /* sin almacenamiento */ }
  };
  handle.addEventListener("pointerdown", (e) => {
    e.preventDefault();
    handle.setPointerCapture(e.pointerId);
    const left = $("tree").getBoundingClientRect().left;
    const move = (ev) => setW(ev.clientX - left);
    const up = () => { handle.removeEventListener("pointermove", move); handle.removeEventListener("pointerup", up); layout.classList.remove("resizing"); };
    layout.classList.add("resizing");
    handle.addEventListener("pointermove", move);
    handle.addEventListener("pointerup", up);
  });
  handle.addEventListener("keydown", (e) => {
    const cur = $("tree").getBoundingClientRect().width;
    if (e.key === "ArrowLeft") setW(cur - 20); else if (e.key === "ArrowRight") setW(cur + 20); else return;
    e.preventDefault();
  });
  handle.addEventListener("dblclick", () => { layout.style.removeProperty("--tree-w"); try { localStorage.removeItem("explorador.arbolAncho"); } catch { /* */ } });
}

function wire() {
  wireTree();
  wireMove();
  $("breadcrumb").addEventListener("click", (e) => {
    const d = e.target.closest("button")?.dataset.depth;
    if (e.target.closest("[data-clear]")) return clearSearch();
    if (d == null) return;
    state.query = "";
    state.path = state.path.slice(0, Number(d));
    load();
  });
  wireTouchMenu();
  $("rows").addEventListener("click", (e) => {
    if (state.suppressClick) { state.suppressClick = false; e.preventDefault(); e.stopPropagation(); return; }
    const more = e.target.closest("[data-more]");
    if (more) return openSheet(more.dataset.more, more);
    const qdel = e.target.closest("[data-qdel]");
    if (qdel) {
      const it = state.items.find((i) => i.id === qdel.dataset.qdel);
      const msg = it?.isFolder ? `¿Descartar la carpeta "${it.name}" y lo que agregaste dentro? No se subirá a SharePoint.` : `¿Descartar "${it?.name}"? No se subirá a SharePoint.`;
      if (it && confirm(msg)) cola.quitar(it.id);
      return;
    }
    const ob = e.target.closest("[data-off]");
    if (ob) return toggleOffline(ob.dataset.off);
    let b = e.target.closest("[data-open],[data-dl],[data-pv],[data-nv]");
    // Celular: tocar en cualquier parte de la tarjeta abre el documento o la carpeta.
    if (!b && PHONE() && !e.target.closest("a,button,input,select")) {
      const tr = e.target.closest("tr[data-id]");
      if (tr) return tr.dataset.folder ? openFolder(tr.dataset.id) : preview(tr.dataset.id);
    }
    if (!b) return;
    if (b.dataset.nv) return pickNewVersion(b.dataset.nv);
    if (b.dataset.open) openFolder(b.dataset.open);
    else if (b.dataset.pv) preview(b.dataset.pv);
    else if (b.dataset.dl) download(b.dataset.dl);
  });
  // Escritorio: clic derecho en la fila abre el mismo menú ⋮ junto al puntero; doble clic abre.
  $("rows").addEventListener("contextmenu", (e) => {
    if (TOUCH() || PHONE()) return;
    const tr = e.target.closest("tr[data-id]");
    if (!tr || e.target.closest("a")) return;
    e.preventDefault();
    openSheet(tr.dataset.id, { x: e.clientX, y: e.clientY });
  });
  $("rows").addEventListener("dblclick", (e) => {
    if (PHONE() || e.target.closest("a,button")) return;
    const tr = e.target.closest("tr[data-id]");
    if (tr) tr.dataset.folder ? openFolder(tr.dataset.id) : preview(tr.dataset.id);
  });
  document.querySelector(".files thead").addEventListener("click", (e) => {
    const k = e.target.closest("th")?.dataset.sort;
    if (!k) return;
    state.sort = { key: k, desc: state.sort.key === k ? !state.sort.desc : false };
    renderRows();
  });
  // Celular: barra "Ordenar por" (la cabecera de la tabla no se ve).
  $("sortKey").addEventListener("change", (e) => { state.sort = { key: e.target.value, desc: e.target.value === "modified" }; renderRows(); });
  $("sortDir").addEventListener("click", () => { state.sort = { ...state.sort, desc: !state.sort.desc }; renderRows(); });
  $("btnUp").addEventListener("click", () => $("breadcrumb").querySelector(`[data-depth="${state.path.length - 1}"]`)?.click());
  // Lupa: búsqueda en esta carpeta (filtra al escribir) o en todo el proyecto (al pulsar Buscar).
  const live = () => { if (!state.query && searchScope() === "folder") { renderRows(); renderFilterChip(); } updateSearchCount(); };
  $("searchForm").addEventListener("input", live);
  $("searchForm").addEventListener("change", live);
  $("searchForm").addEventListener("submit", submitSearch);
  $("btnSearchOpen").addEventListener("click", openSearch);
  $("filterChipEdit").addEventListener("click", openSearch);
  $("filterChipClear").addEventListener("click", clearAllFilters);
  $("searchClear").addEventListener("click", clearAllFilters);
  $("searchClose").addEventListener("click", () => $("searchDlg").close());
  $("searchDlg").addEventListener("click", (e) => { if (e.target === $("searchDlg")) $("searchDlg").close(); });
  $("searchDlg").addEventListener("close", renderFilterChip);
  document.addEventListener("keydown", (e) => {
    if (e.key !== "/" || e.ctrlKey || e.metaKey || e.altKey || document.querySelector("dialog[open]")) return;
    if (e.target.closest?.("input,textarea,select,[contenteditable]")) return;
    e.preventDefault(); openSearch();
  });
  $("previewClose").addEventListener("click", () => $("preview").close());
  // Visor PDF embebido: sus acciones de archivo van en su menú ⋮ y se ejecutan aquí.
  window.addEventListener("message", (e) => {
    const frame = $("previewFrame");
    if (e.origin !== location.origin || e.source !== frame.contentWindow || !e.data?.visorMenu) return;
    const a = e.data.visorMenu;
    if (a === "hello") {
      const items = ["full", "props", "versions", ...($("previewNewVer").hidden ? [] : ["newVersion"]), "download"];
      return e.source.postMessage({ visorMenuItems: items }, location.origin);
    }
    if (a === "props") toggleProps();
    else if (a === "versions") toggleVersions();
    else if (a === "newVersion") $("previewNewVer").click();
    else if (a === "download") $("previewDl").click();
    else if (a === "full") location.href = $("previewViewer").href;
  });
  $("previewVersionsBtn").addEventListener("click", toggleVersions);
  $("versionInput").addEventListener("change", (e) => uploadNewVersion(e.target.files[0]));
  $("previewPropsBtn").addEventListener("click", toggleProps);
  $("propsForm").addEventListener("submit", saveProps);
  $("descForm").addEventListener("submit", submitDescription);
  $("descCancel").addEventListener("click", () => $("descDlg").close());
  $("propsStatus").addEventListener("click", (e) => { if (e.target.id === "propsSubmit") submitForReview(); });
  $("propsRename").addEventListener("click", renameItem);
  $("propsDelete").addEventListener("click", deleteItem);
  $("versionsList").addEventListener("click", (e) => {
    const b = e.target.closest("[data-vid]");
    if (b) downloadVersion(b.dataset.vid, !!b.dataset.current);
  });
  $("preview").addEventListener("close", () => { setPreviewSrc("about:blank"); cerrarCad(); });
  $("preview").addEventListener("click", (e) => { if (e.target === $("preview")) $("preview").close(); });
  $("fileInput").addEventListener("change", (e) => { uploadFiles([...e.target.files]); e.target.value = ""; });
  $("photoInput").addEventListener("change", (e) => { uploadPhotos([...e.target.files], false); e.target.value = ""; });
  $("cameraInput").addEventListener("change", (e) => { uploadPhotos([...e.target.files], true); e.target.value = ""; });
  $("btnAdd").addEventListener("click", openAddMenu);
  document.addEventListener("paste", pasteSnip);
  $("addMenu").addEventListener("click", (e) => {
    const b = e.target.closest("[data-add]");
    if (b) addAction(b.dataset.add);
    else if (e.target === $("addMenu")) $("addMenu").close();
  });
  $("camShot").addEventListener("click", webcamShot);
  $("camClose").addEventListener("click", () => $("camDlg").close());
  $("camDlg").addEventListener("close", closeWebcam);
  $("btnIso").addEventListener("click", openIsoPanel);
  wireNotes();
  $("isoPanelClose").addEventListener("click", () => $("isoPanel").close());
  $("isoCreate").addEventListener("click", createIsoFolders);
  $("isoTplSel").addEventListener("change", () => { state.isoDraft = { plantilla: $("isoTplSel").value, opcionales: state.isoDraft?.opcionales || "" }; renderIsoTemplate(); renderIsoTree(); });
  $("isoTplOpt").addEventListener("change", () => {
    state.isoDraft = { plantilla: $("isoTplSel").value, opcionales: joinOptionals([...$("isoTplOpt").querySelectorAll("input:checked")].map((i) => i.value)) };
    renderIsoTemplate(); renderIsoTree();
  });
  $("isoTplSave").addEventListener("click", saveIsoTemplate);
  $("isoTplEdit").addEventListener("click", () => openTemplates(projectTemplateCode(iso, isoDraftProject())));
  $("tplClose").addEventListener("click", () => $("tplDlg").close());
  $("tplSel").addEventListener("change", () => selectTemplate($("tplSel").value));
  $("tplNew").addEventListener("click", newTemplate);
  $("tplForm").addEventListener("input", tplInput);
  $("tplForm").addEventListener("change", tplInput);
  $("tplForm").addEventListener("click", tplClick);
  $("tplForm").addEventListener("submit", saveTemplate);
  $("tplAddRoot").addEventListener("click", () => { tplEd.cur.estructura.push({ nombre: "Carpeta nueva" }); renderTplTree(true); });
  $("tplReset").addEventListener("click", () => removeTemplate(true));
  $("tplDel").addEventListener("click", () => removeTemplate(false));
  $("isoReview").addEventListener("click", runIsoReview);
  $("isoPermPreview").addEventListener("click", previewPermissions);
  $("isoPermApply").addEventListener("click", applyPermissionsPlan);
  $("btnCloseUploads").addEventListener("click", () => { $("uploads").hidden = true; $("uploadList").innerHTML = ""; });

  const dz = $("dropZone");
  let depth = 0;
  dz.addEventListener("dragenter", (e) => { e.preventDefault(); if (state.dragId || !can().upload) return; depth++; dz.classList.add("dragging"); });
  dz.addEventListener("dragleave", () => { if (--depth <= 0) { depth = 0; dz.classList.remove("dragging"); } });
  dz.addEventListener("dragover", (e) => e.preventDefault());
  dz.addEventListener("drop", (e) => {
    e.preventDefault(); depth = 0; dz.classList.remove("dragging");
    if (state.dragId) return; // arrastre interno: lo maneja wireMove()
    uploadFiles([...e.dataTransfer.files].filter((f) => f.size > 0 || f.type));
  });
}

// ---------- Sin conexión (tablet en obra) ----------
// "📥 Sin conexión" guarda archivos o carpetas completas en el equipo
// (/compartido/sin-conexion.js). La lista marca lo guardado (✓ En el equipo) y lo
// desactualizado (⟳ Copia anterior); con señal, las copias se ponen al día solas.
const driveId = () => state.lib?.drive?.id || "demo";
const offState = (it) => off.estado(state.offIx, driveId(), it);
function offTitle(it) {
  const e = state.offIx?.[it.isFolder ? "carpetas" : "archivos"][`${driveId()}:${it.id}`];
  return e ? `Guardado en el equipo el ${fmtDate(e.guardado)}${it.isFolder ? ` (${e.archivos} archivos)` : ""}` : "";
}
async function reloadOffIx() { state.offIx = await off.indice(); renderRows(); renderOfflineBar(); }

async function toggleOffline(id, item = null) {
  const it = item || state.items.find((i) => i.id === id);
  if (!it || !state.lib) return;
  if (offState(it)) {
    const msg = it.isFolder ? `¿Quitar del equipo la carpeta "${it.name}" y los archivos que se guardaron con ella?` : `¿Quitar "${it.name}" del equipo?`;
    if (!confirm(msg)) return;
    await off.quitar(driveId(), it.id);
    return toast(`${it.name}: ya no está en el equipo`);
  }
  if (!navigator.onLine) return toast("Sin conexión: para guardar en el equipo hace falta señal.");
  off.pedirPersistencia();
  if (it.isFolder) {
    const names = state.path.map((p) => p.name);
    if (names.at(-1) !== it.name) names.push(it.name);   // carpeta de la lista o la carpeta abierta
    return saveFolderOffline(it, [rootLabel(), ...names].join("/"));
  }
  try {
    toast(`Guardando ${it.name}…`);
    await off.guardarArchivo(state.lib, it, { ruta: [rootLabel(), ...state.path.map((p) => p.name)].join("/") });
    toast(`✓ ${it.name} quedó en el equipo`);
  } catch (e) { banner(`No se pudo guardar ${it.name}: ${e.message}`, true); }
}

async function saveFolderOffline(folder, ruta) {
  if (state.offJob) return toast("Ya se está guardando otra carpeta.");
  const job = state.offJob = { nombre: folder.name, hechos: 0, total: 0, actual: "", cancel: false };
  renderOfflineBar();
  try {
    const r = await off.guardarCarpeta(state.lib, folder, {
      ruta, cancelado: () => job.cancel,
      onProgress: (p) => { Object.assign(job, p); renderOfflineBar(); },
    });
    if (job.cancel) toast("Guardado cancelado.");
    else if (r.fallidos.length) banner(`Carpeta "${folder.name}" guardada, pero ${r.fallidos.length} archivo(s) fallaron: ${r.fallidos.map((f) => f.nombre).join(", ")}`, true);
    else toast(`✓ Carpeta "${folder.name}" en el equipo (${r.archivos} archivos)`);
  } catch (e) {
    banner(`No se pudo guardar la carpeta "${folder.name}": ${e.message}`, true);
  } finally { state.offJob = null; renderOfflineBar(); }
}

// Con señal: pone al día las copias desactualizadas de esta carpeta y, si la carpeta
// está guardada, baja también los archivos nuevos. En segundo plano y de a uno.
let refreshing = false;
async function refreshOfflineCopies() {
  if (refreshing || !navigator.onLine || state.offJob || !state.lib) return;
  if (!state.offIx) state.offIx = await off.indice();
  const ids = [state.lib.rootId, ...state.path.map((p) => p.id)];
  const folderSaved = off.carpetaGuardada(state.offIx, driveId(), ids);
  const todo = state.items.filter((it) => !it.isFolder && !it.queued &&
    (offState(it) === "desactualizado" || (folderSaved && !offState(it))));
  if (!todo.length) return;
  refreshing = true;
  try {
    for (const it of todo) {
      if (!navigator.onLine) break;
      try {
        await off.guardarArchivo(state.lib, it, { carpetaId: folderSaved?.itemId || null, ruta: [rootLabel(), ...state.path.map((p) => p.name)].join("/") });
      } catch (e) { console.warn("No se pudo actualizar la copia de", it.name, e.message); }
    }
  } finally { refreshing = false; }
}

// Vista previa sin red: imágenes y texto se muestran; el resto se ofrece para abrir con otra app.
async function previewOffline(it) {
  const blob = await off.abrirGuardado(driveId(), it.id).catch(() => null);
  if (!blob) {
    $("previewMsg").textContent = "Sin conexión: este archivo no está guardado en el equipo. Con señal, usa «Disponible sin conexión» para tenerlo en obra.";
    return;
  }
  if (/^(image\/|text\/)/.test(blob.type)) {
    setPreviewSrc(URL.createObjectURL(blob)).hidden = false; $("previewMsg").hidden = true;
  } else {
    $("previewMsg").textContent = "Sin conexión: la vista previa de este tipo de archivo necesita señal. Usa Descargar para abrir la copia del equipo con otra app.";
  }
}

// Barra de estado: sin conexión, progreso al guardar una carpeta, comentarios por enviar.
function renderOfflineBar() {
  const bar = $("offBar");
  if (!bar) return;
  const job = state.offJob, n = off.comentariosPendientes(), r = off.resumen(state.offIx);
  const folderIds = [state.lib?.rootId, ...state.path.map((p) => p.id)];
  const here = state.lib && off.carpetaGuardada(state.offIx, driveId(), folderIds);
  const parts = [];
  if (!navigator.onLine) parts.push(`<b>Sin conexión.</b> ${r.archivos ? `Puedes abrir lo marcado con ✓ (${r.archivos} archivo${r.archivos === 1 ? "" : "s"} en el equipo).` : "No hay archivos guardados en el equipo."}`);
  if (job) {
    const pct = job.total ? Math.round(job.hechos / job.total * 100) : 0;
    parts.push(`<span class="off-prog"><span>${ic("offline")} Guardando “${esc(job.nombre)}”: ${job.fase === "listando" ? "revisando carpetas…" : `${job.hechos} de ${job.total}`}</span>
      <progress max="100" value="${pct}"></progress><button type="button" class="btn ghost" data-offcancel>Cancelar</button></span>`);
  }
  if (n) parts.push(`<span>${ic("clock")} ${n} comentario${n === 1 ? "" : "s"} hecho${n === 1 ? "" : "s"} sin conexión ${navigator.onLine ? "se están enviando…" : "se enviarán al volver la señal."}</span>`);
  const q = myQueue(), qErr = q.filter((x) => x.error).length, qOk = q.length - qErr;
  if (state.subiendo) parts.push(`<span>${ic("upload")} Subiendo a SharePoint lo agregado sin señal: ${state.subiendo.hechos} de ${state.subiendo.total}…</span>`);
  else if (qOk) {
    const nc = q.filter((x) => !x.error && x.tipo === "carpeta").length, nf = qOk - nc;
    const what = [nc && `${nc} carpeta${nc === 1 ? "" : "s"}`, nf && `${nf} foto${nf === 1 ? "" : "s"}`].filter(Boolean).join(" y ");
    parts.push(`<span>${ic("clock")} ${what} por subir a SharePoint: ${navigator.onLine ? "se suben en un momento." : "se subirán solas al volver la señal."}</span>`);
  }
  if (qErr && !state.subiendo) parts.push(`<span>${ic("info")} ${qErr} elemento${qErr === 1 ? "" : "s"} agregado${qErr === 1 ? "" : "s"} sin señal no se pudo subir. <button type="button" class="btn ghost" data-qretry>Reintentar</button></span>`);
  bar.innerHTML = parts.map((p) => `<div>${p}</div>`).join("");
  bar.hidden = !parts.length;
  bar.classList.toggle("offline", !navigator.onLine);
  const b = $("btnOffline");
  if (b) {
    const cur = state.path.length ? { id: state.path.at(-1).id, isFolder: true } : null;
    const saved = cur && offState(cur);
    b.hidden = !cur;
    b.classList.toggle("on", !!saved);
    b.innerHTML = saved ? `${ic("check")}<span class="lbl"> Carpeta en el equipo</span>` : `${ic("offline")}<span class="lbl"> Guardar carpeta</span>`;
    b.title = saved ? "Esta carpeta está guardada en el equipo (toca para quitarla)"
      : here ? "Está dentro de una carpeta guardada en el equipo" : "Guardar esta carpeta completa para usarla sin conexión";
  }
  document.documentElement.classList.toggle("is-offline", !navigator.onLine);
}

function wireOffline() {
  off.indice().then((ix) => { state.offIx = ix; renderRows(); renderOfflineBar(); });
  off.alCambiar(reloadOffIx);
  $("offBar")?.addEventListener("click", async (e) => {
    if (e.target.closest("[data-offcancel]") && state.offJob) state.offJob.cancel = true;
    if (e.target.closest("[data-qretry]")) { await cola.reintentar(); syncQueue(); }
  });
  // Cola de carpetas y fotos agregadas sin señal.
  cola.alCambiar(reloadQueue);
  reloadQueue();
  // Por si Android no avisa el regreso de la señal: se revisa cada minuto mientras haya pendientes.
  setInterval(() => { if (navigator.onLine && myQueue().some((x) => !x.error)) syncQueue(); }, 60000);
  $("btnOffline")?.addEventListener("click", () => {
    const cur = state.path.at(-1);
    if (!cur) return;
    toggleOffline(cur.id, { id: cur.id, name: cur.name, isFolder: true });
  });
  window.addEventListener("online", async () => {
    renderOfflineBar();
    await syncQueue();
    await off.sincronizarComentarios().catch((e) => console.warn("Sincronizar comentarios:", e.message));
    renderOfflineBar();
    if (state.lib) load();
  });
  window.addEventListener("offline", () => { renderOfflineBar(); renderRows(); });
  window.addEventListener("storage", (e) => { if (e.key === "visor.pendientes") renderOfflineBar(); });
  // Si quedaron comentarios de una sesión sin señal, se envían al abrir el explorador.
  if (navigator.onLine && off.comentariosPendientes()) setTimeout(() => off.sincronizarComentarios().then(renderOfflineBar, () => {}), 3000);
}

// ---------- carpetas y fotos agregadas sin señal ----------
// Se guardan en el equipo (IndexedDB) y se suben a SharePoint al volver la conexión.
const myQueue = () => {
  const me = (state.account?.email || "").toLowerCase();
  return state.cola.filter((x) => !me || !x.usuario || x.usuario === me);
};
const folderKey = () => currentFolderId() || state.lib?.rootId || null;
// Elementos de la cola que van en la carpeta abierta, con forma de fila del explorador.
function queuedHere() {
  if (!state.lib) return [];
  const d = driveId(), here = folderKey();
  return myQueue().filter((x) => x.driveId === d && (x.parentId || null) === here).map((x) => ({
    id: x.id, name: x.nombre, isFolder: x.tipo === "carpeta", queued: true, error: x.error,
    size: x.tam, mimeType: x.mime, modified: x.creado, modifiedBy: x.autor,
    childCount: x.tipo === "carpeta" ? state.cola.filter((y) => y.parentId === x.id).length : null,
    version: "", status: "", revision: "", description: "", code: "", reviewer: "",
  }));
}
function queuedRow(it) {
  const name = it.isFolder ? `<button data-open="${esc(it.id)}">${esc(it.name)}</button>` : `<span class="qname">${esc(it.name)}</span>`;
  const badge = it.error
    ? `<span class="off-badge err" title="${esc(it.error)}">${ic("info")} No se pudo subir</span>`
    : `<span class="off-badge pend" title="Se agregó sin señal. Se sube a SharePoint al volver la conexión.">${ic("clock")} ${state.subiendo ? "Subiendo…" : "Por subir"}</span>`;
  const sub = [it.isFolder ? (it.childCount ? `${it.childCount} elemento${it.childCount === 1 ? "" : "s"}` : "") : fmtSize(it.size), fmtShort(it.modified)].filter(Boolean).join(" · ");
  const x = `<button class="more-btn q-del" data-qdel="${esc(it.id)}" aria-label="Descartar ${esc(it.name)}" title="Descartar (no se sube)">${ic("x")}</button>`;
  return `<tr data-id="${esc(it.id)}" class="queued"${it.isFolder ? ' data-folder="1"' : ""}>
    <td class="c-name"><div class="name-cell"><span class="ico">${fileIco(it)}</span><div class="nm">${name}${badge}<div class="sub">${it.error ? `<span class="q-err">${esc(it.error)}</span>` : ""}<span>${esc(sub)}</span></div></div>${x}</div></td>
    <td class="c-meta c-rev"></td>
    <td class="c-meta c-mod">${fmtShort(it.modified)}</td>
    <td class="c-meta c-desc"></td><td class="c-meta c-version"></td><td class="c-meta c-status"></td>
    <td class="c-meta c-by">${it.modifiedBy ? `<span class="who">${avatar(it.modifiedBy)}<span>${esc(it.modifiedBy)}</span></span>` : ""}</td>
    <td class="c-meta c-cmt"></td>
    <td class="c-more">${x}</td>
  </tr>`;
}
async function enqueue(tipo, nombre, blob = null) {
  try {
    off.pedirPersistencia(); // que Android no borre lo guardado si se llena el equipo
    await cola.agregar({ tipo, driveId: driveId(), parentId: folderKey(), nombre, blob,
      usuario: state.account?.email, autor: state.me?.name || state.account?.name || "", proyecto: state.project?.codigo || "" });
    toast(`${tipo === "carpeta" ? `Carpeta "${nombre}"` : nombre} quedó en el equipo: se sube a SharePoint al volver la señal.`);
  } catch (e) {
    banner(`No se pudo guardar "${nombre}" en el equipo: ${e.message}`, true);
  }
  await reloadQueue();
}
let queueTimer = null;
async function reloadQueue() {
  state.cola = await cola.todos();
  if (state.lib && !state.query && $("loading").hidden) {
    // Refresca las filas de la cola en la carpeta abierta sin volver a pedir la lista a SharePoint.
    state.items = [...state.items.filter((i) => !i.queued), ...queuedHere()];
    renderRows();
  }
  renderOfflineBar();
  clearTimeout(queueTimer);
  if (navigator.onLine && myQueue().some((x) => !x.error) && !state.subiendo) queueTimer = setTimeout(syncQueue, 800);
}
async function syncQueue() {
  if (!state.lib || state.subiendo || !navigator.onLine) return;
  if (!myQueue().some((x) => !x.error)) return;
  state.subiendo = { hechos: 0, total: myQueue().length };
  renderOfflineBar(); renderRows();
  let r;
  try {
    r = await cola.sincronizar(state.lib, {
      usuario: state.account?.email || "",
      onProgreso: (p) => { state.subiendo = p; renderOfflineBar(); },
      onSubido: (x, hecho) => { if (x.tipo !== "carpeta") track(ACCIONES.SUBIR, { id: hecho?.id, name: hecho?.name || x.nombre }); },
    });
  } catch (e) {
    console.warn("Subir lo agregado sin señal:", e.message);
  } finally {
    state.subiendo = null;
  }
  state.cola = await cola.todos();
  if (r?.subidos) {
    // La carpeta abierta puede ser una que se creó sin señal: pasa al id real de SharePoint.
    if (r.ids.size) {
      state.path = state.path.map((p) => ({ ...p, id: r.ids.get(p.id) || p.id }));
      state.tree?.reset(rootLabel());
    }
    toast(`✓ ${r.subidos} elemento${r.subidos === 1 ? "" : "s"} agregado${r.subidos === 1 ? "" : "s"} sin señal ya ${r.subidos === 1 ? "está" : "están"} en SharePoint.`);
    load();
  } else {
    state.items = [...state.items.filter((i) => !i.queued), ...(state.query ? [] : queuedHere())];
    renderRows(); renderOfflineBar();
  }
}

// ---------- notas (Agregar → Nota) ----------
// Hoja libre (nota-lienzo.js): texto donde se toca, lápiz, espacio en blanco y transcripción de reuniones
// en vivo. Se guarda como Word en la carpeta abierta (nota-word.js): NOTA_fecha_INI título.docx, sin pasar
// por la revisión del código ISO (como las fotos: es un registro, no un documento controlado). El Word
// lleva la hoja adentro, así que tocar el archivo en el explorador vuelve a abrir la nota para seguirla.
// Mientras se escribe, un borrador queda en el equipo (por si se corta la señal o se cierra la página).
const notes = { hoja: null, item: null, folderId: null, folderPath: [], sucia: false, guardando: null, borradorT: 0 };
const BORRADOR = "nota.borrador:";
const borradorKey = () => BORRADOR + (notes.item?.id || `nueva:${state.project?.codigo || ""}:${notes.folderId || "raiz"}`);
const leerBorrador = (k) => { try { return JSON.parse(localStorage.getItem(k) || "null"); } catch { return null; } };
function guardarBorrador() {
  if (!notes.hoja?.editable) return;
  try { localStorage.setItem(borradorKey(), JSON.stringify({ titulo: $("noteTitle").value, doc: notes.hoja.doc, trans: notes.hoja.trans, t: Date.now() })); }
  catch { /* sin espacio: sólo queda lo de la pantalla */ }
}
const borrarBorrador = () => { try { localStorage.removeItem(borradorKey()); } catch { /* nada */ } };

function setNoteState(txt, err = false) {
  const el = $("noteState");
  el.hidden = !txt; el.textContent = txt || ""; el.classList.toggle("err", err);
}
function renderNoteFoot() {
  const donde = [rootLabel(), ...notes.folderPath.map((p) => p.name)].join(" / ");
  $("noteFoot").textContent = (notes.item ? `${notes.item.name} · ` : "Se guardará como Word en ") + donde
    + " · No anotes montos ni precios aquí: los datos de dinero van en Centros de costo.";
}
function noteChanged() {
  if (!notes.hoja?.editable) return;
  notes.sucia = true;
  setNoteState("Sin guardar");
  clearTimeout(notes.borradorT);
  notes.borradorT = setTimeout(guardarBorrador, 800);
}

// item = archivo NOTA_….docx del explorador (null = nota nueva en la carpeta abierta).
async function openNote(item = null) {
  if (state.query && !item) { toast("Cierra la búsqueda para agregar en una carpeta."); return; }
  const editable = !!can().upload;
  notes.item = item; notes.sucia = false;
  notes.folderId = item ? (item.parentId || currentFolderId()) : currentFolderId();
  notes.folderPath = [...state.path];
  let titulo = "", doc = docVacio(), trans = [];
  if (item) {
    banner("");
    toast("Abriendo la nota…");
    try {
      const datos = await leerNotaDocx(new Uint8Array(await (await state.lib.fileBlob(item.id)).arrayBuffer()));
      if (!datos) { toast("Este Word no tiene la hoja de la nota (se creó o cambió fuera de la plataforma). Se abre como documento."); return previewFile(item.id); }
      ({ titulo, doc, trans } = datos);
    } catch (e) {
      banner("No se pudo abrir la nota: " + (e.offline || !navigator.onLine ? "sin conexión." : e.message), true);
      return;
    }
  }
  const b = editable && leerBorrador(borradorKey());
  const recuperar = b && (!item || b.t > new Date(item.modified || 0).getTime());
  if (recuperar) ({ titulo, doc, trans } = b);
  $("noteTitle").value = titulo || (item ? item.name.replace(/^NOTA_\S+\s?/, "").replace(/\.docx$/i, "") : "");
  $("noteTitle").readOnly = !editable;
  $("noteSave").hidden = !editable;
  $("notesDlg").showModal();
  notes.hoja = new NotaLienzo($("noteHost"), { editable, onCambio: noteChanged, onError: (m) => toast(m),
    teams: DEMO ? null : (scopes) => state.auth.getToken(scopes) });
  notes.hoja.cargar(doc, trans);
  renderNoteFoot();
  if (recuperar) { notes.sucia = true; setNoteState("Borrador recuperado, sin guardar"); }
  else setNoteState(editable ? (item ? "" : "Nueva") : "Sólo lectura");
  if (item) track(ACCIONES.VER, item);
}

// Genera el Word y lo sube: nota nueva = archivo nuevo en la carpeta; nota existente = versión nueva.
async function saveNote() {
  if (notes.guardando) return notes.guardando;
  const hoja = notes.hoja;
  if (!hoja?.editable) return true;
  if (!notes.item && notaVacia(hoja.doc, hoja.trans) && !$("noteTitle").value.trim()) { notes.sucia = false; return true; }
  document.activeElement?.closest?.(".nl-tx")?.blur();
  const btn = $("noteSave");
  btn.disabled = true; setNoteState("Guardando…");
  notes.guardando = (async () => {
    const fecha = new Date();
    const bytes = await notaADocx({ titulo: $("noteTitle").value, doc: hoja.doc, trans: hoja.trans, autor: state.account?.name || state.account?.email || "",
      proyecto: state.project?.codigo || "", fecha }, rasterizarCanvas((tr) => curvaNota(desempaquetar(tr.p))));
    if (notes.item) {
      const file = new File([bytes], notes.item.name, { type: DOCX_MIME });
      await state.lib.uploadVersion(notes.item.id, file);
      track(ACCIONES.MODIFICAR, notes.item);
    } else {
      const ini = initialsOf(state.me?.name || state.account?.name, state.me?.email || state.account?.email);
      const file = new File([bytes], nombreNota(fecha, ini, tituloNota($("noteTitle").value, hoja.doc, fecha)), { type: DOCX_MIME });
      const viejo = borradorKey();
      const r = await state.lib.upload(notes.folderId, file);
      notes.item = { id: r.id, name: r.name || file.name, modified: new Date().toISOString() };
      try { localStorage.removeItem(viejo); } catch { /* nada */ }
      track(ACCIONES.SUBIR, notes.item);
    }
  })();
  try {
    await notes.guardando;
    notes.sucia = false; borrarBorrador();
    setNoteState("Guardado en la carpeta"); renderNoteFoot();
    return true;
  } catch (e) {
    const sin = e.offline || !navigator.onLine;
    guardarBorrador();
    setNoteState(sin ? "Sin señal: guardada en este equipo" : "No se guardó", true);
    toast(sin ? "Sin señal: la nota quedó guardada en este equipo. Ábrela de nuevo con señal y toca Guardar."
      : "No se pudo guardar la nota: " + e.message);
    return false;
  } finally {
    notes.guardando = null; btn.disabled = false;
  }
}

// Cierra la nota guardando antes los cambios. Si no se pudo, el borrador queda en el equipo.
async function closeNote() {
  notes.hoja?.tr?.detener();
  if (notes.sucia && notes.hoja?.editable) {
    const ok = await saveNote();
    if (!ok && !confirm("La nota no se pudo subir a SharePoint. Quedó un borrador en este equipo. ¿Cerrar igual?")) return;
  }
  clearTimeout(notes.borradorT);
  const habia = !!notes.item && notes.hoja?.editable;
  notes.hoja?.destruir(); notes.hoja = null;
  $("notesDlg").close();
  if (habia && notes.folderId === currentFolderId()) load();
}

function wireNotes() {
  $("notesBack").addEventListener("click", closeNote);
  $("noteSave").addEventListener("click", saveNote);
  $("noteTitle").addEventListener("input", noteChanged);
  $("noteTitle").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); e.target.blur(); } });
  // Esc / botón Atrás: cierra la nota guardando.
  $("notesDlg").addEventListener("cancel", (e) => { e.preventDefault(); closeNote(); });
  $("notesDlg").addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s" && notes.hoja) { e.preventDefault(); saveNote(); }
  });
  // Al cerrar la pestaña con cambios sin subir: el borrador ya está en el equipo, pero el navegador avisa.
  addEventListener("beforeunload", (e) => { if (notes.sucia) { guardarBorrador(); e.preventDefault(); e.returnValue = ""; } });
}

function restorePathFromHash() {
  const h = location.hash.slice(1);
  if (!h) return [];
  return h.split("/").map((seg) => {
    const i = seg.indexOf(":");
    return { id: cola.idReal(seg.slice(0, i)), name: decodeURIComponent(seg.slice(i + 1)) };
  }).filter((p) => p.id);
}

async function main() {
  wire();
  wireOffline();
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
    state.roles = new MockRoleRegistry(DEMO_USERS);
    state.activity = new MockActivity(DEMO_USERS);
    state.shares = new MockCompartidos();
  } else {
    state.regLib = new GraphLibrary(state.auth); // sólo para llamadas de las listas
    const api = (u, o) => state.regLib.api(u, o);
    state.registry = new ProjectRegistry(api);
    state.roles = new RoleRegistry(api);
    state.activity = new ActivityLog(api);
    const cc = compartidosConfig(), spCopias = new SharePointPermissions(state.auth, `https://${cc.hostname}${cc.sitio}`);
    state.shares = new Compartidos(state.regLib, { cfg: cc, purgar: async (drive, id) => {
      const s = await state.regLib.fresco(`/drives/${drive}/items/${id}?$select=sharepointIds`);
      await spCopias.borrarVersiones(s.sharepointIds.listItemUniqueId);
    } });
  }
  $("siteName").textContent = "Cargando proyectos…";
  // En demo, ?como=<correo> elige el usuario simulado (por defecto el administrador).
  const demoUser = DEMO && (DEMO_USERS.find((u) => u.correo === new URLSearchParams(location.search).get("como")) || DEMO_USERS[0]);
  state.account = DEMO ? { email: demoUser.correo, name: demoUser.nombre } : { email: acc.username, name: acc.name };
  state.tplStore = DEMO ? new MockTemplateStore() : new TemplateStore((u, o) => state.regLib.api(u, o));
  const [projects, who, stored] = await Promise.all([state.registry.load(), state.roles.whoAmI(state.account), state.tplStore.load()]);
  state.allProjects = projects; state.me = who.user; state.users = who.users;
  applyStoredTemplates(stored);
  syncClients();
  state.me = conProyectosCreados(state.me, state.allProjects);
  state.projects = visibleProjects(state.me, state.allProjects);
  if (DEMO) setupActAs();
  const saved = savedProjectCode();
  state.project = saved === ALL && wholeLibraryAllowed() ? null
    : state.projects.find((p) => p.codigo === saved) || state.projects[0] || null;
  useProjectStructure(iso, state.project);
  renderProjectSelect();
  applyPermissions();
  loadRequests().then(() => renderRows());
  // La administración de usuarios ahora es una página propia (/usuarios/).
  $("btnUsers").addEventListener("click", () => { location.href = "/usuarios/" + (DEMO ? "?demo=1" : ""); });
  $("usersClose").addEventListener("click", () => $("usersDlg").close());
  $("userForm").addEventListener("submit", saveUserForm);
  $("userForm").elements.rol.addEventListener("change", () => renderUserProjects([...$("userForm").querySelectorAll("input[name=proyectos]:checked")].map((i) => i.value)));
  $("userCancel").addEventListener("click", () => resetUserForm());
  $("usersDlg").addEventListener("click", usersDlgClick);
  $("btnRequests").addEventListener("click", openRequests);
  $("reqClose").addEventListener("click", () => $("requestsDlg").close());
  $("requestsDlg").addEventListener("click", requestsClick);
  $("btnShared").addEventListener("click", openShared);
  $("sharedClose").addEventListener("click", () => $("sharedDlg").close());
  $("sharedDlg").addEventListener("click", sharedClick);
  $("shareForm").addEventListener("submit", submitShare);
  $("shareForm").addEventListener("input", () => { $("shareMsg").hidden = true; });
  $("shareCancel").addEventListener("click", () => $("shareDlg").close());
  $("shareClose").addEventListener("click", () => $("shareDlg").close());
  $("shareCopy").addEventListener("click", async () => {
    try { await navigator.clipboard.writeText($("shareUrl").value); toast("Enlace copiado."); }
    catch { $("shareUrl").select(); }
  });
  $("projectSelect").addEventListener("change", (e) => switchProject(e.target.value));
  $("btnProjects").addEventListener("click", openProjects);
  $("projClose").addEventListener("click", () => $("projectsDlg").close());
  $("projForm").addEventListener("submit", saveProjectForm);
  $("projForm").elements.plantilla.addEventListener("change", renderProjTemplateDesc);
  $("projForm").elements.cliente.addEventListener("change", () => { renderClientFields(); if ($("projForm").elements.cliente.value === NEW_CLIENT) $("projForm").elements.clienteNuevo.focus(); });
  $("projForm").elements.clienteNuevo.addEventListener("input", (e) => {
    const ini = $("projForm").elements.iniciales;
    if (!ini.dataset.touched) ini.value = suggestInitials(e.target.value);
    renderClientFields();
  });
  $("projForm").elements.iniciales.addEventListener("input", (e) => {
    e.target.dataset.touched = e.target.value ? "1" : "";
    e.target.value = e.target.value.toUpperCase().replace(/[^A-Z]/g, "").slice(0, 2);
    renderClientFields();
  });
  $("projCancel").addEventListener("click", () => resetProjectForm());
  $("projectsDlg").addEventListener("click", projectsDlgClick);
  if (!state.project && !wholeLibraryAllowed()) { noProjects(); return; }
  try {
    await connectProject();
  } catch (e) {
    $("siteName").textContent = "Error de conexión";
    banner("No se pudo abrir el proyecto: " + e.message, true);
    renderBreadcrumb();
    return;
  }
  state.path = restorePathFromHash();
  navInit();
  load();
  if (navigator.onLine) setTimeout(syncQueue, 1500); // lo que quedó por subir de una sesión sin señal
  asignarCreadores();
  setTimeout(() => syncShared(), 3000);
  // Enlaces antiguos (?usuarios=1) llevan a la página de Gestión de usuarios.
  if (new URLSearchParams(location.search).has("usuarios") && permissions(state.me, null).manageUsers) {
    location.replace("/usuarios/" + (DEMO ? "?demo=1" : ""));
    return;
  }
}

// Modo demo: cambiar de usuario para ver cada rol.
function setupActAs() {
  const sel = $("actAs");
  sel.innerHTML = DEMO_USERS.map((u) => `<option value="${esc(u.correo)}">${esc(u.nombre)} (${esc(u.rol)})</option>`).join("");
  $("actAsWrap").hidden = false;
  sel.value = state.account.email;
  $("userName").textContent = "";
  sel.addEventListener("change", async () => {
    const u = state.users.find((x) => x.correo === sel.value) || DEMO_USERS.find((x) => x.correo === sel.value);
    state.account = { email: u.correo, name: u.nombre };
    if ($("preview").open) $("preview").close();
    await refreshMe();
    if (!state.project) {
      if (state.projects.length) return switchProject(state.projects[0].codigo);
      if (!wholeLibraryAllowed()) return noProjects();
    }
    load();
  });
}

main();
