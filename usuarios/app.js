// Gestión de usuarios: lista de usuarios con su rol, proyectos asignados y métricas de actividad
// (documentos subidos, modificados y vistos en los últimos 7 o 30 días). Sólo administradores.
//
// Datos:
//   usuarios     lista "UsuariosPlataforma"    (/sharepoint/roles.js, RoleRegistry)
//   proyectos    lista "Proyectos" + /config   (/sharepoint/proyectos.js, ProjectRegistry)
//   actividad    lista "ActividadDocumentos"   (/sharepoint/actividad.js, ActivityLog; la escribe Gestión documental)
//   cotizaciones lista "CotizacionesEquipo" del sitio Cotizaciones (/cotizaciones/datos.js, CotStore):
//                quién puede cotizar, sus clientes asignados y su teléfono para la oferta.
// Las listas de usuarios, proyectos, solicitudes y actividad viven en el sitio de ADMINISTRACIÓN
// (/config/sitio-admin.js). El panel "Sitio de administración" las crea, copia los datos del sitio
// anterior (Tovaku) y las protege con permisos propios (/sharepoint/sitio-admin.js, AdminSite).
// Modo demo: ?demo=1 (datos simulados).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary, MockLibrary } from "/sharepoint/graph.js";
import { ProjectRegistry, MockProjectRegistry } from "/sharepoint/proyectos.js";
import { ROLES, ROLE_LIST, ROLE_INFO, RoleRegistry, MockRoleRegistry, DEMO_USERS, permissions, sameCode } from "/sharepoint/roles.js";
import { ActivityLog, MockActivity, PERIODOS, desdePeriodo, resumirActividad, totales } from "/sharepoint/actividad.js";
import { CotStore, MockCotStore, cotConfig, ROLES_COTIZAN, ACCESO_INFO } from "/cotizaciones/datos.js";
import { datosDemo } from "/cotizaciones/demo.js";
import { AdminSite, MockAdminSite } from "/sharepoint/sitio-admin.js";

const $ = (id) => document.getElementById(id);
const DEMO = new URLSearchParams(location.search).has("demo");
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const num = new Intl.NumberFormat("es-CL");
const fechaCorta = new Intl.DateTimeFormat("es-CL", { day: "numeric", month: "short" });
const DEMO_PROJECTS = [
  { codigo: "PRY01", nombre: "Planta de bombeo Norte", carpeta: "Proyectos/PRY01" },
  { codigo: "PRY02", nombre: "Ampliación subestación", carpeta: "Proyectos/PRY02" },
  { codigo: "GEN", nombre: "General / corporativo", carpeta: "General", archivo: true },
];

const state = {
  auth: null, roles: null, registry: null, activity: null, admin: null, sitio: null,
  me: null, users: [], projects: [], events: [], actStatus: "unknown",
  periodo: "semana", sort: { key: "nombre", desc: false },
  // Cotizaciones: status "cargando" | "ok" | "missing" | "error"
  cot: { store: null, status: "cargando", error: "", equipo: [], clientes: [] },
};

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const iniciales = (n) => { const p = String(n || "").trim().split(/\s+/); return ((p[0]?.[0] || "") + (p.length > 1 ? p.at(-1)[0] : "")).toUpperCase() || "?"; };
const projName = (c) => state.projects.find((p) => sameCode(p.codigo, c))?.nombre || c;
const hace = (iso) => {
  if (!iso) return "—";
  const d = Math.floor((Date.now() - new Date(iso).getTime()) / 86400000);
  return d <= 0 ? "Hoy" : d === 1 ? "Ayer" : d < 7 ? `Hace ${d} días` : fechaCorta.format(new Date(iso));
};
const mail = (s) => String(s || "").trim().toLowerCase();
const filaCot = (correo) => state.cot.equipo.find((e) => mail(e.correo) === mail(correo));
const cliNombre = (id) => state.cot.clientes.find((c) => c.id === id)?.nombre || "cliente eliminado";
// Texto corto del acceso a Cotizaciones para la tabla ("" = sin acceso).
function etiquetaCot(u) {
  if (state.cot.status !== "ok") return "";
  if (u.rol === ROLES.ADMIN) return "Cotizaciones: todo";
  const f = filaCot(u.correo);
  if (!f || !ROLES_COTIZAN.includes(u.rol)) return "";
  const n = f.clientes.length;
  return n ? `Cotiza · ${n === 1 ? cliNombre(f.clientes[0]) : `${n} clientes`}` : u.rol === ROLES.JEFE ? "Cotiza · todos los clientes" : "Cotiza · sin clientes";
}
// Avisa a Gestión documental que actualice los grupos de SharePoint de cada proyecto al abrirlo.
const marcarCambio = () => { try { localStorage.setItem("absolute.usuariosCambiados", String(Date.now())); } catch {} };

// ---------- datos ----------
function resumen() {
  return resumirActividad(state.events, { desde: desdePeriodo(state.periodo), proyecto: $("fProy").value || null });
}

function filas() {
  const q = $("q").value.trim().toLowerCase(), rol = $("fRol").value, proy = $("fProy").value;
  const r = resumen();
  const vacio = { subidos: 0, modificados: 0, vistos: 0, documentos: 0, ultima: null };
  let list = state.users.map((u) => ({ ...u, ...vacio, ...(r.get(String(u.correo).toLowerCase()) || {}) }))
    .filter((u) => !q || `${u.nombre} ${u.correo}`.toLowerCase().includes(q))
    .filter((u) => !rol || u.rol === rol)
    .filter((u) => !proy || u.rol === ROLES.ADMIN || u.proyectos.some((c) => sameCode(c, proy)));
  const { key, desc } = state.sort;
  const val = (u) => key === "rol" ? ROLE_LIST.indexOf(u.rol) : key === "ultima" ? (u.ultima || "") : u[key];
  list.sort((a, b) => {
    const x = val(a), y = val(b);
    const c = typeof x === "number" ? x - y : String(x).localeCompare(String(y), "es");
    return (desc ? -c : c) || a.nombre.localeCompare(b.nombre, "es");
  });
  return { list, r };
}

// ---------- vista ----------
function render() {
  const { list, r } = filas();
  const t = totales(r);
  const sinRegistro = state.actStatus !== "ok";
  const kpi = (n, txt, sub = "") => `<div class="kpi"><div class="kpi-n">${sinRegistro && sub !== "usuarios" ? "—" : num.format(n)}</div><div class="kpi-t">${esc(txt)}</div></div>`;
  $("kpis").innerHTML = [
    kpi(state.users.length, "Usuarios registrados", "usuarios"),
    kpi(t.activos, "Usuarios con actividad"),
    kpi(t.subidos, "Documentos subidos"),
    kpi(t.modificados, "Documentos modificados"),
    kpi(t.vistos, "Documentos vistos"),
  ].join("");
  $("count").textContent = `${list.length} de ${state.users.length} usuario${state.users.length === 1 ? "" : "s"}`;
  const m = (n) => sinRegistro ? '<span class="muted">—</span>' : n ? num.format(n) : '<span class="muted">0</span>';
  $("rows").innerHTML = list.map((u) => {
    const proys = u.rol === ROLES.ADMIN ? '<span class="chip all">Todos los proyectos</span>'
      : u.proyectos.length ? u.proyectos.map((c) => `<span class="chip" title="${esc(projName(c))}">${esc(c)}<span class="chip-name"> · ${esc(projName(c))}</span></span>`).join("")
      : '<span class="muted">Sin proyectos</span>';
    return `<tr>
      <td class="c-user"><div class="c-user-in"><span class="avatar" aria-hidden="true">${esc(iniciales(u.nombre))}</span>
        <span class="who"><b>${esc(u.nombre)}</b><span class="muted">${esc(u.correo)}</span></span></div></td>
      <td class="c-rol"><span class="role" data-role="${esc(u.rol)}">${esc(u.rol)}</span>${etiquetaCot(u) ? `<span class="cot-tag" title="Acceso a Cotizaciones">${ic("file")}${esc(etiquetaCot(u))}</span>` : ""}</td>
      <td class="c-proy"><div class="chips">${proys}</div></td>
      <td class="num" data-label="Subidos">${m(u.subidos)}</td>
      <td class="num" data-label="Modificados">${m(u.modificados)}</td>
      <td class="num" data-label="Vistos">${m(u.vistos)}</td>
      <td class="c-last" data-label="Última actividad">${sinRegistro ? '<span class="muted">—</span>' : esc(hace(u.ultima))}</td>
      <td class="c-act"><button class="btn ghost sm" type="button" data-edit="${esc(u.id)}">${ic("pencil")}<span class="lbl"> Editar</span></button></td>
    </tr>`;
  }).join("");
  $("empty").hidden = !!list.length;
  document.querySelectorAll(".users th[data-sort]").forEach((th) => {
    th.setAttribute("aria-sort", th.dataset.sort === state.sort.key ? (state.sort.desc ? "descending" : "ascending") : "none");
  });
  document.querySelectorAll(".seg [data-periodo]").forEach((b) => b.setAttribute("aria-checked", String(b.dataset.periodo === state.periodo)));
}

function renderSetup() {
  const reg = state.roles, partes = [];
  const faltan = [reg.users, reg.requests].filter((l) => l.status === "missing").map((l) => `<b>${esc(l.name)}</b>`);
  if (hayDatosViejos()) partes.push(`<div class="setup-row"><div><b>Las listas de la plataforma se mudan al sitio de administración.</b> Copia los datos del sitio anterior en el panel <b>Sitio de administración</b>, más abajo.</div></div>`);
  else if (faltan.length) partes.push(`<div class="setup-row"><div><b>Faltan las listas de usuarios.</b> Crea ${faltan.join(" y ")} en ${esc(reg.location)} (hace falta ser propietario del sitio).</div>
    <button class="btn primary" type="button" data-setup="listas">Crear listas</button></div>`);
  else if (reg.users.status === "error") partes.push(`<div class="setup-row err">No se pudo leer la lista de usuarios: ${esc(reg.users.error || "error desconocido")}</div>`);
  if (state.me.provisional && reg.ready) partes.push(`<div class="setup-row"><div>Todavía no hay administradores registrados; entras como administrador provisional.</div>
    <button class="btn primary" type="button" data-setup="yo">Registrarme como administrador</button></div>`);
  if (state.actStatus === "missing" && !hayDatosViejos()) partes.push(`<div class="setup-row"><div><b>Las métricas de actividad aún no están activas.</b> Desde que actives el registro, Gestión documental anotará cada documento subido, modificado o abierto en la lista <b>${esc(state.activity.name)}</b>.</div>
    <button class="btn primary" type="button" data-setup="actividad">Activar registro</button></div>`);
  else if (state.actStatus === "error") partes.push(`<div class="setup-row err">No se pudo leer el registro de actividad.</div>`);
  $("setup").innerHTML = partes.join(""); $("setup").hidden = !partes.length;
  $("actNote").hidden = state.actStatus === "ok";
  $("actNote").textContent = "Las cifras aparecerán cuando el registro de actividad esté activo.";
}

// ---------- sitio de administración ----------
const hayDatosViejos = () => !!state.sitio?.some((r) => r.nueva !== "ok" && r.anterior === "ok" && r.filasAnterior > 0);

async function cargarSitio() {
  try { state.sitio = await state.admin.estado(); }
  catch (e) { state.sitio = null; $("sitioMsg").className = "note err"; $("sitioMsg").textContent = "No se pudo revisar el sitio de administración: " + e.message; }
  renderSitio(); renderSetup();
}

function renderSitio() {
  const box = $("sitio"), est = state.sitio || [];
  box.hidden = false;
  const cfg = state.admin.cfg;
  $("sitioUrl").textContent = state.admin.location;
  $("sitioViejoTh").textContent = cfg.sitioAnterior ? `Sitio anterior (${cfg.sitioAnterior})` : "Sitio anterior";
  const celda = (st, extra = "") => st === "ok" ? `<span class="ok">✓ Lista creada${extra}</span>` : st === "missing" ? '<span class="falta">No existe</span>'
    : st === "error" ? '<span class="err">Sin acceso o error</span>' : '<span class="falta">—</span>';
  $("sitioRows").innerHTML = est.map((r) => `<tr><td><b>${esc(r.nombre)}</b><div class="muted">${esc(r.texto)}</div></td>
    <td>${celda(r.nueva)}${r.error ? `<div class="muted">${esc(r.error)}</div>` : ""}</td>
    <td>${r.anterior === "ok" ? `${num.format(r.filasAnterior)} fila${r.filasAnterior === 1 ? "" : "s"}` : celda(r.anterior)}</td></tr>`).join("");
  const faltan = est.filter((r) => r.nueva === "missing").length;
  const conDatos = est.some((r) => r.anterior === "ok" && r.filasAnterior > 0);
  const todas = est.length && est.every((r) => r.nueva === "ok");
  $("sitioResumen").textContent = todas ? "· listas creadas" : faltan ? `· faltan ${faltan} lista${faltan === 1 ? "" : "s"}` : "";
  const b = [];
  if (conDatos) b.push(`<button class="btn${todas ? "" : " primary"}" type="button" data-sitio="migrar">Copiar datos desde ${esc(cfg.sitioAnterior || "el sitio anterior")}</button>`);
  if (faltan) b.push(`<button class="btn${conDatos ? "" : " primary"}" type="button" data-sitio="crear">Crear listas vacías</button>`);
  if (todas) b.push(`<button class="btn primary" type="button" data-sitio="proteger">Proteger listas</button>`);
  b.push(`<p class="note ayuda">${[
    conDatos ? "Copiar crea las listas que falten y agrega las filas que aún no estén; se puede repetir sin duplicar. No borra nada del sitio anterior: cuando revises que todo está bien, borra allá las listas antiguas a mano." : "",
    todas ? `Proteger deja a cada lista con permisos propios: todos los usuarios registrados (grupo «${esc(cfg.grupos.usuarios)}») leen usuarios y proyectos y crean solicitudes; en la actividad cada uno sólo ve lo suyo; sólo los administradores (grupo «${esc(cfg.grupos.administradores)}») y los propietarios del sitio editan. Hace falta ser propietario del sitio. Los grupos se actualizan solos al guardar usuarios.` : "",
  ].filter(Boolean).join(" ")}</p>`);
  $("sitioAcciones").innerHTML = b.join("");
  box.open = box.open || !todas || conDatos;
}

async function sitioClick(e) {
  const b = e.target.closest("[data-sitio]");
  if (!b) return;
  const msg = $("sitioMsg"), accion = b.dataset.sitio;
  $("sitioAcciones").querySelectorAll("button").forEach((x) => { x.disabled = true; });
  msg.className = "note";
  try {
    if (accion === "crear") { msg.textContent = "Creando listas…"; await state.admin.crearListas(); msg.textContent = "Listas creadas en el sitio de administración."; }
    if (accion === "migrar") {
      msg.textContent = "Copiando…";
      const r = await state.admin.migrar(({ lista, hechas, total }) => { msg.textContent = `Copiando ${lista}: ${hechas} de ${total}…`; });
      const tot = Object.values(r).reduce((a, x) => a + x.copiadas, 0), ya = Object.values(r).reduce((a, x) => a + x.yaEstaban, 0);
      msg.textContent = `Listo: ${num.format(tot)} fila${tot === 1 ? "" : "s"} copiada${tot === 1 ? "" : "s"}${ya ? ` (${num.format(ya)} ya estaban)` : ""}. Ahora pulsa «Proteger listas».`;
    }
    if (accion === "proteger") {
      msg.textContent = "Aplicando permisos…";
      const r = await state.admin.proteger(state.users);
      const n = Object.values(r.grupos)[0]?.added?.length || 0;
      msg.textContent = `Listas protegidas: ${r.listas.join(", ")}. ${n ? `${n} usuario${n === 1 ? "" : "s"} agregado${n === 1 ? "" : "s"} a los grupos.` : "Los grupos ya estaban al día."}`;
    }
    await Promise.all([reloadUsers(), state.registry.load().then((p) => { state.projects = p; }).catch(() => {})]);
    await loadActivity();
    await cargarSitio();
  } catch (err) {
    msg.className = "note err"; msg.textContent = err.message;
    $("sitioAcciones").querySelectorAll("button").forEach((x) => { x.disabled = false; });
  }
}

// ---------- formulario ----------
function renderProjChecks(sel = []) {
  const f = $("userForm"), rol = f.elements.rol.value;
  $("projBox").hidden = rol === ROLES.ADMIN;
  $("projBox").querySelector("legend").textContent = rol === ROLES.JEFE ? "Proyectos que lleva" : "Proyectos asignados";
  $("rolInfo").textContent = ROLE_INFO[rol] || "";
  $("projList").innerHTML = state.projects.length ? state.projects.map((p) => `<label class="check">
      <input type="checkbox" name="proyectos" value="${esc(p.codigo)}"${sel.some((c) => sameCode(c, p.codigo)) ? " checked" : ""}>
      <span><b>${esc(p.codigo)}</b> ${esc(p.nombre)}</span></label>`).join("")
    : '<span class="muted">No hay proyectos. Créalos en Gestión documental › Proyectos.</span>';
}

// Sección Cotizaciones del formulario: acceso (Ingeniero y Jefe; el administrador siempre lo tiene),
// clientes asignados y teléfono que sale en la oferta.
function renderCot(sel = null) {
  const f = $("userForm"), rol = f.elements.rol.value, c = state.cot;
  const admin = rol === ROLES.ADMIN, puede = ROLES_COTIZAN.includes(rol);
  const chk = f.elements.cotAcceso;
  $("cotAccLbl").hidden = !puede;
  if (c.status !== "ok") {
    chk.disabled = true; $("cotDet").hidden = true;
    $("cotInfo").textContent = c.status === "cargando" ? "Cargando…"
      : c.status === "missing" ? "Las listas de Cotizaciones aún no existen: créalas desde la app Cotizaciones (botón Crear listas) y vuelve aquí."
      : `No se pudo leer el equipo de Cotizaciones: ${c.error}`;
    return;
  }
  chk.disabled = false;
  if (!puede && !admin) { $("cotInfo").textContent = `El rol ${rol} no tiene acceso a Cotizaciones.`; $("cotDet").hidden = true; return; }
  const on = admin || chk.checked;
  $("cotInfo").textContent = !on ? "Sin acceso: no verá la aplicación Cotizaciones." : ACCESO_INFO[rol];
  $("cotDet").hidden = !on;
  $("cotClientes").parentElement.querySelector(".sub-legend").hidden = admin;
  $("cotClientes").hidden = admin;
  $("cotCliLeg").textContent = rol === ROLES.JEFE ? "Clientes asignados (ninguno = todos)" : "Clientes asignados";
  const marcados = sel ?? [...f.querySelectorAll("input[name=cotClientes]:checked")].map((i) => i.value);
  const lista = c.clientes.filter((x) => x.id);
  $("cotClientes").innerHTML = lista.length ? lista.map((x) => `<label class="check">
      <input type="checkbox" name="cotClientes" value="${esc(x.id)}"${marcados.includes(x.id) ? " checked" : ""}>
      <span><b>${esc(x.nombre)}</b>${x.iniciales ? ` <span class="muted">${esc(x.iniciales)}</span>` : ""}</span></label>`).join("")
    : '<span class="muted">Aún no hay clientes guardados. Créalos en Cotizaciones › Clientes.</span>';
}

function openForm(u = null) {
  const f = $("userForm");
  f.reset();
  f.elements.id.value = u?.id || "";
  f.elements.nombre.value = u?.nombre || ""; f.elements.correo.value = u?.correo || "";
  f.elements.rol.value = u?.rol || ROLES.INGENIERO;
  $("dlgTitle").textContent = u ? `Editar a ${u.nombre}` : "Agregar usuario";
  $("btnRemove").hidden = !u;
  $("formMsg").textContent = ""; $("formMsg").className = "note";
  renderProjChecks(u?.proyectos || []);
  const fc = u ? filaCot(u.correo) : null;
  f.elements.cotAcceso.checked = !!fc;
  f.elements.cotTel.value = fc?.telefono || "";
  renderCot(fc?.clientes || []);
  $("userDlg").showModal();
}

async function save(e) {
  e.preventDefault();
  const f = $("userForm"), msg = $("formMsg");
  const data = { id: f.elements.id.value || undefined, nombre: f.elements.nombre.value, correo: f.elements.correo.value, rol: f.elements.rol.value,
    proyectos: [...f.querySelectorAll("input[name=proyectos]:checked")].map((i) => i.value) };
  const cot = datosCot(data);
  if (cot?.error) { msg.className = "note err"; msg.textContent = cot.error; return; }
  msg.className = "note"; msg.textContent = "Guardando…";
  try {
    const u = await state.roles.saveUser(data, state.users);
    marcarCambio();
    if (cot) await guardarCot(cot, data);
    await reloadUsers();
    state.admin.sincronizarSiProtegido(state.users);
    $("userDlg").close();
    toast(`Guardado: ${u.nombre} (${u.rol})`);
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
}

// Qué guardar en CotizacionesEquipo: null = no tocar (listas sin crear), { quitar } o { fila }.
function datosCot(data) {
  if (state.cot.status !== "ok") return null;
  const f = $("userForm"), previa = filaCot(data.correo) || (data.id ? filaCot(state.users.find((x) => x.id === data.id)?.correo) : null);
  const admin = data.rol === ROLES.ADMIN, puede = ROLES_COTIZAN.includes(data.rol);
  const tel = f.elements.cotTel.value.trim();
  const acceso = puede && f.elements.cotAcceso.checked;
  const clientes = acceso ? [...f.querySelectorAll("input[name=cotClientes]:checked")].map((i) => i.value) : [];
  if (acceso && data.rol === ROLES.INGENIERO && !clientes.length) return { error: "Asigna al menos un cliente: un ingeniero sólo ve las cotizaciones de sus clientes." };
  // El administrador no necesita fila; se guarda sólo para conservar su teléfono en la oferta.
  if (acceso || (admin && (tel || previa))) return { fila: { id: previa?.id, nombre: data.nombre, correo: data.correo, telefono: tel, clientes } };
  return previa ? { quitar: previa.id } : { nada: true };
}
async function guardarCot(cot) {
  if (cot.quitar) await state.cot.store.quitarMiembro(cot.quitar);
  else if (cot.fila) await state.cot.store.guardarMiembro(cot.fila);
  if (!cot.nada) await cargarCot();
}
async function cargarCot() {
  const c = state.cot;
  try {
    const st = await c.store.estado();
    if (st.equipo === "missing" || st.clientes === "missing") { c.status = "missing"; return; }
    if (st.equipo !== "ok" || st.clientes !== "ok") { c.status = "error"; c.error = c.store.l?.equipo?.error || c.store.l?.clientes?.error || "error desconocido"; return; }
    [c.equipo, c.clientes] = await Promise.all([c.store.equipo(), c.store.clientes()]);
    c.clientes.sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    c.status = "ok";
  } catch (e) { c.status = "error"; c.error = e.message; }
}

async function remove() {
  const f = $("userForm"), u = state.users.find((x) => x.id === f.elements.id.value);
  if (!u || !confirm(`¿Quitar a ${u.nombre} (${u.correo}) de la plataforma?\nVolverá a entrar como Visita sin proyectos.`)) return;
  try {
    await state.roles.removeUser(u.id, state.users);
    marcarCambio();
    const fc = state.cot.status === "ok" && filaCot(u.correo);
    if (fc) { await state.cot.store.quitarMiembro(fc.id); await cargarCot(); }
    await reloadUsers();
    state.admin.sincronizarSiProtegido(state.users);
    $("userDlg").close();
    toast(`${u.nombre} quedó fuera de la plataforma.`);
  } catch (err) { $("formMsg").className = "note err"; $("formMsg").textContent = err.message; }
}

async function reloadUsers() {
  const { user, users } = await state.roles.whoAmI(state.account);
  state.me = user; state.users = users;
  renderSetup(); render();
}

async function loadActivity() {
  state.actStatus = await state.activity.estado();
  if (state.actStatus === "ok") {
    try { state.events = await state.activity.eventos(desdePeriodo("mes")); }
    catch (e) { state.actStatus = "error"; console.warn(e); }
  }
  renderSetup(); render();
}

async function setupClick(e) {
  const b = e.target.closest("[data-setup]");
  if (!b) return;
  b.disabled = true;
  try {
    if (b.dataset.setup === "listas") { await state.roles.createLists(); await reloadUsers(); }
    if (b.dataset.setup === "yo") { await state.roles.saveUser({ nombre: state.me.name, correo: state.me.email, rol: ROLES.ADMIN }, state.users); await reloadUsers(); toast("Quedaste registrado como administrador."); }
    if (b.dataset.setup === "actividad") { await state.activity.crear(); await loadActivity(); toast("Registro de actividad activado."); }
  } catch (err) { b.disabled = false; banner(err.message, true); }
}

// ---------- inicio ----------
function wire() {
  $("q").addEventListener("input", render);
  $("fRol").addEventListener("change", render);
  $("fProy").addEventListener("change", render);
  document.querySelector(".seg").addEventListener("click", (e) => {
    const b = e.target.closest("[data-periodo]"); if (!b) return;
    state.periodo = b.dataset.periodo; render();
  });
  document.querySelector(".users thead").addEventListener("click", (e) => {
    const th = e.target.closest("th[data-sort]"); if (!th) return;
    const k = th.dataset.sort;
    state.sort = { key: k, desc: state.sort.key === k ? !state.sort.desc : ["subidos", "modificados", "vistos", "ultima"].includes(k) };
    render();
  });
  $("rows").addEventListener("click", (e) => {
    const b = e.target.closest("[data-edit]");
    if (b) openForm(state.users.find((u) => u.id === b.dataset.edit));
  });
  $("btnAdd").addEventListener("click", () => openForm());
  $("userForm").addEventListener("submit", save);
  $("userForm").elements.rol.addEventListener("change", () => { renderProjChecks([...$("userForm").querySelectorAll("input[name=proyectos]:checked")].map((i) => i.value)); renderCot(); });
  $("userForm").elements.cotAcceso.addEventListener("change", () => renderCot());
  $("btnRemove").addEventListener("click", remove);
  $("btnCancel").addEventListener("click", () => $("userDlg").close());
  $("dlgClose").addEventListener("click", () => $("userDlg").close());
  $("setup").addEventListener("click", setupClick);
  $("sitio").addEventListener("click", sitioClick);
}

async function main() {
  wire();
  try { state.auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = state.auth.getAccount();
  if (!acc) { $("sub").textContent = "Inicia sesión"; await state.auth.login(); return; }
  if (DEMO) {
    const lib = new MockLibrary();
    state.registry = new MockProjectRegistry(lib, DEMO_PROJECTS);
    state.roles = new MockRoleRegistry(DEMO_USERS);
    state.activity = new MockActivity(DEMO_USERS);
    state.cot.store = new MockCotStore(datosDemo());
    state.admin = new MockAdminSite();
    state.account = { email: DEMO_USERS[0].correo, name: DEMO_USERS[0].nombre };
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint.");
    $("toDocs").href += "?demo=1";
  } else {
    const g = new GraphLibrary(state.auth);
    const api = (u, o) => g.api(u, o);
    state.registry = new ProjectRegistry(api);
    state.roles = new RoleRegistry(api);
    state.activity = new ActivityLog(api);
    state.cot.store = new CotStore(api, cotConfig());
    state.admin = new AdminSite(api, state.auth);
    state.account = { email: acc.username, name: acc.name };
  }
  $("userName").textContent = state.account.name || state.account.email;
  $("sub").textContent = "Cargando usuarios…";
  const [projects, who] = await Promise.all([state.registry.load().catch(() => []), state.roles.whoAmI(state.account)]);
  state.projects = projects; state.me = who.user; state.users = who.users;
  if (!permissions(state.me, null).manageUsers) {
    $("sub").textContent = "Sólo administradores";
    banner(`Esta página es sólo para administradores. Tu rol es ${state.me.role}.`, true);
    return;
  }
  $("sub").textContent = "Usuarios, roles y actividad";
  $("fRol").insertAdjacentHTML("beforeend", ROLE_LIST.map((r) => `<option>${esc(r)}</option>`).join(""));
  $("fProy").insertAdjacentHTML("beforeend", state.projects.map((p) => `<option value="${esc(p.codigo)}">${esc(p.codigo)} · ${esc(p.nombre)}</option>`).join(""));
  $("userForm").elements.rol.innerHTML = ROLE_LIST.map((r) => `<option>${esc(r)}</option>`).join("");
  $("rolesHelp").innerHTML = ROLE_LIST.map((r) => `<li><b>${esc(r)}</b>: ${esc(ROLE_INFO[r])}</li>`).join("");
  $("btnAdd").hidden = false; $("panel").hidden = false;
  renderSetup(); render();
  loadActivity();
  cargarSitio();
  cargarCot().then(() => { render(); if ($("userDlg").open) renderCot(); });
}

main().catch((e) => banner("Error: " + e.message, true));
