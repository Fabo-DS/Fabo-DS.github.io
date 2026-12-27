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
// El panel "Acceso en SharePoint" deja a cada persona con acceso sólo a sus proyectos y a las listas de sus
// aplicaciones (/sharepoint/permisos-apps.js); al guardar un usuario se ponen al día los grupos.
// Modo demo: ?demo=1 (datos simulados).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary, MockLibrary } from "/sharepoint/graph.js";
import { ProjectRegistry, MockProjectRegistry, nombreProyecto, emparejarCodigos } from "/sharepoint/proyectos.js";
import { ROLES, ROLE_LIST, ROLE_INFO, RoleRegistry, MockRoleRegistry, DEMO_USERS, permissions, sameCode, asignacionesPendientes, codigosHuerfanos, reemplazarCodigos } from "/sharepoint/roles.js";
import { ActivityLog, MockActivity, PERIODOS, desdePeriodo, resumirActividad, totales } from "/sharepoint/actividad.js";
import { CotStore, MockCotStore, cotConfig, ROLES_COTIZAN, ACCESO_INFO } from "/cotizaciones/datos.js";
import { datosDemo } from "/cotizaciones/demo.js";
import { AdminSite, MockAdminSite } from "/sharepoint/sitio-admin.js";
import { AccesoSharePoint, MockAccesoSharePoint, miembrosApp, proyectosAfectados } from "/sharepoint/permisos-apps.js";
import { FinanzasStore, MockFinanzasStore, finConfig } from "/finanzas/datos.js";

const $ = (id) => document.getElementById(id);
const DEMO = new URLSearchParams(location.search).has("demo");
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const num = new Intl.NumberFormat("es-CL");
const fechaCorta = new Intl.DateTimeFormat("es-CL", { day: "numeric", month: "short" });
const DEMO_PROJECTS = [
  { codigo: "PRY01", nombre: "Planta de bombeo Norte", carpeta: "Proyectos/PRY01" },
  { codigo: "PRY02", nombre: "Ampliación subestación", carpeta: "Proyectos/PRY02", anteriores: ["SUBEST"] },
  { codigo: "GEN", nombre: "General / corporativo", carpeta: "General", archivo: true },
];

const state = {
  auth: null, roles: null, registry: null, activity: null, admin: null, sitio: null,
  recod: [], // códigos antiguos con su proyecto actual: [{ antes, ahora }]
  me: null, users: [], projects: [], events: [], actStatus: "unknown",
  periodo: "semana", sort: { key: "nombre", desc: false },
  // Cotizaciones: status "cargando" | "ok" | "missing" | "error"
  cot: { store: null, status: "cargando", error: "", equipo: [], clientes: [] },
  // Acceso en SharePoint: estado de cada aplicación y proyecto, y correos con acceso a Finanzas.
  acc: { sp: null, fin: null, accesoFin: [], apps: {}, proys: {}, sitios: null, msgs: {}, confirmar: null, ocupado: null },
};

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const iniciales = (n) => { const p = String(n || "").trim().split(/\s+/); return ((p[0]?.[0] || "") + (p.length > 1 ? p.at(-1)[0] : "")).toUpperCase() || "?"; };
const proyDe = (c) => state.projects.find((p) => sameCode(p.codigo, c));
// La página siempre muestra el nombre actual del proyecto; el código sólo sirve para guardar la asignación.
const projName = (c) => { const p = proyDe(c); return p ? nombreProyecto(p, state.projects) : c; };
const chipProy = (c) => proyDe(c) ? `<span class="chip" title="${esc(projName(c))} · código ${esc(c)}">${esc(projName(c))}</span>`
  : `<span class="chip viejo" title="El código ${esc(c)} ya no es de ningún proyecto: cambió o el proyecto se quitó">${esc(c)} · sin proyecto</span>`;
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
      : u.proyectos.length ? u.proyectos.map(chipProy).join("")
      : '<span class="muted">Sin proyectos</span>';
    return `<tr>
      <td class="c-user"><div class="c-user-in"><span class="avatar" aria-hidden="true">${esc(iniciales(u.nombre))}</span>
        <span class="who"><b>${esc(u.nombre)}</b><span class="muted">${esc(u.correo)}</span></span></div></td>
      <td class="c-rol"><span class="role" data-role="${esc(u.rol)}">${esc(u.rol)}</span>${repetido(u) ? '<span class="dup-tag" title="Este correo está registrado más de una vez: abre Editar y usa Quitar en la entrada que sobra.">Repetido</span>' : ""}${etiquetaCot(u) ? `<span class="cot-tag" title="Acceso a Cotizaciones">${ic("file")}${esc(etiquetaCot(u))}</span>` : ""}</td>
      <td class="c-proy"><div class="chips">${proys}</div></td>
      <td class="num" data-label="Subidos">${m(u.subidos)}</td>
      <td class="num" data-label="Modificados">${m(u.modificados)}</td>
      <td class="num" data-label="Vistos">${m(u.vistos)}</td>
      <td class="c-last" data-label="Última actividad">${sinRegistro ? '<span class="muted">—</span>' : esc(hace(u.ultima))}</td>
      <td class="c-act"><button class="btn ghost sm" type="button" data-edit="${esc(u.id)}">${ic("pencil")}<span class="lbl"> Editar</span></button></td>
    </tr>`;
  }).join("");
  $("empty").hidden = !!list.length;
  renderMatriz(list);
  document.querySelectorAll(".users th[data-sort]").forEach((th) => {
    th.setAttribute("aria-sort", th.dataset.sort === state.sort.key ? (state.sort.desc ? "descending" : "ascending") : "none");
  });
  document.querySelectorAll(".seg [data-periodo]").forEach((b) => b.setAttribute("aria-checked", String(b.dataset.periodo === state.periodo)));
}

// ---------- matriz de acceso (usuarios × proyectos y aplicaciones) ----------
function renderMatriz(list = filas().list) {
  const t = $("matriz"), a = state.acc, d = datosAcceso();
  const cot = a.sp?.apps.find((x) => x.id === "cotizaciones"), fin = a.sp?.apps.find((x) => x.id === "finanzas");
  const mCot = cot ? new Set(miembrosApp(cot, d).usuarios) : new Set(), mFin = fin ? new Set(miembrosApp(fin, d).usuarios) : new Set();
  const sp = (c) => a.proys[c] === true ? '<span class="m-sp ok" title="Protegido en SharePoint: sólo sus asignados">✓ SP</span>'
    : a.proys[c] === false ? '<span class="m-sp pend" title="Sin permisos propios en SharePoint">sin SP</span>' : '<span class="m-sp">&nbsp;</span>';
  const head = `<thead><tr><th class="m-user">Usuario</th>${state.projects.map((p) => `<th class="m-proy" title="${esc(projName(p.codigo))} · código ${esc(p.codigo)}"><span class="m-nom">${esc(projName(p.codigo))}</span>${sp(p.codigo)}</th>`).join("")}
    <th class="m-proy m-sep" title="Acceso a la aplicación Cotizaciones">Cotiza&shy;ciones</th><th class="m-proy" title="Acceso a la aplicación Finanzas">Finanzas</th></tr></thead>`;
  const celdaApp = (on, admin, txt) => `<td class="${txt === "Cotizaciones" ? "m-sep" : ""}"><span class="mat-c ro${on || admin ? " on" : ""}${admin ? " todos" : ""}" role="img" aria-label="${on || admin ? "Con" : "Sin"} acceso a ${txt}" title="${admin ? "Administrador: siempre" : on ? "Con acceso" : "Sin acceso"} · se edita en Editar"></span></td>`;
  const body = list.map((u) => {
    const admin = u.rol === ROLES.ADMIN, mail = String(u.correo).toLowerCase();
    return `<tr><td class="m-user"><b>${esc(u.nombre)}</b><span class="muted">${esc(u.rol)}</span></td>${state.projects.map((p) => {
      const on = admin || u.proyectos.some((c) => sameCode(c, p.codigo));
      return admin ? `<td><span class="mat-c on todos ro" role="img" aria-label="${esc(u.nombre)} ve ${esc(projName(p.codigo))} por ser administrador" title="Administrador: ve todos los proyectos"></span></td>`
        : `<td><button type="button" class="mat-c${on ? " on" : ""}" data-mat="${esc(u.id)}" data-proy="${esc(p.codigo)}" aria-pressed="${on}" aria-label="${esc(u.nombre)} en ${esc(projName(p.codigo))}" title="${on ? "Quitar" : "Dar"} acceso a ${esc(projName(p.codigo))}"></button></td>`;
    }).join("")}${celdaApp(mCot.has(mail), admin, "Cotizaciones")}${celdaApp(mFin.has(mail), admin, "Finanzas")}</tr>`;
  }).join("");
  t.innerHTML = head + `<tbody>${body || `<tr><td class="m-user muted" colspan="${state.projects.length + 3}">No hay usuarios que coincidan con el filtro.</td></tr>`}</tbody>`;
}

async function matrizClick(e) {
  const b = e.target.closest("[data-mat]");
  if (!b || b.getAttribute("aria-busy") === "true") return;
  const u = state.users.find((x) => x.id === b.dataset.mat), cod = b.dataset.proy;
  if (!u) return;
  const on = u.proyectos.some((c) => sameCode(c, cod));
  const proyectos = on ? u.proyectos.filter((c) => !sameCode(c, cod)) : [...u.proyectos, cod];
  b.setAttribute("aria-busy", "true"); b.classList.toggle("on", !on);
  try {
    await state.roles.saveUser({ id: u.id, nombre: u.nombre, correo: u.correo, rol: u.rol, proyectos }, state.users);
    marcarCambio();
    await reloadUsers();
    state.admin.sincronizarSiProtegido(state.users);
    sincronizarAcceso(u, { ...u, proyectos });
    toast(`${u.nombre}: ${on ? "sin acceso a" : "con acceso a"} ${projName(cod)}.`);
  } catch (err) {
    b.classList.toggle("on", on); b.removeAttribute("aria-busy");
    toast("No se pudo guardar: " + err.message);
  }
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
  if (state.recod.length) partes.push(`<div class="setup-row"><div><b>Hay usuarios con el código antiguo de un proyecto.</b> ${state.recod.map((x) => `${esc(x.antes)} ahora es <b>${esc(projName(x.ahora))}</b>`).join("; ")}. Al actualizar, ${esc(plural(reemplazarCodigos(state.users, state.recod).length, "usuario recupera", "usuarios recuperan"))} su acceso.</div>
    <button class="btn primary" type="button" data-setup="codigos">Actualizar proyectos</button></div>`);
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
    todas ? `Proteger deja a cada lista con permisos propios: todos los usuarios registrados (grupo «${esc(cfg.grupos.usuarios)}») leen usuarios y proyectos y crean solicitudes; en la actividad cada uno sólo ve lo suyo; sólo los administradores (grupo «${esc(cfg.grupos.administradores)}») y los propietarios del sitio editan; los jefes de proyecto (grupo «${esc(cfg.grupos.jefes || "Plataforma Jefes")}») además agregan proyectos. Si protegiste antes del 11-12-2026, pulsa Proteger de nuevo para que los jefes puedan agregar proyectos. Hace falta ser propietario del sitio. Los grupos se actualizan solos al guardar usuarios.` : "",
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

// ---------- acceso en SharePoint ----------
const datosAcceso = () => ({ users: state.users, equipoCot: state.cot.status === "ok" ? state.cot.equipo : [], accesoFin: state.acc.accesoFin });
const plural = (n, s, p = s + "s") => `${n} ${n === 1 ? s : p}`;

async function cargarAccesoFin() {
  try {
    const st = await state.acc.fin.estado();
    state.acc.accesoFin = st.config === "ok" ? (await state.acc.fin.config()).acceso || [] : [];
  } catch (e) { state.acc.accesoFin = []; console.warn(e); }
}

async function cargarAcceso() {
  const a = state.acc;
  $("acceso").hidden = false;
  renderAcceso();
  await cargarAccesoFin();
  await Promise.all([
    ...a.sp.apps.map(async (app) => { a.apps[app.id] = await a.sp.estado(app); }),
    ...state.projects.map(async (p) => { a.proys[p.codigo] = await a.sp.proyectoProtegido(p); }),
  ]);
  renderAcceso();
  const pendiente = leerPendiente();
  if (pendiente && a.apps[pendiente] && !a.apps[pendiente].error) await protegerApp(pendiente);
  const proySitios = [];
  for (const p of state.projects) {
    try { const url = await a.sp.urlProyecto?.(p); if (url && !proySitios.some((s) => s.url === url)) proySitios.push({ url, sitio: new URL(url).pathname, apps: ["Proyectos"] }); } catch {}
  }
  a.sitios = await a.sp.miembrosDeSitios(proySitios).catch(() => null);
  renderAcceso();
}

function renderAcceso() {
  const a = state.acc, d = datosAcceso();
  $("accApps").innerHTML = a.sp.apps.map((app) => {
    const m = miembrosApp(app, d), e = a.apps[app.id];
    const n = app.miembros === "todos" ? "Todos los registrados" : `${plural(m.usuarios.length, "persona")} + administradores`;
    const est = !e ? '<span class="falta">Revisando…</span>'
      : e.error ? `<span class="err">${esc(e.error)}</span>`
      : !e.existen ? '<span class="falta">Sus listas aún no existen</span>'
      : !e.sinProteger.length ? `<span class="ok">✓ Protegida</span>${e.faltan.length ? `<div class="muted">Aún no existen: ${esc(e.faltan.join(", "))}</div>` : ""}`
      : e.sinGrupo ? `<span class="pend">Falta proteger: aún no existe el grupo ${esc(app.grupos.usuarios)}</span>`
      : e.protegidas ? `<span class="pend">Falta proteger: ${esc(e.sinProteger.join(", "))}</span>`
      : `<span class="pend">Sin proteger: hoy la ve todo el sitio</span>`;
    // Dos toques (sin confirm(), que algunos celulares bloquean): el primero explica, el segundo aplica.
    const conf = a.confirmar === app.id, ocup = a.ocupado === app.id;
    const txtBtn = ocup ? "Aplicando…" : conf ? "Confirmar" : e?.sinProteger.length ? "Proteger" : "Volver a aplicar";
    const btn = e && !e.error && e.existen ? `<button class="btn sm${e.sinProteger.length || conf ? " primary" : ""}" type="button" data-proteger="${esc(app.id)}"${ocup ? " disabled" : ""}>${txtBtn}</button>` +
      (conf ? ` <button class="btn sm" type="button" data-cancelar="${esc(app.id)}">Cancelar</button>` : "") : "";
    const quienes = app.miembros === "todos" ? "todos los usuarios registrados" : `${plural(m.usuarios.length, "persona")} con acceso a ${app.nombre}`;
    const aviso = conf ? `<div class="note">Sus listas y carpetas dejan de heredar los permisos del sitio. Quedan: ${esc(quienes)}, los administradores (Editar) y los propietarios del sitio. Quien no esté deja de verlas en SharePoint. Pulsa <b>Confirmar</b>.</div>` : "";
    const ms = a.msgs[app.id];
    const msg = ms ? `<div class="note${ms.err ? " err" : ""}" role="status">${esc(ms.txt)}</div>` : "";
    return `<tr><td><b>${esc(app.nombre)}</b><div class="muted">${esc(app.texto)} <span class="nowrap">(${esc(app.sitio)})</span></div>${aviso}${msg}</td>
      <td>${esc(n)}</td><td>${est}</td><td class="acc-btn">${btn}</td></tr>`;
  }).join("");
  $("accProys").innerHTML = state.projects.length ? state.projects.map((p) => {
    const n = state.users.filter((u) => u.rol !== ROLES.ADMIN && u.proyectos.some((c) => sameCode(c, p.codigo))).length;
    const e = a.proys[p.codigo];
    const est = e === undefined ? '<span class="falta">Revisando…</span>'
      : e === null ? '<span class="err">No se pudo revisar</span>'
      : e ? '<span class="ok">✓ Sólo sus asignados</span>'
      : `<span class="pend">Sin permisos propios.</span> <a href="/sharepoint/explorador.html?proyecto=${encodeURIComponent(p.codigo)}">Aplicar en Gestión documental</a> <span class="muted">(botón ✓ ISO › Permisos reales)</span>`;
    return `<tr><td><b>${esc(p.nombre)}</b> <span class="muted">${esc(p.codigo)}</span></td><td>${esc(plural(n, "persona"))} + administradores</td><td>${est}</td></tr>`;
  }).join("") : '<tr><td colspan="3" class="muted">No hay proyectos.</td></tr>';
  // Personas que siguen siendo miembros de un sitio completo: ven todo lo que no está protegido.
  const admins = new Set(miembrosApp(a.sp.apps[0], d).administradores);
  $("accSitios").innerHTML = (a.sitios || []).map((s) => {
    const extra = (s.personas || []).filter((p) => !admins.has(p.email));
    if (!extra.length) return "";
    return `<div class="acc-sitio"><b>${esc(plural(extra.length, "persona sigue", "personas siguen"))} como miembro o visitante de todo el sitio ${esc(s.sitio)}</b>
      <span class="muted">(${esc(s.apps.join(", "))})</span>. Ven todo lo que no está protegido. Si sólo deben ver lo asignado aquí, sácalas del sitio en SharePoint:
      <a href="${esc(s.url)}/_layouts/15/user.aspx" target="_blank" rel="noopener">Permisos del sitio</a>.
      <ul>${extra.map((p) => `<li>${esc(p.name || p.email)} <span class="muted">${esc(p.email)} · ${esc(p.grupo)}</span></li>`).join("")}</ul></div>`;
  }).join("");
  const apps = Object.values(a.apps), pend = apps.filter((e) => e.existen && e.sinProteger.length).length + Object.values(a.proys).filter((x) => x === false).length;
  renderMatriz();
  $("accesoResumen").textContent = apps.length < a.sp.apps.length ? "" : pend ? `· ${plural(pend, "pendiente")}` : "· todo protegido";
}

// Si SharePoint pide volver a iniciar sesión (redirección), al volver se termina lo que se estaba protegiendo.
const CLAVE_PROTEGER = "usuarios.protegerPendiente";
const guardarPendiente = (id) => { try { id ? sessionStorage.setItem(CLAVE_PROTEGER, id) : sessionStorage.removeItem(CLAVE_PROTEGER); } catch {} };
const leerPendiente = () => { try { return sessionStorage.getItem(CLAVE_PROTEGER); } catch { return null; } };

async function accesoClick(e) {
  const c = e.target.closest("[data-cancelar]");
  if (c) { state.acc.confirmar = null; renderAcceso(); return; }
  const b = e.target.closest("[data-proteger]");
  if (!b) return;
  const id = b.dataset.proteger;
  if (state.acc.confirmar !== id) { state.acc.confirmar = id; delete state.acc.msgs[id]; renderAcceso(); return; }
  state.acc.confirmar = null;
  await protegerApp(id);
}

async function protegerApp(id) {
  const a = state.acc, app = a.sp.apps.find((x) => x.id === id);
  if (!app) return;
  a.ocupado = id; a.msgs[id] = { txt: `Protegiendo ${app.nombre}… (puede tardar un minuto)` };
  renderAcceso();
  guardarPendiente(id);
  try {
    if (app.miembros === "finanzas") await cargarAccesoFin();
    const r = await a.sp.proteger(app, datosAcceso());
    a.msgs[id] = { txt: `✓ ${app.nombre} protegida: ${r.aplicadas.join(", ") || "nada que aplicar"}.${r.faltan.length ? ` Aún no existen: ${r.faltan.join(", ")} (vuelve a pulsar cuando se creen).` : ""}` };
    a.apps[id] = await a.sp.estado(app);
  } catch (err) {
    console.error(err);
    a.msgs[id] = { txt: `No se pudo proteger: ${err.message}`, err: true };
  } finally {
    guardarPendiente(null);
    a.ocupado = null;
    renderAcceso();
  }
}

// Tras guardar o quitar un usuario: grupos de las aplicaciones protegidas y de los proyectos que cambian.
async function sincronizarAcceso(antes, despues) {
  const sp = state.acc.sp;
  if (!sp) return;
  try {
    const cods = proyectosAfectados(antes, despues, state.projects);
    const [apps, proys] = await Promise.all([
      sp.sincronizar(datosAcceso()),
      sp.sincronizarProyectos(state.projects.filter((p) => cods.includes(p.codigo)), state.users),
    ]);
    const nombre = (x) => sp.apps.find((a) => a.id === x.id)?.nombre || x.id;
    const fallos = apps.filter((x) => x.error), ok = apps.filter((x) => !x.error);
    if (fallos.length) toast(`No se pudo dar el acceso en SharePoint a ${fallos.map(nombre).join(", ")} (${fallos[0].error}). Pulsa "Volver a aplicar" en Acceso en SharePoint.`);
    else if (ok.length + proys.length) toast(`Acceso en SharePoint actualizado (${[...ok.map(nombre), ...proys.map((x) => projName(x.codigo))].join(", ")}).`);
    renderAcceso();
  } catch (e) { toast("No se pudo actualizar el acceso en SharePoint: " + e.message); }
}

// ---------- formulario ----------
function renderProjChecks(sel = []) {
  const f = $("userForm"), rol = f.elements.rol.value;
  $("projBox").hidden = rol === ROLES.ADMIN;
  $("projBox").querySelector("legend").textContent = rol === ROLES.JEFE ? "Proyectos que lleva" : "Proyectos asignados";
  $("rolInfo").textContent = ROLE_INFO[rol] || "";
  $("projList").innerHTML = state.projects.length ? state.projects.map((p) => `<label class="check">
      <input type="checkbox" name="proyectos" value="${esc(p.codigo)}"${sel.some((c) => sameCode(c, p.codigo)) ? " checked" : ""}>
      <span><b>${esc(p.nombre)}</b> <span class="muted">${esc(p.codigo)}</span></span></label>`).join("")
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
    const antes = data.id ? state.users.find((x) => x.id === data.id) : null;
    const u = await state.roles.saveUser(data, state.users);
    marcarCambio();
    if (cot) await guardarCot(cot, data);
    await reloadUsers();
    state.admin.sincronizarSiProtegido(state.users);
    sincronizarAcceso(antes, { ...data, proyectos: data.proyectos.join("; ") });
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
  if (!u) return;
  // Entrada repetida (mismo correo dos veces): se borra sólo esta fila y la persona sigue con la otra.
  const otra = state.users.find((x) => x.id !== u.id && x.correo === u.correo);
  if (!confirm(otra
    ? `¿Borrar esta entrada repetida de ${u.nombre} (${u.rol})?\nSeguirá en la plataforma como ${otra.rol}.`
    : `¿Quitar a ${u.nombre} (${u.correo}) de la plataforma?\nVolverá a entrar como Visita sin proyectos.`)) return;
  try {
    await state.roles.removeUser(u.id, state.users);
    marcarCambio();
    const fc = !otra && state.cot.status === "ok" && filaCot(u.correo);
    if (fc) { await state.cot.store.quitarMiembro(fc.id); await cargarCot(); }
    await reloadUsers();
    state.admin.sincronizarSiProtegido(state.users);
    sincronizarAcceso(u, null);
    $("userDlg").close();
    toast(otra ? `Entrada repetida borrada: ${u.nombre} sigue como ${otra.rol}.` : `${u.nombre} quedó fuera de la plataforma.`);
  } catch (err) { $("formMsg").className = "note err"; $("formMsg").textContent = err.message; }
}

const repetido = (u) => state.users.some((x) => x.id !== u.id && x.correo === u.correo);

// Un jefe que agregó un proyecto en el explorador queda asignado a él (él no puede escribir la lista de usuarios).
async function asignarCreadores() {
  const pend = asignacionesPendientes(state.projects, state.users);
  if (!pend.length) return;
  try {
    for (const { user: u, proyectos } of pend) await state.roles.saveUser({ id: u.id, nombre: u.nombre, correo: u.correo, rol: u.rol, proyectos }, state.users);
    marcarCambio();
    await reloadUsers();
    state.admin.sincronizarSiProtegido(state.users);
    for (const { user: u, proyectos } of pend) await sincronizarAcceso(u, { ...u, proyectos });
    toast(`Proyectos agregados por jefes asignados a ${pend.map((x) => x.user.nombre).join(", ")}.`);
  } catch (e) { toast("No se pudo asignar a los jefes sus proyectos nuevos: " + e.message); }
}

async function reloadUsers() {
  cambiosUsuarios++;
  const { user, users } = await state.roles.whoAmI(state.account);
  state.me = user; state.users = users;
  renderSetup(); render();
}

// Filtro por proyecto con los nombres actuales, sin perder lo elegido.
function renderFiltroProy() {
  const s = $("fProy"), v = s.value;
  s.innerHTML = '<option value="">Todos los proyectos</option>' + state.projects.map((p) => `<option value="${esc(p.codigo)}">${esc(projName(p.codigo))}</option>`).join("");
  s.value = proyDe(v)?.codigo || "";
}

// ---------- siempre al día ----------
// Relee proyectos y usuarios al volver a la página y cada minuto mientras está a la vista. Se descarta si mientras
// tanto se guardó algo o hay algo a medio editar, y si SharePoint falla se conserva lo que ya se veía.
const CADA_MS = 60000, MIN_MS = 5000;
let cambiosUsuarios = 0, ultimaLectura = 0, leyendo = false;
const enEdicion = () => $("userDlg").open || !!state.acc.confirmar || !!state.acc.ocupado || !!document.querySelector('#matriz [aria-busy="true"], #setup button:disabled');
async function refrescar() {
  if (document.hidden || leyendo || enEdicion() || Date.now() - ultimaLectura < MIN_MS) return;
  leyendo = true;
  const antes = cambiosUsuarios;
  try {
    const [projects, who] = await Promise.all([state.registry.load(), state.roles.whoAmI(state.account)]);
    if (state.registry.status === "error" || state.roles.users.status === "error") return;
    if (antes !== cambiosUsuarios || enEdicion()) return;
    if (JSON.stringify([projects, who.users]) === JSON.stringify([state.projects, state.users])) return;
    const nuevos = projects.filter((p) => !proyDe(p.codigo));
    state.projects = projects; state.me = who.user; state.users = who.users;
    renderFiltroProy(); renderSetup(); render(); renderAcceso();
    buscarCodigosViejos();
    await Promise.all(nuevos.map(async (p) => { state.acc.proys[p.codigo] = await state.acc.sp.proyectoProtegido(p); }));
    if (nuevos.length) renderAcceso();
  } catch (e) { console.warn("No se pudo actualizar la tabla", e); }
  finally { leyendo = false; ultimaLectura = Date.now(); }
}
function mantenerAlDia() {
  ultimaLectura = Date.now();
  document.addEventListener("visibilitychange", refrescar);
  window.addEventListener("focus", refrescar);
  setInterval(refrescar, CADA_MS);
}

// Usuarios con el código antiguo de un proyecto que cambió de código: se busca a qué proyecto corresponde.
async function buscarCodigosViejos() {
  const viejos = state.registry.status === "ok" ? codigosHuerfanos(state.users, state.projects) : [];
  try { state.recod = viejos.length ? emparejarCodigos(viejos, await state.registry.codigosAnteriores(state.projects)) : []; }
  catch (e) { state.recod = []; console.warn(e); }
  renderSetup();
}
async function actualizarCodigos() {
  const filas = reemplazarCodigos(state.users, state.recod);
  try {
    for (const { user: u, proyectos } of filas) await state.roles.saveUser({ id: u.id, nombre: u.nombre, correo: u.correo, rol: u.rol, proyectos }, state.users);
  } finally {
    marcarCambio();
    await reloadUsers();
    await buscarCodigosViejos();
  }
  state.admin.sincronizarSiProtegido(state.users);
  for (const { user: u, proyectos } of filas) await sincronizarAcceso(u, { ...u, proyectos });
  toast(`Proyectos actualizados en ${plural(filas.length, "usuario")}.`);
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
    if (b.dataset.setup === "codigos") await actualizarCodigos();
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
  $("acceso").addEventListener("click", accesoClick);
  $("matriz").addEventListener("click", matrizClick);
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
    state.acc.sp = new MockAccesoSharePoint();
    state.acc.fin = new MockFinanzasStore({ config: { acceso: ["finanzas@absolute.example"] } });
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
    state.acc.sp = new AccesoSharePoint(api, state.auth);
    state.acc.fin = new FinanzasStore(api, finConfig());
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
  renderFiltroProy();
  $("userForm").elements.rol.innerHTML = ROLE_LIST.map((r) => `<option>${esc(r)}</option>`).join("");
  $("rolesHelp").innerHTML = ROLE_LIST.map((r) => `<li><b>${esc(r)}</b>: ${esc(ROLE_INFO[r])}</li>`).join("");
  $("btnAdd").hidden = false; $("panel").hidden = false;
  renderSetup(); render();
  asignarCreadores();
  buscarCodigosViejos();
  mantenerAlDia();
  loadActivity();
  cargarSitio();
  cargarCot().then(() => { render(); if ($("userDlg").open) renderCot(); renderAcceso(); });
  cargarAcceso().catch((e) => { $("accMsg").className = "note err"; $("accMsg").textContent = "No se pudo revisar el acceso en SharePoint: " + e.message; });
}

main().catch((e) => banner("Error: " + e.message, true));
