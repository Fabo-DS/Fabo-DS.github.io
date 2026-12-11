// Cartera de clientes (/clientes/): la lista única de clientes de la plataforma (pedido de Fabian, 2026-12-06).
//
// La ven y modifican los jefes de proyecto y los administradores; sólo un administrador elimina. Es la misma lista
// "Clientes" que usa Cotizaciones (ver /config/clientes.js), así que un cambio aquí se ve al tiro en las ofertas,
// en los centros de costo y en el selector de cliente de los proyectos (Gestión documental › ⚙ Proyectos).
// En la ficha de cada cliente se listan sus proyectos, cotizaciones y centros de costo (sin montos).
// Modo demo: ?demo=1 (&como=ana = Ingeniero, sin acceso).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS, ROLES, puedeCentrosCosto } from "/sharepoint/roles.js";
import { ProjectRegistry, clientList } from "/sharepoint/proyectos.js";
import { libroExcel, descargar } from "/compartido/excel.js";
import {
  clientesConfig, ClientesStore, MockClientesStore, permisosCartera, validarCliente, unirClientes, buscarClientes, relacionados,
  sugerirIniciales, clienteVacio,
} from "./datos.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = clientesConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const plural = (n, s, p = s + "s") => `${n} ${n === 1 ? s : p}`;
const iniciales = (n) => String(n || "?").split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0]).join("").toUpperCase();
const logoHtml = (c, cls = "") => c?.logo ? `<img class="clogo ${cls}" src="${esc(c.logo)}" alt="">` : `<span class="clogo ${cls} txt" aria-hidden="true">${esc(c?.iniciales || iniciales(c?.nombre))}</span>`;
const fechaCorta = (iso) => (iso ? new Date(iso).toLocaleDateString("es-CL", { day: "numeric", month: "short", year: "numeric" }) : "");

const state = {
  store: null, me: null, perm: null, account: null,
  lista: [], conocidos: [], clientes: [], cots: [], centros: [], proyectos: [], extras: "cargando",
  q: "", filtro: "",
};

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }

const unir = () => { state.clientes = unirClientes(state.lista, state.conocidos); };
// Un cliente se abre por su id de la lista o, si sólo lo conocen los proyectos, por "ini:<iniciales>".
const claveDe = (c) => (c.id ? c.id : `ini:${c.iniciales || c.nombre}`);
const clientePorClave = (k) => state.clientes.find((c) => claveDe(c) === k);
const rel = (c) => relacionados(c, state);

// ---------- navegación ----------
function ruta() {
  const [vista, id] = location.hash.replace(/^#\/?/, "").split("/");
  return { vista: vista || "lista", id: id ? decodeURIComponent(id) : "" };
}
window.addEventListener("hashchange", render);

function render() {
  const { vista, id } = ruta(), v = $("view");
  const ficha = vista === "cliente";
  $("head").hidden = ficha;
  $("btnNuevo").hidden = !state.perm?.crear || state.estado !== "ok";
  v.innerHTML = ficha ? vistaFicha(clientePorClave(id)) : vistaLista();
  if (!ficha) { const q = $("fQ"); if (q && state.enfocar) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); } }
  state.enfocar = false;
}

// ---------- lista ----------
function filtrados() {
  let out = buscarClientes(state.clientes, state.q);
  if (state.filtro === "incompletos") out = out.filter((c) => !c.id || !c.rut || !(c.contactos || []).length);
  return out;
}
function vistaLista() {
  const lista = filtrados(), incompletos = state.clientes.filter((c) => !c.id || !c.rut || !(c.contactos || []).length).length;
  const cards = lista.map((c) => {
    const k = c.contactos?.find((x) => x.principal) || c.contactos?.[0], r = rel(c);
    const usos = [r.proyectos.length && plural(r.proyectos.length, "proyecto"), r.cots.length && plural(r.cots.length, "cotización", "cotizaciones"),
      r.centros.length && plural(r.centros.length, "centro de costo", "centros de costo")].filter(Boolean).join(" · ");
    return `<a class="ccard" href="#/cliente/${encodeURIComponent(claveDe(c))}">
      ${logoHtml(c)}
      <span class="cc-txt"><b>${esc(c.nombre)}${c.iniciales ? `<span class="chip">${esc(c.iniciales)}</span>` : ""}</b>
        <span class="muted">${c.id ? (k ? `${esc(k.nombre)}${k.cargo ? " · " + esc(k.cargo) : ""}` : "Sin contactos") : "Sólo está en los proyectos: completa sus datos"}</span>
        <span class="muted sm">${[c.rut && `RUT ${esc(c.rut)}`, esc(usos)].filter(Boolean).join(" · ") || "&nbsp;"}</span></span>
    </a>`;
  }).join("");
  return `
    <div class="bar filtros">
      <label class="search">${ic("search")}<input id="fQ" type="search" value="${esc(state.q)}" placeholder="Buscar por nombre, RUT, ciudad o contacto" aria-label="Buscar cliente"></label>
      <div class="seg" role="radiogroup" aria-label="Filtro">
        <button type="button" role="radio" data-filtro="" aria-checked="${!state.filtro}">Todos <span class="muted">${state.clientes.length}</span></button>
        <button type="button" role="radio" data-filtro="incompletos" aria-checked="${state.filtro === "incompletos"}">Por completar <span class="muted">${incompletos}</span></button>
      </div>
      <button type="button" class="btn ghost sm" id="btnExcel">${ic("download")} Excel</button>
    </div>
    ${state.extras === "cargando" ? '<p class="note">Buscando sus proyectos, cotizaciones y centros de costo…</p>' : ""}
    <div class="ccards">${cards || `<p class="empty">${state.clientes.length ? "Ningún cliente coincide con la búsqueda." : "Aún no hay clientes."}</p>`}</div>`;
}

async function exportar() {
  const filas = [["Cliente", "Iniciales", "RUT", "Giro", "Dirección", "Ciudad", "Web", "Contacto principal", "Cargo", "Correo", "Teléfono", "Otros contactos", "Proyectos", "Cotizaciones", "Centros de costo", "Notas"],
    ...filtrados().map((c) => {
      const k = c.contactos?.find((x) => x.principal) || c.contactos?.[0] || {}, r = rel(c);
      return [c.nombre, c.iniciales, c.rut, c.giro, c.direccion, c.ciudad, c.web, k.nombre || "", k.cargo || "", k.correo || "", k.telefono || "",
        (c.contactos || []).filter((x) => x !== k).map((x) => [x.nombre, x.correo, x.telefono].filter(Boolean).join(" ")).join("; "),
        r.proyectos.map((p) => p.codigo).join(", "), r.cots.length, r.centros.length, c.notas];
    })];
  try { descargar(await libroExcel(filas, "Clientes"), `Cartera_de_clientes_${new Date().toISOString().slice(0, 10)}.xlsx`); }
  catch (e) { banner("No se pudo exportar: " + e.message, true); }
}

// ---------- ficha ----------
function vistaFicha(c) {
  if (!c) return `<p class="empty">No encontré ese cliente. <a href="#/">Volver a la cartera</a></p>`;
  const r = rel(c), ed = state.perm.editar;
  const dato = (t, v, html = esc(v)) => (v ? `<div><dt>${t}</dt><dd>${html}</dd></div>` : "");
  const web = c.web ? (/^https?:\/\//i.test(c.web) ? c.web : `https://${c.web}`) : "";
  const contactos = (c.contactos || []).map((k) => `<li class="kt">
      <b>${esc(k.nombre || "(sin nombre)")}${k.principal ? ' <span class="chip">Principal</span>' : ""}</b>
      ${k.cargo ? `<span class="muted">${esc(k.cargo)}</span>` : ""}
      <span class="kt-l">${k.correo ? `<a href="mailto:${esc(k.correo)}">${esc(k.correo)}</a>` : ""}${k.telefono ? `<a href="tel:${esc(k.telefono.replace(/[^\d+]/g, ""))}">${esc(k.telefono)}</a>` : ""}</span>
    </li>`).join("");
  const item = (href, titulo, sub) => `<li><a href="${esc(href)}"><b>${esc(titulo)}</b><span class="muted">${esc(sub)}</span></a></li>`;
  const bloque = (titulo, items, vacio) => `<section class="card"><div class="card-head"><h3>${titulo}</h3><span class="muted">${items.length || ""}</span></div>
    ${items.length ? `<ul class="rel">${items.join("")}</ul>` : `<p class="muted sm">${state.extras === "cargando" ? "Cargando…" : vacio}</p>`}</section>`;
  return `
    <p><a href="#/" class="back">${ic("arrow-left")} Cartera de clientes</a></p>
    <header class="ficha-head">
      ${logoHtml(c, "lg")}
      <div class="grow"><h1>${esc(c.nombre)}${c.iniciales ? `<span class="chip">${esc(c.iniciales)}</span>` : ""}</h1>
        <p class="muted">${c.id ? [c.giro, c.ciudad].filter(Boolean).map(esc).join(" · ") || "Sin giro ni ciudad" : "Este cliente sólo aparece en los proyectos. Completa sus datos para que quede en la cartera."}</p></div>
      ${ed ? `<button type="button" class="btn ${c.id ? "" : "primary"}" id="btnEditar">${ic("pencil")} ${c.id ? "Editar" : "Completar datos"}</button>` : ""}
    </header>
    <div class="ficha-grid">
      <section class="card"><div class="card-head"><h3>Datos</h3></div>
        <dl class="datos">${dato("RUT", c.rut)}${dato("Giro", c.giro)}${dato("Dirección", [c.direccion, c.ciudad].filter(Boolean).join(", "))}
          ${dato("Web", web, `<a href="${esc(web)}" target="_blank" rel="noopener">${esc(c.web)}</a>`)}
          ${dato("Iniciales", c.iniciales, `${esc(c.iniciales)} <span class="muted">· inicio del código de documentos</span>`)}
          ${dato("Notas", c.notas, esc(c.notas).replace(/\n/g, "<br>"))}</dl>
        ${c.id && !c.rut && !c.giro && !c.direccion && !c.notas ? '<p class="muted sm">Aún sin datos.</p>' : ""}
        ${c.modificado ? `<p class="muted sm">Modificado ${esc(fechaCorta(c.modificado))}${c.modificadoPor ? ` por ${esc(c.modificadoPor)}` : ""}</p>` : ""}</section>
      <section class="card"><div class="card-head"><h3>Contactos</h3><span class="muted">${(c.contactos || []).length || ""}</span></div>
        ${contactos ? `<ul class="kts">${contactos}</ul>` : '<p class="muted sm">Sin contactos.</p>'}</section>
      ${bloque("Proyectos", r.proyectos.map((p) => item(`/sharepoint/explorador.html?proyecto=${encodeURIComponent(p.codigo)}`, p.codigo, p.nombre || "Gestión documental")), "Sin proyectos en Gestión documental.")}
      ${bloque("Cotizaciones", r.cots.sort((a, b) => String(b.fechaEmision || b.creado || "").localeCompare(String(a.fechaEmision || a.creado || "")))
        .map((q) => item(`/cotizaciones/#/cotizacion/${encodeURIComponent(q.id)}`, `N°${q.numero || "—"} ${q.titulo || ""}`, q.estado || "")), state.cotsVisibles ? "Sin cotizaciones." : "No tienes acceso a Cotizaciones.")}
      ${!puedeCentrosCosto(state.me) ? "" : bloque("Centros de costo", r.centros.map((cc) => item(`/centros-costo/#/cc/${encodeURIComponent(cc.id)}`, cc.codigo || "", `${cc.nombre || ""} · ${cc.estado || "Activo"}`)), "Sin proyectos ganados.")}
    </div>`;
}

// ---------- editar ----------
function filaContacto(k = {}, i = 0) {
  return `<div class="contacto" data-i="${i}">
    <input name="k_nombre" placeholder="Nombre" value="${esc(k.nombre)}" aria-label="Nombre del contacto">
    <input name="k_cargo" placeholder="Cargo" value="${esc(k.cargo)}" aria-label="Cargo">
    <input name="k_telefono" placeholder="Teléfono" value="${esc(k.telefono)}" inputmode="tel" aria-label="Teléfono">
    <input name="k_correo" placeholder="Correo" value="${esc(k.correo)}" type="email" aria-label="Correo">
    <label class="check sm" title="Contacto principal"><input type="radio" name="k_principal" value="${i}"${k.principal ? " checked" : ""}> Principal</label>
    <button type="button" class="icon-btn" data-quitar-contacto aria-label="Quitar contacto">${ic("trash")}</button>
  </div>`;
}

let editando = null, logoNuevo = "";
function abrirCliente(c = null) {
  editando = { ...clienteVacio(), ...(c || {}) };
  logoNuevo = c?.logo || "";
  $("dlgClienteT").textContent = c?.id ? `Editar ${c.nombre}` : c ? `Completar ${c.nombre}` : "Nuevo cliente";
  $("clienteBody").innerHTML = `
    <div class="logo-row"><span id="logoPrev">${logoHtml({ ...editando, logo: logoNuevo }, "lg")}</span>
      <div><label class="btn sm">${ic("image")} Subir logo<input type="file" id="logoFile" accept="image/*" hidden></label>
      <button type="button" class="btn ghost sm" id="logoQuitar"${logoNuevo ? "" : " hidden"}>Quitar</button>
      <p class="note">PNG o JPG. Aparece en la portada del Word de las cotizaciones.</p></div></div>
    <div class="g2">
      <label>Nombre o razón social<input name="nombre" required value="${esc(editando.nombre)}"></label>
      <label>Iniciales (2 letras)<input name="iniciales" maxlength="2" value="${esc(editando.iniciales)}" placeholder="PU" style="text-transform:uppercase"></label>
      <label>RUT<input name="rut" value="${esc(editando.rut)}" placeholder="76.000.000-0"></label>
      <label>Giro<input name="giro" value="${esc(editando.giro)}"></label>
      <label>Dirección<input name="direccion" value="${esc(editando.direccion)}"></label>
      <label>Ciudad<input name="ciudad" value="${esc(editando.ciudad)}"></label>
      <label class="span3">Sitio web<input name="web" value="${esc(editando.web)}" placeholder="www.cliente.cl"></label>
    </div>
    <p class="note">Las iniciales son las mismas con que empieza el código de documentos de sus proyectos (ej. TO-FS-…).</p>
    <fieldset><legend>Contactos</legend><div id="contactos">${(editando.contactos || []).map(filaContacto).join("")}</div>
      <button type="button" class="btn ghost sm" id="addContacto">${ic("plus")} Agregar contacto</button></fieldset>
    <label>Notas<textarea name="notas" rows="2">${esc(editando.notas)}</textarea></label>
    <p id="clienteMsg" class="note" role="status"></p>`;
  $("btnQuitar").hidden = !(c?.id && state.perm.eliminar);
  $("dlgCliente").showModal();
}

async function reducirLogo(file) {
  const url = await new Promise((ok, mal) => { const r = new FileReader(); r.onload = () => ok(r.result); r.onerror = mal; r.readAsDataURL(file); });
  const img = new Image(); img.src = url; await img.decode();
  let max = 360;
  for (;;) {
    const k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
    const cv = document.createElement("canvas");
    cv.width = Math.max(1, Math.round(img.naturalWidth * k)); cv.height = Math.max(1, Math.round(img.naturalHeight * k));
    const g = cv.getContext("2d"); g.drawImage(img, 0, 0, cv.width, cv.height);
    let out = cv.toDataURL("image/png");
    if (out.length > 55000) { g.globalCompositeOperation = "destination-over"; g.fillStyle = "#fff"; g.fillRect(0, 0, cv.width, cv.height); out = cv.toDataURL("image/jpeg", 0.85); }
    if (out.length <= 55000 || max < 120) return out;
    max = Math.round(max * 0.75);
  }
}

async function guardar(e) {
  e.preventDefault();
  const f = $("formCliente"), msg = $("clienteMsg");
  const principal = f.querySelector("input[name=k_principal]:checked")?.value;
  const contactos = [...f.querySelectorAll(".contacto")].map((row) => ({
    nombre: row.querySelector("[name=k_nombre]").value.trim(), cargo: row.querySelector("[name=k_cargo]").value.trim(),
    telefono: row.querySelector("[name=k_telefono]").value.trim(), correo: row.querySelector("[name=k_correo]").value.trim(),
    principal: String(principal) === row.dataset.i,
  })).filter((k) => k.nombre || k.correo || k.telefono);
  if (contactos.length && !contactos.some((k) => k.principal)) contactos[0].principal = true;
  const v = (n) => f.elements[n].value.trim();
  const datos = { id: editando.id || undefined, nombre: v("nombre"), iniciales: v("iniciales"), rut: v("rut"), giro: v("giro"),
    direccion: v("direccion"), ciudad: v("ciudad"), web: v("web"), notas: v("notas"), logo: logoNuevo || "", contactos };
  msg.className = "note"; msg.textContent = "Guardando…";
  try {
    const c = await state.store.guardar(validarCliente(datos, state.lista));
    state.lista = state.lista.filter((x) => x.id !== c.id).concat(c);
    unir();
    $("dlgCliente").close();
    toast(`Cliente guardado: ${c.nombre}`);
    location.hash = `#/cliente/${encodeURIComponent(c.id)}`;
    render();
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
}

async function quitar() {
  if (!confirm(`¿Eliminar ${editando.nombre} de la cartera? Sus cotizaciones, centros de costo y proyectos se conservan, pero quedan sin su ficha.`)) return;
  try {
    await state.store.quitar(editando.id);
    state.lista = state.lista.filter((x) => x.id !== editando.id); unir();
    $("dlgCliente").close(); toast("Cliente eliminado."); location.hash = "#/"; render();
  } catch (e) { $("clienteMsg").className = "note err"; $("clienteMsg").textContent = "No se pudo eliminar: " + e.message; }
}

// ---------- arranque ----------
function renderSetup(estado) {
  const s = $("setup");
  if (estado === "ok") { s.hidden = true; return; }
  s.hidden = false;
  s.innerHTML = estado === "missing"
    ? `<p>Aún no existe la lista <b>${esc(cfg.lista)}</b> en ${esc(cfg.hostname + cfg.sitio)}.</p>
       ${state.perm.eliminar ? `<button class="btn primary" type="button" data-setup>Crear la lista</button>` : "<p class=\"muted\">Pide a un administrador que la cree desde aquí.</p>"}`
    : `<p>No se pudo leer la cartera de clientes: ${esc(state.store.error || "error desconocido")}.</p>
       <p class="muted">Si eres jefe de proyecto, un administrador debe pulsar Proteger en Gestión de usuarios › Acceso en SharePoint › Cartera de clientes para darte acceso.</p>`;
}

function wire() {
  document.querySelectorAll("dialog").forEach((dl) => dl.addEventListener("click", (e) => { if (e.target.closest("[data-close]")) dl.close(); }));
  $("btnNuevo").addEventListener("click", () => abrirCliente());
  $("formCliente").addEventListener("submit", guardar);
  $("btnQuitar").addEventListener("click", quitar);
  $("view").addEventListener("input", (e) => { if (e.target.id === "fQ") { state.q = e.target.value; state.enfocar = true; render(); } });
  $("view").addEventListener("click", (e) => {
    const f = e.target.closest("[data-filtro]"); if (f) { state.filtro = f.dataset.filtro; render(); return; }
    if (e.target.closest("#btnExcel")) exportar();
    if (e.target.closest("#btnEditar")) abrirCliente(clientePorClave(ruta().id));
  });
  $("dlgCliente").addEventListener("click", (e) => {
    if (e.target.closest("#addContacto")) { const box = $("contactos"); box.insertAdjacentHTML("beforeend", filaContacto({ principal: !box.children.length }, Date.now())); box.lastElementChild.querySelector("input").focus(); }
    const q = e.target.closest("[data-quitar-contacto]"); if (q) q.closest(".contacto").remove();
    if (e.target.closest("#logoQuitar")) { logoNuevo = ""; $("logoPrev").innerHTML = logoHtml({ ...editando, logo: "" }, "lg"); $("logoQuitar").hidden = true; }
  });
  $("dlgCliente").addEventListener("change", async (e) => {
    if (e.target.id !== "logoFile" || !e.target.files[0]) return;
    try { logoNuevo = await reducirLogo(e.target.files[0]); $("logoPrev").innerHTML = logoHtml({ ...editando, logo: logoNuevo }, "lg"); $("logoQuitar").hidden = false; }
    catch { $("clienteMsg").className = "note err"; $("clienteMsg").textContent = "No se pudo leer la imagen."; }
  });
  // Nombre nuevo sin iniciales: propone dos letras libres.
  $("dlgCliente").addEventListener("input", (e) => {
    const f = $("formCliente");
    if (e.target.name === "nombre" && !editando.id && !f.elements.iniciales.dataset.tocado) f.elements.iniciales.value = sugerirIniciales(e.target.value, state.lista);
    if (e.target.name === "iniciales") e.target.dataset.tocado = "1";
  });
  $("setup").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-setup]"); if (!b) return;
    b.disabled = true;
    try { await state.store.crearLista(); state.estado = await state.store.estado(); renderSetup(state.estado); render(); toast("Lista creada."); }
    catch (err) { b.disabled = false; banner("No se pudo crear la lista: " + err.message, true); }
  });
}

// Proyectos, cotizaciones y centros de costo de cada cliente: se leen después de mostrar la cartera, y cada uno
// por separado (sin permiso en un sitio, ese bloque queda vacío). Las cotizaciones respetan los permisos de
// Cotizaciones: sólo se listan las que la persona puede ver ahí.
async function cargarExtras(api, demo) {
  const iso = window.ABSOLUTE_ISO?.codigo?.segmentos?.find((s) => s.clave === "proyecto")?.opciones || [];
  try {
    if (demo) {
      state.proyectos = demo.proyectos;
      state.cots = demo.cots; state.centros = puedeCentrosCosto(state.me) ? demo.centros : []; state.cotsVisibles = true;
    } else {
      const { CotStore, permisosCot, puedeVer } = await import("/cotizaciones/datos.js");
      const cot = new CotStore(api);
      const [proyectos, equipo, cots, centros] = await Promise.all([
        new ProjectRegistry(api).load().catch(() => []),
        cot.equipo().catch(() => []),
        cot.cotizaciones().catch(() => []),
        puedeCentrosCosto(state.me) ? cot.centros().catch(() => []) : [],
      ]);
      const perm = permisosCot(state.me, equipo);
      Object.assign(state, { proyectos, centros, cots: cots.filter((q) => puedeVer(perm, q)), cotsVisibles: perm.acceso });
    }
    state.conocidos = clientList(iso, state.proyectos);
  } catch (e) { console.warn("No se pudo leer lo relacionado con los clientes", e); }
  state.extras = "ok";
  unir();
  if (!document.querySelector("dialog[open]")) { const y = window.scrollY; render(); window.scrollTo(0, y); }
}

async function main() {
  wire();
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  if (!acc) { $("sub").textContent = "Inicia sesión"; await auth.login(); return; }
  let roles, api = null, demo = null;
  if (DEMO) {
    const como = P.get("como");
    const u = DEMO_USERS.find((x) => como && x.correo.startsWith(como)) || DEMO_USERS[0];
    state.account = { email: u.correo, name: u.nombre };
    roles = new MockRoleRegistry(DEMO_USERS);
    const { datosDemo } = await import("/cotizaciones/demo.js");
    const d = datosDemo();
    demo = { cots: d.cotizaciones, centros: d.centros || [],
      proyectos: [{ codigo: "PRY01", nombre: "Planta de bombeo Norte", cliente: "Tovaku", iniciales: "TO" }, { codigo: "PRY02", nombre: "Ampliación subestación", cliente: "Oxiquim", iniciales: "OX" },
        { codigo: "PRY03", nombre: "Planta desaladora", cliente: "Minera Escondida", iniciales: "ME" }] };
    state.store = new MockClientesStore(d.clientes);
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint.");
  } else {
    const g = new GraphLibrary(auth);
    api = (u, o) => g.api(u, o);
    state.account = { email: acc.username, name: acc.name };
    roles = new RoleRegistry(api);
    state.store = new ClientesStore(api, cfg);
  }
  $("userName").textContent = state.account.name || state.account.email;
  $("sub").textContent = "Cargando…";
  const [who, estado] = await Promise.all([roles.whoAmI(state.account).catch(() => null), state.store.estado()]);
  state.me = { email: state.account.email, name: who?.user?.name || state.account.name, role: who?.user?.role };
  // Ingenieros: entran si tienen acceso a Cotizaciones (fila en CotizacionesEquipo; pedido de Fabian, 2026-12-11).
  let cotizaciones = false;
  if (state.me.role === ROLES.INGENIERO) {
    try {
      const { CotStore, permisosCot } = await import("/cotizaciones/datos.js");
      const equipo = demo ? (await import("/cotizaciones/demo.js")).datosDemo().equipo || [] : await new CotStore(api).equipo();
      cotizaciones = permisosCot(state.me, equipo).acceso;
    } catch (e) { console.warn("No se pudo leer el equipo de Cotizaciones", e); }
  }
  state.perm = permisosCartera(state.me, { cotizaciones });
  // Jefes de proyecto, administradores e ingenieros con Cotizaciones. Sin rol leído, no se muestra nada.
  if (!state.perm.ver) {
    $("sub").textContent = "Sin acceso"; $("head").hidden = true;
    $("view").innerHTML = `<div class="empty">La cartera de clientes es para jefes de proyecto, administradores e ingenieros con acceso a Cotizaciones.
      ${who ? "" : "No se pudo leer tu rol; revisa la conexión y vuelve a intentar. "}<a href="/plataforma/">Volver al portal</a></div>`;
    return;
  }
  state.estado = estado;
  renderSetup(estado);
  if (estado === "ok") {
    try { state.lista = await state.store.clientes(); }
    catch (e) { banner("No se pudo leer la cartera: " + e.message, true); }
  }
  unir();
  $("sub").textContent = state.perm.eliminar ? "Administrador" : state.me.role === ROLES.INGENIERO ? "Ingeniero" : "Jefe de proyecto";
  render();
  cargarExtras(api, demo);
}

main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
