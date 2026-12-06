// Cartera de proveedores (/proveedores/): proveedores, contactos e historial de materiales comprados
// (pedido de Fabian, 2026-12-06). Hermana de la Cartera de clientes (/clientes/).
//
// La ven y modifican jefes de proyecto y administradores; sólo un administrador elimina proveedores.
// Datos en el sitio de ADMINISTRACIÓN (ver /config/proveedores.js): Proveedores (sin montos) y ComprasProveedores
// (con precios). El historial de cada proveedor suma los gastos de Centros de costo (GastosCC) con su RUT o nombre,
// sin copiarlos: lo comprado para un proyecto ganado se registra allá.
// Modo demo: ?demo=1 (&como=ana = Ingeniero, sin acceso).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS } from "/sharepoint/roles.js";
import { libroExcel, descargar } from "/compartido/excel.js";
import {
  proveedoresConfig, ProveedoresStore, MockProveedoresStore, permisosProveedores, validarProveedor, buscarProveedores, rubrosDe,
  validarCompra, totalCompra, lineasHistorial, resumenProveedor, materiales, proveedorVacio, UNIDADES, normNombre,
} from "./datos.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = proveedoresConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const plural = (n, s, p = s + "s") => `${n} ${n === 1 ? s : p}`;
const iniciales = (n) => String(n || "?").split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0]).join("").toUpperCase();
const fechaNum = (iso) => { const [y, m, d] = String(iso || "").slice(0, 10).split("-"); return y ? `${d}-${m}-${y}` : "—"; };
const hoyISO = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
const MONEDAS = [["CLP", "Pesos"], ["USD", "Dólares"], ["UF", "UF"], ["EUR", "Euros"]];
const fmtMonto = (n, moneda = "CLP") => (n == null || n === "" ? "—" : moneda === "CLP"
  ? new Intl.NumberFormat("es-CL", { style: "currency", currency: "CLP", maximumFractionDigits: 0 }).format(n)
  : `${moneda === "USD" ? "US$" : moneda === "EUR" ? "€" : moneda} ${new Intl.NumberFormat("es-CL", { maximumFractionDigits: 2 }).format(n)}`);
const fmtCant = (n) => (n == null ? "" : new Intl.NumberFormat("es-CL", { maximumFractionDigits: 3 }).format(n));
const num = (v) => { const s = String(v ?? "").trim(); if (!s) return 0;
  const limpio = /,/.test(s) ? s.replace(/\./g, "").replace(",", ".") : /^\d{1,3}(\.\d{3})+$/.test(s) ? s.replace(/\./g, "") : s;
  const n = Number(limpio); return Number.isFinite(n) ? n : 0; };
const opciones = (list, sel, vacio) => (vacio !== undefined ? `<option value="">${esc(vacio)}</option>` : "") + list.map((o) => {
  const [v, t] = Array.isArray(o) ? o : [o, o];
  return `<option value="${esc(v)}"${String(v) === String(sel ?? "") ? " selected" : ""}>${esc(t)}</option>`;
}).join("");

const state = {
  store: null, me: null, perm: null, account: null, estado: {},
  proveedores: [], compras: [], gastos: [], lineas: [], gastosEstado: "cargando",
  q: "", rubro: "", qMat: "",
};

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const recalcular = () => { state.lineas = lineasHistorial(state); };
const listo = () => state.estado.proveedores === "ok";

// ---------- navegación ----------
function ruta() {
  const [vista, id] = location.hash.replace(/^#\/?/, "").split("/");
  return { vista: vista || "lista", id: id ? decodeURIComponent(id) : "" };
}
window.addEventListener("hashchange", () => { render(); window.scrollTo(0, 0); });

function render() {
  const { vista, id } = ruta(), v = $("view");
  const ficha = vista === "proveedor";
  $("head").hidden = ficha;
  $("btnNuevo").hidden = !state.perm?.crear || !listo();
  $("btnCompra").hidden = !state.perm?.crear || !listo() || state.estado.compras !== "ok" || !state.proveedores.length;
  v.innerHTML = ficha ? vistaFicha(state.proveedores.find((p) => p.id === id)) : vista === "materiales" ? vistaMateriales() : vistaLista();
  const q = $(vista === "materiales" ? "fMat" : "fQ");
  if (q && state.enfocar) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); }
  state.enfocar = false;
}
const tabs = (actual) => `<nav class="tabs" aria-label="Vistas">
  <a href="#/"${actual === "lista" ? ' aria-current="page"' : ""}>Proveedores <span class="muted">${state.proveedores.length}</span></a>
  <a href="#/materiales"${actual === "materiales" ? ' aria-current="page"' : ""}>Materiales comprados</a></nav>`;
const notaGastos = () => (state.gastosEstado === "cargando" ? '<p class="note">Buscando también los gastos de Centros de costo…</p>'
  : state.gastosEstado === "sin" ? '<p class="note">No se pudieron leer los gastos de Centros de costo: el historial muestra sólo las compras registradas aquí.</p>' : "");

// ---------- lista ----------
const filtrados = () => buscarProveedores(state.proveedores, state.q, state.lineas).filter((p) => !state.rubro || (p.rubros || []).includes(state.rubro));
function vistaLista() {
  const lista = filtrados(), rubros = rubrosDe(state.proveedores);
  const cards = lista.map((p) => {
    const k = p.contactos?.find((x) => x.principal) || p.contactos?.[0], r = resumenProveedor(p, state.lineas);
    return `<a class="ccard" href="#/proveedor/${encodeURIComponent(p.id)}">
      <span class="clogo txt" aria-hidden="true">${esc(iniciales(p.nombre))}</span>
      <span class="cc-txt"><b>${esc(p.nombre)}</b>
        <span class="muted">${(p.rubros || []).length ? esc(p.rubros.join(" · ")) : k ? `${esc(k.nombre)}${k.cargo ? " · " + esc(k.cargo) : ""}` : "Sin rubros ni contactos"}</span>
        <span class="muted sm">${[p.rut && `RUT ${esc(p.rut)}`, r.compras && `${plural(r.compras, "compra")} · última ${esc(fechaNum(r.ultima))}`].filter(Boolean).join(" · ") || "&nbsp;"}</span></span>
    </a>`;
  }).join("");
  return `${tabs("lista")}
    <div class="bar filtros">
      <label class="search">${ic("search")}<input id="fQ" type="search" value="${esc(state.q)}" placeholder="Buscar por nombre, RUT, rubro, contacto o material" aria-label="Buscar proveedor"></label>
      ${rubros.length ? `<select id="fRubro" aria-label="Rubro">${opciones(rubros, state.rubro, "Todos los rubros")}</select>` : ""}
      <button type="button" class="btn ghost sm" id="btnExcel">${ic("download")} Excel</button>
    </div>
    ${notaGastos()}
    <div class="ccards">${cards || `<p class="empty">${state.proveedores.length ? "Ningún proveedor coincide con la búsqueda." : listo() ? "Aún no hay proveedores. Crea el primero con Nuevo proveedor." : ""}</p>`}</div>`;
}

// ---------- materiales ----------
function vistaMateriales() {
  const mats = materiales(state.lineas, state.qMat);
  const filas = mats.map((m) => {
    const u = m.ultima, menor = m.menor;
    return `<tr>
      <td data-label="Material" class="c-mat"><b>${esc(m.material)}</b><span class="muted sm">${esc(m.proveedores.join(" · "))}</span></td>
      <td data-label="Última compra">${esc(fechaNum(u.fecha))}<span class="muted sm"><a href="#/proveedor/${encodeURIComponent(u.proveedorId)}">${esc(u.proveedor)}</a></span></td>
      <td data-label="Cantidad" class="num">${u.cantidad != null ? `${esc(fmtCant(u.cantidad))} ${esc(u.unidad)}` : "—"}</td>
      <td data-label="Precio unitario" class="num">${u.precio != null ? esc(fmtMonto(u.precio, u.moneda)) : `<span class="muted" title="Gasto de Centros de costo sin precio unitario">${esc(fmtMonto(u.total, u.moneda))} total</span>`}</td>
      <td data-label="Menor precio" class="num">${menor ? `${esc(fmtMonto(menor.precio, "CLP"))}<span class="muted sm">${esc(menor.proveedor)} · ${esc(fechaNum(menor.fecha))}</span>` : "—"}</td>
      <td data-label="Veces" class="num">${m.veces}</td>
    </tr>`;
  }).join("");
  return `${tabs("materiales")}
    <div class="bar filtros">
      <label class="search">${ic("search")}<input id="fMat" type="search" value="${esc(state.qMat)}" placeholder="Buscar material o proveedor (ej. cable 12 AWG)" aria-label="Buscar material"></label>
      <button type="button" class="btn ghost sm" id="btnExcelMat">${ic("download")} Excel</button>
    </div>
    ${notaGastos()}
    ${filas ? `<div class="table-wrap"><table class="grid mats"><thead><tr><th>Material</th><th>Última compra</th><th class="num">Cantidad</th><th class="num">Precio unitario</th><th class="num">Menor precio (pesos)</th><th class="num">Veces</th></tr></thead>
      <tbody>${filas}</tbody></table></div>` : `<p class="empty">${state.lineas.length ? "Ningún material coincide con la búsqueda." : "Aún no hay compras registradas."}</p>`}
    <p class="note">Precios netos. Los gastos de Centros de costo aparecen con su total; el precio unitario sólo cuando se leyó de la factura.</p>`;
}

// ---------- ficha ----------
function vistaFicha(p) {
  if (!p) return `<p class="empty">No encontré ese proveedor. <a href="#/">Volver a la cartera</a></p>`;
  const ed = state.perm.editar, r = resumenProveedor(p, state.lineas), lineas = state.lineas.filter((l) => l.proveedorId === p.id);
  const dato = (t, v, html = esc(v)) => (v ? `<div><dt>${t}</dt><dd>${html}</dd></div>` : "");
  const web = p.web ? (/^https?:\/\//i.test(p.web) ? p.web : `https://${p.web}`) : "";
  const contactos = (p.contactos || []).map((k) => `<li class="kt">
      <b>${esc(k.nombre || "(sin nombre)")}${k.principal ? ' <span class="chip">Principal</span>' : ""}</b>
      ${k.cargo ? `<span class="muted">${esc(k.cargo)}</span>` : ""}
      <span class="kt-l">${k.correo ? `<a href="mailto:${esc(k.correo)}">${esc(k.correo)}</a>` : ""}${k.telefono ? `<a href="tel:${esc(k.telefono.replace(/[^\d+]/g, ""))}">${esc(k.telefono)}</a>` : ""}</span>
    </li>`).join("");
  const origen = (l) => (l.origen === "gasto"
    ? `<a href="/centros-costo/#/cc/${encodeURIComponent(l.centroId)}" title="Gasto registrado en Centros de costo">${esc(l.centro || "Centro de costo")}</a>`
    : ed ? `<button type="button" class="linkish" data-compra="${esc(l.ref)}" title="Ver o corregir la compra">Compra</button>` : "Compra");
  const filas = lineas.map((l) => `<tr>
      <td data-label="Fecha" class="c-fecha">${esc(fechaNum(l.fecha))}</td>
      <td data-label="Material" class="c-mat">${esc(l.material)}</td>
      <td data-label="Cantidad" class="num">${l.cantidad != null ? `${esc(fmtCant(l.cantidad))} ${esc(l.unidad)}` : "—"}</td>
      <td data-label="Precio unitario" class="num">${l.precio != null ? esc(fmtMonto(l.precio, l.moneda)) : "—"}</td>
      <td data-label="Total" class="num">${esc(fmtMonto(l.total, l.moneda))}</td>
      <td data-label="Documento">${esc(l.documento || "—")}</td>
      <td data-label="Registro">${origen(l)}</td>
    </tr>`).join("");
  return `
    <p><a href="#/" class="back">${ic("arrow-left")} Cartera de proveedores</a></p>
    <header class="ficha-head">
      <span class="clogo lg txt" aria-hidden="true">${esc(iniciales(p.nombre))}</span>
      <div class="grow"><h1>${esc(p.nombre)}</h1>
        <p class="muted">${[p.giro, p.ciudad].filter(Boolean).map(esc).join(" · ") || "Sin giro ni ciudad"}</p>
        ${(p.rubros || []).length ? `<p class="rubros">${p.rubros.map((x) => `<span class="chip">${esc(x)}</span>`).join("")}</p>` : ""}</div>
      ${ed ? `<div class="head-acts">${state.estado.compras === "ok" ? `<button type="button" class="btn primary" id="btnCompraFicha">${ic("plus")} Registrar compra</button>` : ""}
        <button type="button" class="btn" id="btnEditar">${ic("pencil")} Editar</button></div>` : ""}
    </header>
    <div class="ficha-grid">
      <section class="card"><div class="card-head"><h3>Datos</h3></div>
        <dl class="datos">${dato("RUT", p.rut)}${dato("Giro", p.giro)}${dato("Dirección", [p.direccion, p.ciudad].filter(Boolean).join(", "))}
          ${dato("Web", web, `<a href="${esc(web)}" target="_blank" rel="noopener">${esc(p.web)}</a>`)}
          ${dato("Notas", p.notas, esc(p.notas).replace(/\n/g, "<br>"))}</dl>
        ${!p.rut && !p.giro && !p.direccion && !p.notas ? '<p class="muted sm">Aún sin datos.</p>' : ""}
        ${p.modificado ? `<p class="muted sm">Modificado ${esc(fechaNum(p.modificado))}${p.modificadoPor ? ` por ${esc(p.modificadoPor)}` : ""}</p>` : ""}</section>
      <section class="card"><div class="card-head"><h3>Contactos</h3><span class="muted">${(p.contactos || []).length || ""}</span></div>
        ${contactos ? `<ul class="kts">${contactos}</ul>` : '<p class="muted sm">Sin contactos.</p>'}</section>
    </div>
    <section class="historial-prov">
      <div class="bar"><h2 class="section-title">Historial de compras</h2>
        <span class="muted">${r.compras ? `${plural(r.compras, "compra")} · ${esc(fmtMonto(r.totalCLP))} en pesos` : ""}</span>
        <span class="grow"></span>
        ${lineas.length ? `<button type="button" class="btn ghost sm" id="btnExcelHist">${ic("download")} Excel</button>` : ""}</div>
      ${notaGastos()}
      ${filas ? `<div class="table-wrap"><table class="grid hist"><thead><tr><th>Fecha</th><th>Material</th><th class="num">Cantidad</th><th class="num">Precio unitario</th><th class="num">Total</th><th>Documento</th><th>Registro</th></tr></thead>
        <tbody>${filas}</tbody></table></div>` : `<p class="empty">Sin compras registradas.</p>`}
      <p class="note">Montos netos. Las compras para un proyecto ganado se registran como gasto en <a href="/centros-costo/">Centros de costo</a> (con el RUT del proveedor) y aparecen aquí solas.</p>
    </section>`;
}

// ---------- Excel ----------
async function excel(filas, hoja, nombre) {
  try { descargar(await libroExcel(filas, hoja), `${nombre}_${hoyISO()}.xlsx`); }
  catch (e) { banner("No se pudo exportar: " + e.message, true); }
}
const filasLineas = (lineas) => [["Fecha", "Proveedor", "Material", "Cantidad", "Unidad", "Precio unitario", "Total", "Moneda", "Total en pesos", "Documento", "Registro"],
  ...lineas.map((l) => [fechaNum(l.fecha), l.proveedor, l.material, l.cantidad ?? "", l.unidad, l.precio ?? "", l.total, l.moneda, l.totalCLP ?? "", l.documento,
    l.origen === "gasto" ? `Centro de costo ${l.centro}` : "Compra"])];
function exportarLista() {
  return excel([["Proveedor", "RUT", "Giro", "Rubros", "Dirección", "Ciudad", "Web", "Contacto principal", "Cargo", "Correo", "Teléfono", "Otros contactos", "Compras", "Última compra", "Notas"],
    ...filtrados().map((p) => {
      const k = p.contactos?.find((x) => x.principal) || p.contactos?.[0] || {}, r = resumenProveedor(p, state.lineas);
      return [p.nombre, p.rut, p.giro, (p.rubros || []).join(", "), p.direccion, p.ciudad, p.web, k.nombre || "", k.cargo || "", k.correo || "", k.telefono || "",
        (p.contactos || []).filter((x) => x !== k).map((x) => [x.nombre, x.correo, x.telefono].filter(Boolean).join(" ")).join("; "), r.compras, r.ultima ? fechaNum(r.ultima) : "", p.notas];
    })], "Proveedores", "Cartera_de_proveedores");
}

// ---------- editar proveedor ----------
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

let editando = null;
function abrirProveedor(p = null) {
  editando = { ...proveedorVacio(), ...(p || {}) };
  $("dlgProveedorT").textContent = p ? `Editar ${p.nombre}` : "Nuevo proveedor";
  $("proveedorBody").innerHTML = `
    <div class="g2">
      <label>Nombre o razón social<input name="nombre" required value="${esc(editando.nombre)}"></label>
      <label>RUT<input name="rut" value="${esc(editando.rut)}" placeholder="76.000.000-0"></label>
      <label>Giro<input name="giro" value="${esc(editando.giro)}"></label>
      <label>Rubros<input name="rubros" value="${esc((editando.rubros || []).join("; "))}" placeholder="Eléctricos; cables; ferretería" list="dlRubros"></label>
      <label>Dirección<input name="direccion" value="${esc(editando.direccion)}"></label>
      <label>Ciudad<input name="ciudad" value="${esc(editando.ciudad)}"></label>
      <label class="span2">Sitio web<input name="web" value="${esc(editando.web)}" placeholder="www.proveedor.cl"></label>
    </div>
    <datalist id="dlRubros">${rubrosDe(state.proveedores).map((x) => `<option value="${esc(x)}">`).join("")}</datalist>
    <p class="note">Rubros separados por punto y coma: sirven para filtrar la cartera (qué vende cada proveedor).</p>
    <fieldset><legend>Contactos</legend><div id="contactos">${(editando.contactos || []).map(filaContacto).join("")}</div>
      <button type="button" class="btn ghost sm" id="addContacto">${ic("plus")} Agregar contacto</button></fieldset>
    <label>Notas<textarea name="notas" rows="2" placeholder="Despacho, horarios, condiciones de entrega…">${esc(editando.notas)}</textarea></label>
    <p id="proveedorMsg" class="note" role="status"></p>`;
  $("btnQuitar").hidden = !(p?.id && state.perm.eliminar);
  $("dlgProveedor").showModal();
}

async function guardarProveedor(e) {
  e.preventDefault();
  const f = $("formProveedor"), msg = $("proveedorMsg");
  const principal = f.querySelector("input[name=k_principal]:checked")?.value;
  const contactos = [...f.querySelectorAll(".contacto")].map((row) => ({
    nombre: row.querySelector("[name=k_nombre]").value.trim(), cargo: row.querySelector("[name=k_cargo]").value.trim(),
    telefono: row.querySelector("[name=k_telefono]").value.trim(), correo: row.querySelector("[name=k_correo]").value.trim(),
    principal: String(principal) === row.dataset.i,
  })).filter((k) => k.nombre || k.correo || k.telefono);
  if (contactos.length && !contactos.some((k) => k.principal)) contactos[0].principal = true;
  const v = (n) => f.elements[n].value.trim();
  const datos = { id: editando.id || undefined, nombre: v("nombre"), rut: v("rut"), giro: v("giro"), rubros: v("rubros"), direccion: v("direccion"),
    ciudad: v("ciudad"), web: v("web"), notas: v("notas"), contactos };
  msg.className = "note"; msg.textContent = "Guardando…";
  try {
    const p = await state.store.guardar(validarProveedor(datos, state.proveedores));
    state.proveedores = state.proveedores.filter((x) => x.id !== p.id).concat(p).sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
    recalcular();
    $("dlgProveedor").close();
    toast(`Proveedor guardado: ${p.nombre}`);
    location.hash = `#/proveedor/${encodeURIComponent(p.id)}`;
    render();
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
}

async function quitarProveedor() {
  const n = state.compras.filter((c) => c.proveedorId === editando.id).length;
  if (!confirm(`¿Eliminar ${editando.nombre} de la cartera?${n ? ` Sus ${plural(n, "compra")} se conservan, pero quedan sin ficha.` : ""}`)) return;
  try {
    await state.store.quitar(editando.id);
    state.proveedores = state.proveedores.filter((x) => x.id !== editando.id); recalcular();
    $("dlgProveedor").close(); toast("Proveedor eliminado."); location.hash = "#/"; render();
  } catch (e) { $("proveedorMsg").className = "note err"; $("proveedorMsg").textContent = "No se pudo eliminar: " + e.message; }
}

// ---------- compras ----------
let compraEditando = null;
const conocidos = () => [...new Set(state.lineas.map((l) => l.material).filter(Boolean))].sort((a, b) => a.localeCompare(b, "es"));
function filaItem(it = {}, i = 0) {
  return `<tr data-i="${i}">
    <td><input name="i_material" value="${esc(it.material)}" placeholder="Material" list="dlMateriales" aria-label="Material"></td>
    <td class="num"><input name="i_cantidad" value="${it.cantidad != null && it.cantidad !== "" ? esc(fmtCant(it.cantidad)) : ""}" inputmode="decimal" placeholder="Cantidad" aria-label="Cantidad"></td>
    <td><select name="i_unidad" aria-label="Unidad">${opciones(UNIDADES.includes(it.unidad) || !it.unidad ? UNIDADES : [...UNIDADES, it.unidad], it.unidad || "un")}</select></td>
    <td class="num"><input name="i_precio" value="${it.precio != null && it.precio !== "" ? esc(fmtCant(it.precio)) : ""}" inputmode="decimal" placeholder="Precio neto" aria-label="Precio unitario neto"></td>
    <td class="num i-total"></td>
    <td><button type="button" class="icon-btn" data-quitar-item aria-label="Quitar línea">${ic("trash")}</button></td>
  </tr>`;
}
function leerItems() {
  return [...$("compraItems").querySelectorAll("tr[data-i]")].map((row) => ({
    material: row.querySelector("[name=i_material]").value.trim(), cantidad: num(row.querySelector("[name=i_cantidad]").value),
    unidad: row.querySelector("[name=i_unidad]").value, precio: num(row.querySelector("[name=i_precio]").value), fila: row,
  }));
}
function pintarTotales() {
  const moneda = $("formCompra").elements.moneda.value, items = leerItems();
  for (const it of items) it.fila.querySelector(".i-total").textContent = it.cantidad && it.precio ? fmtMonto(Math.round(it.cantidad * it.precio * 100) / 100, moneda) : "";
  $("compraTotal").textContent = `Total neto ${fmtMonto(totalCompra(items), moneda)}`;
}
function abrirCompra(c = null, proveedorId = "") {
  compraEditando = c;
  const d = c || { proveedorId, fecha: hoyISO(), documento: "", moneda: "CLP", items: [{}], notas: "" };
  $("dlgCompraT").textContent = c ? "Compra registrada" : "Registrar compra";
  $("compraBody").innerHTML = `
    <p class="note">¿Es para un proyecto ganado? Regístrala como gasto en <a href="/centros-costo/">Centros de costo</a>, con el RUT del proveedor: así suma al proyecto y aparece sola en este historial. Aquí van las compras sin centro de costo (bodega, oficina, stock).</p>
    <div class="g3">
      <label class="span2">Proveedor<select name="proveedorId" required>${opciones(state.proveedores.map((p) => [p.id, p.nombre]), d.proveedorId, "Elige el proveedor")}</select></label>
      <label>Fecha<input type="date" name="fecha" value="${esc(d.fecha)}" max="${esc(hoyISO())}" required></label>
      <label>Documento<input name="documento" value="${esc(d.documento)}" placeholder="Factura 1234, guía, OC…"></label>
      <label>Moneda<select name="moneda">${opciones(MONEDAS, d.moneda)}</select></label>
    </div>
    <div class="items-tabla"><table class="items compra-items"><thead><tr><th>Material</th><th class="num">Cantidad</th><th>Unidad</th><th class="num">Precio unit. neto</th><th class="num">Total</th><th><span class="sr">Quitar</span></th></tr></thead>
      <tbody id="compraItems">${(d.items?.length ? d.items : [{}]).map(filaItem).join("")}</tbody></table></div>
    <datalist id="dlMateriales">${conocidos().map((x) => `<option value="${esc(x)}">`).join("")}</datalist>
    <div class="items-pie"><button type="button" class="btn sm" id="btnAddItem">${ic("plus")} Agregar material</button><span class="grow"></span><b id="compraTotal"></b></div>
    <label>Notas<textarea name="notas" rows="2">${esc(d.notas)}</textarea></label>
    ${c?.registradoNombre ? `<p class="muted sm">Registrada por ${esc(c.registradoNombre)}${c.creado ? ` el ${esc(fechaNum(c.creado))}` : ""}.</p>` : ""}
    <p id="compraMsg" class="note" role="status"></p>`;
  $("btnQuitarCompra").hidden = !c;
  pintarTotales();
  $("dlgCompra").showModal();
}

async function guardarCompra(e) {
  e.preventDefault();
  const f = $("formCompra"), msg = $("compraMsg"), btn = f.querySelector("[type=submit]");
  const items = leerItems().map(({ fila, ...it }) => it);
  const datos = { ...(compraEditando || {}), proveedorId: f.elements.proveedorId.value, fecha: f.elements.fecha.value, documento: f.elements.documento.value,
    moneda: f.elements.moneda.value, notas: f.elements.notas.value, items };
  if (!compraEditando) Object.assign(datos, { registradoPor: state.me.email, registradoNombre: state.me.name });
  else Object.assign(datos, { modificadoPor: state.me.email, modificado: new Date().toISOString() });
  msg.className = "note"; msg.textContent = "Guardando…"; btn.disabled = true;
  try {
    const c = await state.store.guardarCompra(validarCompra(datos, state.proveedores));
    state.compras = state.compras.filter((x) => x.id !== c.id).concat(c); recalcular();
    $("dlgCompra").close();
    toast(compraEditando ? "Compra corregida." : `Compra registrada: ${c.proveedor}`);
    location.hash = `#/proveedor/${encodeURIComponent(c.proveedorId)}`;
    render();
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
  finally { btn.disabled = false; }
}
async function quitarCompra() {
  const c = compraEditando;
  if (!c || !confirm(`¿Eliminar la compra ${c.documento || "del " + fechaNum(c.fecha)} a ${c.proveedor}?`)) return;
  try {
    await state.store.quitarCompra(c.id);
    state.compras = state.compras.filter((x) => x.id !== c.id); recalcular();
    $("dlgCompra").close(); toast("Compra eliminada."); render();
  } catch (e) { $("compraMsg").className = "note err"; $("compraMsg").textContent = "No se pudo eliminar: " + e.message; }
}

// ---------- arranque ----------
function renderSetup() {
  const s = $("setup"), e = state.estado;
  const faltan = [["proveedores", cfg.listas.proveedores], ["compras", cfg.listas.compras]].filter(([k]) => e[k] === "missing").map(([, n]) => n);
  const error = Object.values(e).includes("error");
  if (!faltan.length && !error) { s.hidden = true; return; }
  s.hidden = false;
  s.innerHTML = error
    ? `<p>No se pudo leer la cartera de proveedores: ${esc(state.store.error || "error desconocido")}.</p>
       <p class="muted">Si eres jefe de proyecto, un administrador debe pulsar Proteger en Gestión de usuarios › Acceso en SharePoint › Cartera de proveedores para darte acceso.</p>`
    : `<p>Aún no ${faltan.length > 1 ? "existen las listas" : "existe la lista"} <b>${faltan.map(esc).join("</b> y <b>")}</b> en el sitio de administración (${esc(cfg.hostname + cfg.sitio)}).</p>
       ${state.perm.eliminar ? `<button class="btn primary" type="button" data-setup>Crear ${faltan.length > 1 ? "las listas" : "la lista"}</button>` : '<p class="muted">Pide a un administrador que las cree desde aquí.</p>'}`;
}

function wire() {
  document.querySelectorAll("dialog").forEach((dl) => dl.addEventListener("click", (e) => { if (e.target.closest("[data-close]")) dl.close(); }));
  $("btnNuevo").addEventListener("click", () => abrirProveedor());
  $("btnCompra").addEventListener("click", () => abrirCompra());
  $("formProveedor").addEventListener("submit", guardarProveedor);
  $("btnQuitar").addEventListener("click", quitarProveedor);
  $("formCompra").addEventListener("submit", guardarCompra);
  $("btnQuitarCompra").addEventListener("click", quitarCompra);
  $("view").addEventListener("input", (e) => {
    if (e.target.id === "fQ") { state.q = e.target.value; state.enfocar = true; render(); }
    if (e.target.id === "fMat") { state.qMat = e.target.value; state.enfocar = true; render(); }
  });
  $("view").addEventListener("change", (e) => { if (e.target.id === "fRubro") { state.rubro = e.target.value; render(); } });
  $("view").addEventListener("click", (e) => {
    const id = ruta().id;
    if (e.target.closest("#btnExcel")) exportarLista();
    if (e.target.closest("#btnExcelMat")) {
      const t = new Set(materiales(state.lineas, state.qMat).map((m) => normNombre(m.material)));
      excel(filasLineas(state.lineas.filter((l) => t.has(normNombre(l.material)))), "Materiales", "Materiales_comprados");
    }
    if (e.target.closest("#btnExcelHist")) { const p = state.proveedores.find((x) => x.id === id); excel(filasLineas(state.lineas.filter((l) => l.proveedorId === id)), "Historial", `Compras_${(p?.nombre || "proveedor").replace(/[^\wáéíóúñ]+/gi, "_")}`); }
    if (e.target.closest("#btnEditar")) abrirProveedor(state.proveedores.find((x) => x.id === id));
    if (e.target.closest("#btnCompraFicha")) abrirCompra(null, id);
    const k = e.target.closest("[data-compra]"); if (k) abrirCompra(state.compras.find((c) => c.id === k.dataset.compra));
  });
  $("dlgProveedor").addEventListener("click", (e) => {
    if (e.target.closest("#addContacto")) { const box = $("contactos"); box.insertAdjacentHTML("beforeend", filaContacto({ principal: !box.children.length }, Date.now())); box.lastElementChild.querySelector("input").focus(); }
    const q = e.target.closest("[data-quitar-contacto]"); if (q) q.closest(".contacto").remove();
  });
  $("dlgCompra").addEventListener("click", (e) => {
    if (e.target.closest("#btnAddItem")) { const tb = $("compraItems"); tb.insertAdjacentHTML("beforeend", filaItem({}, Date.now())); tb.lastElementChild.querySelector("input").focus(); }
    const q = e.target.closest("[data-quitar-item]"); if (q) { q.closest("tr").remove(); pintarTotales(); }
  });
  $("dlgCompra").addEventListener("input", pintarTotales);
  $("dlgCompra").addEventListener("change", pintarTotales);
  $("setup").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-setup]"); if (!b) return;
    b.disabled = true;
    try { await state.store.crearListas(); state.estado = await state.store.estado(); renderSetup(); render(); toast("Listas creadas en el sitio de administración."); }
    catch (err) { b.disabled = false; banner("No se pudieron crear las listas: " + err.message, true); }
  });
}

// Gastos de Centros de costo (GastosCC, sitio de administración): se leen después de mostrar la cartera. Sin acceso
// a esa lista, el historial queda sólo con las compras registradas aquí.
async function cargarGastos(api) {
  try {
    if (DEMO) {
      const { datosDemo } = await import("/centros-costo/demo.js");
      state.gastos = datosDemo().gastos;
    } else {
      const { CentrosStore } = await import("/centros-costo/datos.js");
      const cc = new CentrosStore(api);
      state.gastos = (await cc.gastosL.list()) ? await cc.gastos() : [];
    }
    state.gastosEstado = "ok";
  } catch (e) { console.warn("No se pudieron leer los gastos de Centros de costo", e); state.gastosEstado = "sin"; }
  recalcular();
  if (!document.querySelector("dialog[open]") && !$("view").contains(document.activeElement)) { const y = window.scrollY; render(); window.scrollTo(0, y); }
  else if (!document.querySelector("dialog[open]")) render();
}

async function main() {
  wire();
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  if (!acc) { $("sub").textContent = "Inicia sesión"; await auth.login(); return; }
  let roles, api = null;
  if (DEMO) {
    const como = P.get("como");
    const u = DEMO_USERS.find((x) => como && x.correo.startsWith(como)) || DEMO_USERS[0];
    state.account = { email: u.correo, name: u.nombre };
    roles = new MockRoleRegistry(DEMO_USERS);
    const { datosDemo } = await import("./demo.js");
    state.store = new MockProveedoresStore(datosDemo());
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint.");
  } else {
    const g = new GraphLibrary(auth);
    api = (u, o) => g.api(u, o);
    state.account = { email: acc.username, name: acc.name };
    roles = new RoleRegistry(api);
    state.store = new ProveedoresStore(api, cfg);
  }
  $("userName").textContent = state.account.name || state.account.email;
  $("sub").textContent = "Cargando…";
  const [who, estado] = await Promise.all([roles.whoAmI(state.account).catch(() => null), state.store.estado()]);
  state.me = { email: state.account.email, name: who?.user?.name || state.account.name, role: who?.user?.role };
  state.perm = permisosProveedores(state.me);
  // Jefes de proyecto y administradores (mismo criterio que la Cartera de clientes). Sin rol leído, no se muestra nada.
  if (!state.perm.ver) {
    $("sub").textContent = "Sin acceso"; $("head").hidden = true;
    $("view").innerHTML = `<div class="empty">La cartera de proveedores es para jefes de proyecto y administradores.
      ${who ? "" : "No se pudo leer tu rol; revisa la conexión y vuelve a intentar. "}<a href="/plataforma/">Volver al portal</a></div>`;
    return;
  }
  state.estado = estado;
  renderSetup();
  try {
    const [proveedores, compras] = await Promise.all([
      estado.proveedores === "ok" ? state.store.proveedores() : [],
      estado.compras === "ok" ? state.store.compras() : [],
    ]);
    Object.assign(state, { proveedores, compras });
  } catch (e) { banner("No se pudo leer la cartera: " + e.message, true); }
  recalcular();
  $("sub").textContent = state.perm.eliminar ? "Administrador" : "Jefe de proyecto";
  render();
  cargarGastos(api);
}

main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
