// Mantenciones para clientes (/mantenciones/): bitácora técnica e informes mensuales de los servicios de mantención
// (pedido de Ignacio, 2026-12-15). Los clientes sólo consultan; el equipo de Absolute registra los meses, sube los
// informes en PDF e importa la bitácora en Excel.
//
// Qué ve cada uno lo decide SharePoint: sólo se leen los sitios de /config/mantenciones.js a los que la persona tiene
// acceso (al cliente se le invita sólo al sitio de su contrato). Ver /mantenciones/README.md.
// Modo demo: ?demo=1 (&como=cliente = invitado que sólo consulta; &como=ana = ingeniera que registra).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS } from "/sharepoint/roles.js";
import { leerPdf } from "./indice.js";
import { sugerirPalabras } from "./sugerencias.js";
import {
  mantencionesConfig, permisosMantenciones, MantencionesStore, MockMantencionesStore, etiquetaPeriodo, validarContrato, validarRegistro,
  buscarRegistros, areasDe, aniosDe, resumenContrato, historial, parseLista, informeDeArchivo, siguienteInforme, siguientePeriodo, registroPorInforme, contratoVacio,
} from "./datos.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = mantencionesConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const plural = (n, s, p = s + "s") => `${n} ${n === 1 ? s : p}`;
const opciones = (list, sel, vacio) => (vacio !== undefined ? `<option value="">${esc(vacio)}</option>` : "") + list.map((o) => {
  const [v, t] = Array.isArray(o) ? o : [o, o];
  return `<option value="${esc(v)}"${String(v) === String(sel ?? "") ? " selected" : ""}>${esc(t)}</option>`;
}).join("");
const mb = (n) => (n ? `${(n / 1048576).toLocaleString("es-CL", { maximumFractionDigits: 1 })} MB` : "");
// Página de creación de informes de un mes (conserva el modo demo).
function urlInforme(r) {
  const q = new URLSearchParams(location.search);
  if (state.sitio) q.set("sitio", state.sitio);
  if (r?.contrato) q.set("contrato", r.contrato);
  if (r?.periodo) q.set("periodo", r.periodo);
  return `informe.html${q.toString() ? `?${q}` : ""}`;
}
const mesActual = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; };

const state = {
  store: null, me: null, perm: permisosMantenciones(null), estado: [],
  q: "", contrato: "", anio: "", area: "",
  // Cliente elegido (un sitio de mantención por cliente). Las vistas sólo muestran lo de ese sitio.
  sitio: "", todos: { contratos: [], registros: [] },
};
// state.contratos y state.registros son los del sitio elegido; al asignarlos se actualiza la lista completa.
const sitioDe = (x) => x.sitio || state.todos.contratos.find((c) => c.codigo === x.contrato)?.sitio || "";
for (const k of ["contratos", "registros"]) {
  Object.defineProperty(state, k, {
    get() { return state.sitio ? state.todos[k].filter((x) => sitioDe(x) === state.sitio) : state.todos[k]; },
    set(v) { state.todos[k] = state.sitio ? state.todos[k].filter((x) => sitioDe(x) !== state.sitio).concat(v) : v; },
  });
}

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const sitiosOk = () => state.estado.filter((s) => s.contratos === "ok" && s.bitacora === "ok");
const contratoDe = (codigo) => state.contratos.find((c) => c.codigo === codigo);
// Contratos que se ven en los filtros: los de la lista y los que sólo aparecen en la bitácora.
const codigos = () => [...new Set([...state.contratos.map((c) => c.codigo), ...state.registros.map((r) => r.contrato)])];
const nombreContrato = (codigo) => { const c = contratoDe(codigo); return c ? `${c.cliente} · ${c.codigo}` : codigo; };

// ---------- resaltado (sin distinguir tildes ni mayúsculas) ----------
const sinTilde = (ch) => ch.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
function resaltar(texto, q) {
  const s = String(texto ?? ""), t = String(q || "").trim().split(/\s+/).map((w) => [...w].map(sinTilde).join("")).filter(Boolean);
  if (!t.length) return esc(s);
  const chars = [...s], plano = chars.map(sinTilde);
  if (plano.some((c) => c.length !== 1)) return esc(s);
  const base = plano.join(""), marca = new Array(chars.length).fill(false);
  for (const w of t) for (let i = base.indexOf(w); i >= 0; i = base.indexOf(w, i + 1)) {
    if (i > 0 && /[a-z0-9ñ]/.test(base[i - 1])) continue; // sólo al comienzo de una palabra, como la búsqueda
    for (let k = i; k < i + w.length; k++) marca[k] = true;
  }
  let out = "", abierta = false;
  chars.forEach((c, i) => {
    if (marca[i] && !abierta) { out += "<mark>"; abierta = true; }
    if (!marca[i] && abierta) { out += "</mark>"; abierta = false; }
    out += esc(c);
  });
  return out + (abierta ? "</mark>" : "");
}

// ---------- navegación ----------
function ruta() { const [vista] = location.hash.replace(/^#\/?/, "").split("/"); return vista || "bitacora"; }
window.addEventListener("hashchange", () => { const ir = state.irA; if (!ir) window.scrollTo(0, 0); render(); });

function render() {
  const vista = ruta(), v = $("view");
  $("headActs").hidden = !state.perm.editar || !sitiosOk().length;
  if (!sitiosOk().length) { v.innerHTML = vistaSinContratos(); return; }
  if (sitiosOk().length > 1 && !state.sitio) {
    $("headActs").hidden = true;
    v.innerHTML = `<div class="empty"><p>Elige el cliente cuyas mantenciones quieres ver.</p><p><button class="btn primary" type="button" id="btnElegirSitio">Elegir cliente</button></p></div>`;
    return;
  }
  v.innerHTML = vista === "informes" ? vistaInformes() : vista === "historial" ? vistaHistorial() : vista === "contratos" ? vistaContratos() : vistaBitacora();
  // Desde el historial: lleva al mes elegido en la bitácora y lo marca un momento.
  if (state.irA && vista === "bitacora") {
    const el = document.getElementById(`m-${state.irA}`);
    if (el) { el.scrollIntoView({ block: "start" }); el.classList.add("destacado"); setTimeout(() => el.classList.remove("destacado"), 2200); }
    state.irA = null;
  }
  if (state.enfocar) { const q = $("fQ"); if (q) { q.focus(); q.setSelectionRange(q.value.length, q.value.length); } }
  state.enfocar = false;
}
const tabs = (actual) => `<nav class="tabs" aria-label="Vistas">
  <a href="#/"${actual === "bitacora" ? ' aria-current="page"' : ""}>Bitácora</a>
  <a href="#/historial"${actual === "historial" ? ' aria-current="page"' : ""}>Historial</a>
  <a href="#/informes"${actual === "informes" ? ' aria-current="page"' : ""}>Informes <span class="muted">${state.registros.filter((r) => r.archivo && (!state.contrato || r.contrato === state.contrato)).length}</span></a>
  <a href="#/contratos"${actual === "contratos" ? ' aria-current="page"' : ""}>${state.perm.editar ? "Contratos y acceso" : "Contrato"}</a></nav>`;

function vistaSinContratos() {
  if (state.perm.interno) return `<p class="empty">Aún no hay sitios de mantención listos. Revisa los avisos de arriba.</p>`;
  return `<div class="empty"><p><b>No tienes contratos de mantención asignados.</b></p>
    <p>Si eres cliente de Absolute Control, pide a tu contacto que te dé acceso con este mismo correo (${esc(state.me?.email || "")}).</p>
    <p><a href="/plataforma/">Volver al portal</a></p></div>`;
}

// Filtros comunes (contrato, búsqueda, año y área).
function filtros({ buscar = true } = {}) {
  const cods = codigos(), base = state.registros.filter((r) => !state.contrato || r.contrato === state.contrato);
  return `<div class="bar filtros">
    ${buscar ? `<label class="search">${ic("search")}<input id="fQ" type="search" value="${esc(state.q)}" placeholder="Buscar tema técnico, equipo o tag (ej. OPC UA, ET200SP, CV-01)" aria-label="Buscar en la bitácora"></label>` : ""}
    ${cods.length > 1 ? `<select id="fContrato" aria-label="Contrato">${opciones(cods.map((c) => [c, nombreContrato(c)]), state.contrato, "Todos los contratos")}</select>` : ""}
    <select id="fAnio" aria-label="Año">${opciones(aniosDe(base), state.anio, "Todos los años")}</select>
    ${buscar ? `<select id="fArea" aria-label="Área">${opciones(areasDe(base), state.area, "Todas las áreas")}</select>` : ""}
  </div>`;
}

// ---------- bitácora ----------
function fichaContrato(codigo) {
  const c = contratoDe(codigo), r = resumenContrato(state.registros, codigo);
  if (!c) return "";
  return `<section class="card contrato-card">
    <div><p class="eyebrow">${esc(c.cliente)}</p><h2>${esc(c.servicio || "Servicio de mantención")}</h2>
      <p class="muted">${[c.codigo && `Contrato ${c.codigo}`, c.planta].filter(Boolean).map(esc).join(" · ")}</p></div>
    <dl class="kpis-mini">
      <div><dt>Meses</dt><dd>${r.meses}</dd></div>
      <div><dt>Informes</dt><dd>${r.conPdf}</dd></div>
      <div><dt>Desde</dt><dd>${esc(r.desde ? etiquetaPeriodo(r.desde) : "—")}</dd></div>
    </dl></section>`;
}
// Secciones plegadas por mes (se recuerdan en este navegador).
const CLAVE_PLEGADOS = "mantenciones.temasPlegados";
const plegados = new Set((() => { try { return JSON.parse(localStorage.getItem(CLAVE_PLEGADOS) || "[]"); } catch { return []; } })());
function guardarPlegados() { try { localStorage.setItem(CLAVE_PLEGADOS, JSON.stringify([...plegados])); } catch { /* sin almacenamiento */ } }

// Temas: la clave es el id del mes; trabajos: "t:" + id.
const claveTrabajos = (id) => `t:${id}`;
const clavesPlegables = (r) => [r.temas?.length && r.id, r.trabajos?.length && claveTrabajos(r.id)].filter(Boolean);
// Sección plegable de un mes. Al buscar, si coincide algo dentro se muestra aunque esté plegada.
function seccionPlegable(clave, titulo, que, n, coincide, cuerpo, clase, icono = "") {
  const abierto = !plegados.has(clave) || coincide;
  return `<div class="${clase}${abierto ? "" : " plegado"}"><button type="button" class="temas-t temas-btn" data-plegar-sec="${esc(clave)}" aria-expanded="${abierto}"
    title="${abierto ? "Plegar" : "Desplegar"} ${que} de este mes">${ic(abierto ? "chevron-down" : "chevron-right")}${icono} ${titulo} <span class="muted">${n}</span></button>
    ${abierto ? cuerpo : ""}</div>`;
}
function tarjetaMes({ registro: r, trabajos: tm, palabras: pm, temas: tem = [] }) {
  const q = state.q, buscando = !!q.trim();
  const pal = (r.palabras || []).map((p, i) => `<span class="chip${buscando && pm.includes(i) ? " hit" : ""}">${resaltar(p, q)}</span>`).join("");
  const trab = (r.trabajos || []).map((t, i) => `<li class="${buscando && !tm.includes(i) ? "dim" : ""}">
      ${t.area ? `<span class="area">${esc(t.area)}</span>` : ""}<span>${resaltar(t.descripcion, q)}</span></li>`).join("");
  const temas = (r.temas || []).map((x, i) => `<li class="${buscando && !tem.includes(i) ? "dim" : ""}">${resaltar(x, q)}</li>`).join("");
  const enl = (r.enlaces || []).map((u) => `<a href="${esc(u)}" target="_blank" rel="noopener">${ic("link")} ${esc(u.replace(/^https?:\/\//, "").slice(0, 60))}</a>`).join("");
  return `<article class="mes" id="m-${esc(r.id)}">
    <header class="mes-head">
      <div class="mes-t"><h3>${esc(etiquetaPeriodo(r.periodo))}</h3>
        <span class="muted">${[r.informe && `Informe ${resaltar(r.informe, q)}`, codigos().length > 1 && !state.contrato && esc(nombreContrato(r.contrato))].filter(Boolean).join(" · ")}</span></div>
      <div class="mes-acts">
        ${r.archivo ? `<button type="button" class="btn sm primary" data-pdf="${esc(r.id)}">${ic("file-text")} Ver informe</button>` : `<span class="muted sm">${r.informe ? "Informe aún no publicado" : ""}</span>`}
        ${state.perm.editar ? `<a class="btn sm" href="${esc(urlInforme(r))}" title="Abrir la creación del informe de este mes">${ic("camera")} Editar informe</a>
          <button type="button" class="icon-btn" data-editar="${esc(r.id)}" aria-label="Editar datos de ${esc(etiquetaPeriodo(r.periodo))} en la bitácora" title="Editar datos del mes (palabras clave, trabajos, PDF)">${ic("pencil")}</button>` : ""}
      </div>
    </header>
    ${pal ? `<div class="chips pal">${pal}</div>` : ""}
    ${temas ? seccionPlegable(r.id, "Temas del informe", "los temas", r.temas.length, buscando && tem.length > 0, `<ul>${temas}</ul>`, "temas", ic("file-text")) : ""}
    ${trab ? seccionPlegable(claveTrabajos(r.id), "Trabajos realizados", "los trabajos", r.trabajos.length, buscando && tm.length > 0, `<ol class="trabajos">${trab}</ol>`, "trabajos-sec") : ""}
    ${enl ? `<div class="enlaces">${enl}</div>` : ""}
  </article>`;
}
function vistaBitacora() {
  const res = buscarRegistros(state.registros, state, state.contratos);
  const cods = codigos(), uno = state.contrato || (cods.length === 1 ? cods[0] : "");
  const total = state.registros.filter((r) => !state.contrato || r.contrato === state.contrato).length;
  let anioPrevio = "";
  const cards = res.map((x) => {
    const a = x.registro.periodo.slice(0, 4), sep = a !== anioPrevio ? `<h2 class="anio">${a}</h2>` : "";
    anioPrevio = a;
    return sep + tarjetaMes(x);
  }).join("");
  const filtrando = state.q.trim() || state.anio || state.area;
  const claves = res.flatMap((x) => clavesPlegables(x.registro)), todosPlegados = claves.length > 0 && claves.every((k) => plegados.has(k));
  return `${tabs("bitacora")}
    ${uno ? fichaContrato(uno) : ""}
    ${filtros()}
    <p class="conteo muted">${filtrando ? `${plural(res.length, "mes", "meses")} de ${total} coinciden${res.length ? "" : "."}` : `${plural(total, "mes", "meses")} registrados`}
      ${filtrando ? ` · <button type="button" class="linkish" id="btnLimpiar">Limpiar búsqueda</button>` : ""}
      ${claves.length ? ` · <button type="button" class="linkish" id="btnTemasTodos" data-plegar="${todosPlegados ? "" : "1"}" title="Temas del informe y trabajos realizados de todos los meses">${todosPlegados ? "Desplegar" : "Plegar"} temas y trabajos</button>` : ""}</p>
    <div class="meses">${cards || `<p class="empty">${total ? "Ningún mes coincide con la búsqueda. Prueba con otra palabra o quita los filtros." : state.perm.editar ? "Aún no hay meses registrados: importa la bitácora en Excel o registra el primer mes." : "Aún no hay meses publicados."}</p>`}</div>`;
}

// ---------- historial (línea de tiempo gráfica) ----------
const MES_CORTO = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];
function vistaHistorial() {
  const h = historial(state.registros, state), t = h.totales, base = state.registros.filter((r) => !state.contrato || r.contrato === state.contrato);
  const cods = codigos(), uno = state.contrato || (cods.length === 1 ? cods[0] : "");
  const nivel = (n) => (!n ? 0 : Math.min(4, Math.ceil((n / (h.max || 1)) * 4)));
  const celda = (m) => {
    if (!m.registro) return `<span class="hm vacio" role="gridcell" aria-label="${esc(etiquetaPeriodo(m.periodo))}: sin registro"></span>`;
    const areas = Object.entries(m.areas).sort((a, b) => b[1] - a[1]).map(([a, n]) => `${a} ${n}`).join(", ");
    const tip = [etiquetaPeriodo(m.periodo), plural(m.trabajos, "trabajo"), areas, m.pdf ? "Informe publicado" : "Sin informe en PDF"].filter(Boolean).join(" · ");
    return `<button type="button" class="hm n${nivel(m.trabajos)}" role="gridcell" data-ir="${esc(m.registro.id)}" data-tip="${esc(tip)}" aria-label="${esc(tip)}">
      <b>${m.trabajos || ""}</b>${m.pdf ? '<i class="pdf-dot" aria-hidden="true"></i>' : ""}</button>`;
  };
  const filas = h.anios.map((a) => `<div class="hm-fila" role="row"><span class="hm-anio" role="rowheader">${a.anio}</span>${a.meses.map(celda).join("")}</div>`).join("");
  const maxA = Math.max(1, ...h.porArea.map((x) => x.n));
  const barras = h.porArea.map((x) => `<button type="button" class="barra${state.area === x.area ? " activa" : ""}" data-area="${esc(x.area)}" aria-pressed="${state.area === x.area}"
      title="${state.area === x.area ? "Quitar el filtro" : `Ver sólo ${esc(x.area)} en la línea de tiempo`}">
      <span class="b-et">${esc(x.area)}</span><span class="b-pista"><span class="b-val" style="width:${(x.n / maxA) * 100}%"></span></span><span class="b-n">${x.n}</span></button>`).join("");
  const kpi = (n, t2) => `<div class="kpi-h"><b>${n}</b><span>${t2}</span></div>`;
  return `${tabs("historial")}
    ${uno ? fichaContrato(uno) : ""}
    <div class="bar filtros">
      ${cods.length > 1 ? `<select id="fContrato" aria-label="Contrato">${opciones(cods.map((c) => [c, nombreContrato(c)]), state.contrato, "Todos los contratos")}</select>` : ""}
      <select id="fArea" aria-label="Área">${opciones(areasDe(base), state.area, "Todas las áreas")}</select>
    </div>
    <div class="kpis-h">${kpi(t.meses, "meses con servicio")}${kpi(t.trabajos, "trabajos realizados")}${kpi(t.informes, "informes publicados")}${kpi(t.areas, t.areas === 1 ? "área atendida" : "áreas atendidas")}</div>
    <section class="card hist-card">
      <div class="card-head"><h3>Línea de tiempo${state.area ? ` · ${esc(state.area)}` : ""}</h3><span class="muted sm">Toca un mes para ver qué se hizo</span></div>
      ${filas ? `<div class="hm-scroll"><div class="hm-grid" role="grid" aria-label="Trabajos realizados por mes">
        <div class="hm-fila hm-cab" role="row"><span></span>${MES_CORTO.map((m) => `<span role="columnheader">${m}</span>`).join("")}</div>${filas}</div></div>
        <div class="hm-leyenda"><span class="ley">Menos ${[1, 2, 3, 4].map((n) => `<i class="hm n${n}"></i>`).join("")} Más trabajos</span>
          <span class="ley"><i class="hm n2"><i class="pdf-dot"></i></i> Con informe PDF</span>
          <span class="ley"><i class="hm vacio"></i> Sin registro</span></div>` : '<p class="empty">Aún no hay meses registrados.</p>'}
    </section>
    ${barras ? `<section class="card hist-card"><div class="card-head"><h3>Trabajos por área</h3><span class="muted sm">${state.area ? "Toca de nuevo para ver todas" : "Toca un área para filtrar"}</span></div>
      <div class="barras">${barras}</div></section>` : ""}`;
}

// ---------- informes ----------
function vistaInformes() {
  const lista = state.registros.filter((r) => (!state.contrato || r.contrato === state.contrato) && (!state.anio || r.periodo.startsWith(state.anio))
    && (r.archivo || (state.perm.editar && r.informe))).sort((a, b) => b.periodo.localeCompare(a.periodo));
  const varios = codigos().length > 1 && !state.contrato;
  const filas = lista.map((r) => `<tr>
      <td data-label="Mes" class="c-mes"><b>${esc(etiquetaPeriodo(r.periodo))}</b></td>
      <td data-label="N° de informe">${esc(r.informe || "—")}</td>
      ${varios ? `<td data-label="Contrato">${esc(nombreContrato(r.contrato))}</td>` : ""}
      <td data-label="Archivo" class="c-acc">${r.archivo
        ? `<button type="button" class="btn sm" data-pdf="${esc(r.id)}">${ic("eye")} Ver</button>
           <button type="button" class="btn sm ghost" data-bajar="${esc(r.id)}" title="Descargar ${esc(r.archivo.nombre)}">${ic("download")} ${esc(mb(r.archivo.tamano))}</button>`
        : `<span class="muted sm">Falta el PDF</span> <button type="button" class="linkish" data-editar="${esc(r.id)}">Subir</button>`}
        ${state.perm.editar ? `<a class="btn sm ghost" href="${esc(urlInforme(r))}">${ic("camera")} Editar informe</a>` : ""}</td>
    </tr>`).join("");
  return `${tabs("informes")}
    ${filtros({ buscar: false })}
    ${filas ? `<div class="table-wrap"><table class="grid informes"><thead><tr><th>Mes</th><th>N° de informe</th>${varios ? "<th>Contrato</th>" : ""}<th>Archivo</th></tr></thead>
      <tbody>${filas}</tbody></table></div>` : `<p class="empty">Aún no hay informes publicados.</p>`}`;
}

// ---------- contratos y acceso ----------
const urlSitio = (sitio) => `https://${cfg.hostname}${sitio}`;
function vistaContratos() {
  const ed = state.perm.editar;
  const cards = state.contratos.map((c) => {
    const r = resumenContrato(state.registros, c.codigo);
    return `<div class="card contrato-fila">
      <div class="grow"><b>${esc(c.cliente)}</b> <span class="muted">· ${esc(c.codigo)}</span>
        <p class="muted sm">${[c.servicio, c.planta].filter(Boolean).map(esc).join(" · ") || "&nbsp;"}</p>
        <p class="muted sm">${plural(r.meses, "mes", "meses")} · ${plural(r.conPdf, "informe")}${r.desde ? ` · ${esc(etiquetaPeriodo(r.desde))} a ${esc(etiquetaPeriodo(r.hasta))}` : ""}${cfg.sitios.length > 1 ? ` · ${esc(c.sitio)}` : ""}</p></div>
      ${ed ? `<button type="button" class="btn sm" data-contrato="${esc(c.id)}">${ic("pencil")} Editar</button>` : ""}
    </div>`;
  }).join("");
  const acceso = ed ? `<section class="card ayuda-acceso">
      <h3>${ic("users")} Cómo dar acceso a un cliente</h3>
      <ol>
        <li>Invítalo como <b>invitado</b> del Microsoft 365 de Absolute con su correo de empresa (Centro de administración de Microsoft 365 › Usuarios › Usuarios invitados, o desde SharePoint al compartir el sitio).</li>
        <li>Agrégalo con permiso de <b>Lectura</b> (grupo <i>Visitantes</i>) sólo en el sitio de su contrato:
          ${sitiosOk().map((s) => `<a href="${esc(urlSitio(s.sitio))}/_layouts/15/user.aspx" target="_blank" rel="noopener">${esc(s.sitio)}</a>`).join(", ")}.</li>
        <li>Envíale el enlace <a href="/plataforma/">${esc(location.origin)}/plataforma/</a>. Entra con su correo y en el portal verá sólo Mantenciones.</li>
      </ol>
      <p class="note">El cliente no se registra en Gestión de usuarios: así no puede leer la lista de usuarios ni nada del sitio de administración.
        Para que un cliente no vea los contratos de otro, cada cliente va en su propio sitio (se agregan en <code>/config/mantenciones.js</code>).</p>
    </section>` : "";
  return `${tabs("contratos")}
    ${ed ? `<div class="bar"><span class="grow"></span><button type="button" class="btn primary" id="btnNuevoContrato">${ic("plus")} Nuevo contrato</button></div>` : ""}
    <div class="contratos">${cards || `<p class="empty">Aún no hay contratos.${ed ? " Crea el primero o impórtalo con la bitácora en Excel." : ""}</p>`}</div>
    ${acceso}`;
}

// ---------- ver informe ----------
let pdfUrl = null;
async function verPdf(r, descargar = false) {
  if (!r?.archivo) return;
  const titulo = `${etiquetaPeriodo(r.periodo)}${r.informe ? ` · ${r.informe}` : ""}`;
  const movil = matchMedia("(max-width: 760px)").matches || /Android|iPhone|iPad/i.test(navigator.userAgent);
  if (!descargar && !movil) {
    $("dlgPdfT").textContent = titulo;
    $("pdfActs").innerHTML = "";
    $("pdfBody").innerHTML = `<p class="empty">${ic("spinner")} Abriendo el informe…</p>`;
    $("dlgPdf").showModal();
  } else toast("Descargando el informe…");
  try {
    const blob = await state.store.pdf(r.archivo);
    if (pdfUrl) URL.revokeObjectURL(pdfUrl);
    pdfUrl = URL.createObjectURL(new Blob([blob], { type: "application/pdf" }));
    const nombre = r.archivo.nombre || `${r.informe || r.periodo}.pdf`;
    if (descargar || movil) {
      const a = document.createElement("a"); a.href = pdfUrl; a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
      return;
    }
    $("pdfActs").innerHTML = `<a class="btn sm ghost" href="${pdfUrl}" download="${esc(nombre)}">${ic("download")} Descargar</a>
      <a class="btn sm ghost" href="${pdfUrl}" target="_blank" rel="noopener">${ic("external")} Pestaña nueva</a>
      ${state.perm.interno && r.archivo.webUrl ? `<a class="btn sm ghost" href="${esc(r.archivo.webUrl)}" target="_blank" rel="noopener">${ic("folder-open")} SharePoint</a>` : ""}`;
    $("pdfBody").innerHTML = `<iframe title="${esc(titulo)}" src="${pdfUrl}#view=FitH"></iframe>`;
  } catch (e) {
    const msg = e.status === 403 || e.status === 404 ? "No tienes acceso a este informe o ya no está en SharePoint." : e.message;
    if ($("dlgPdf").open) $("pdfBody").innerHTML = `<p class="empty err">No se pudo abrir el informe: ${esc(msg)}</p>`;
    else banner("No se pudo abrir el informe: " + msg, true);
  }
}

// ---------- registrar / editar mes ----------
let editando = null;
const filaTrabajo = (t = {}, areas = []) => `<div class="trabajo">
    <input name="t_area" value="${esc(t.area)}" placeholder="Área" list="dlAreas" aria-label="Área">
    <textarea name="t_desc" rows="2" placeholder="Qué se hizo (ej. Se instala WinCC OPC UA Server y se prueba la lectura desde Matrikon)" aria-label="Descripción">${esc(t.descripcion)}</textarea>
    <button type="button" class="icon-btn" data-quitar-trabajo aria-label="Quitar trabajo">${ic("trash")}</button>
  </div>`;
function contratosEditables() { return state.contratos.filter((c) => sitiosOk().some((s) => s.sitio === c.sitio)); }
function abrirRegistro(r = null) {
  const cs = contratosEditables();
  if (!cs.length) { banner("Primero crea un contrato en la pestaña Contratos y acceso (o importa la bitácora en Excel).", true); location.hash = "#/contratos"; return; }
  const contrato = r?.contrato || state.contrato || cs[0].codigo;
  const ultimo = state.registros.filter((x) => x.contrato === contrato).sort((a, b) => b.periodo.localeCompare(a.periodo))[0];
  editando = r ? structuredClone(r) : { contrato, periodo: ultimo ? siguientePeriodo(ultimo.periodo) : mesActual(), informe: siguienteInforme(state.registros, contrato),
    palabras: [], trabajos: [{}, {}], enlaces: [], archivo: null };
  $("dlgRegistroT").textContent = r ? `Editar ${etiquetaPeriodo(r.periodo)}` : "Registrar mes";
  const li = $("lnkInforme"); li.hidden = !r; if (r) li.href = urlInforme(r);
  $("registroBody").innerHTML = `
    <div class="g3">
      <label>Contrato<select name="contrato" ${r ? "disabled" : ""}>${opciones(cs.map((c) => [c.codigo, `${c.cliente} · ${c.codigo}`]), editando.contrato)}</select></label>
      <label>Mes<input name="periodo" type="month" required value="${esc(editando.periodo)}"></label>
      <label>N° de informe<input name="informe" value="${esc(editando.informe)}" placeholder="042401_INFMAN_024 REV.1"></label>
    </div>
    <label>Temas del informe <span class="muted sm">(títulos del índice del PDF, uno por línea; se llenan solos al elegir el PDF)</span>
      <textarea name="temas" rows="3" placeholder="Instalación de herramientas OPC UA Server en PC&#10;Servicio OpcUaServerWinCCPro">${esc((editando.temas || []).join("\n"))}</textarea></label>
    <label>Palabras clave <span class="muted sm">(una por línea: equipos, tags, protocolos, temas)</span>
      <textarea name="palabras" rows="3" placeholder="OPC UA&#10;ET200SP&#10;Interlock bombas">${esc((editando.palabras || []).join("\n"))}</textarea></label>
    <div class="sugeridas" id="sugeridas">${editando.archivo ? `<button type="button" class="btn ghost sm" id="btnSugerir">${ic("search")} Sugerir palabras clave desde el informe</button>` : ""}</div>
    <fieldset><legend>Trabajos realizados</legend>
      <div id="trabajos">${(editando.trabajos?.length ? editando.trabajos : [{}]).map((t) => filaTrabajo(t)).join("")}</div>
      <button type="button" class="btn ghost sm" id="addTrabajo">${ic("plus")} Agregar trabajo</button></fieldset>
    <datalist id="dlAreas">${areasDe(state.registros).map((a) => `<option value="${esc(a)}">`).join("")}</datalist>
    <label>Enlaces de interés <span class="muted sm">(uno por línea, opcional)</span>
      <textarea name="enlaces" rows="2" placeholder="https://support.industry.siemens.com/…">${esc((editando.enlaces || []).join("\n"))}</textarea></label>
    <div class="archivo-pdf">
      <b>Informe en PDF</b>
      <div id="pdfActual">${editando.archivo ? `<span>${ic("file-text")} ${esc(editando.archivo.nombre)} <span class="muted sm">${esc(mb(editando.archivo.tamano))}</span></span>
        <button type="button" class="linkish" id="quitarPdf">Quitar del mes</button>` : '<span class="muted sm">Sin PDF</span>'}</div>
      <label class="btn sm">${ic("upload")} ${editando.archivo ? "Reemplazar PDF" : "Elegir PDF"}<input type="file" name="pdf" accept="application/pdf,.pdf" hidden></label>
      <span id="pdfNuevo" class="muted sm"></span>
    </div>
    <p id="registroMsg" class="note" role="status"></p>`;
  $("btnQuitarRegistro").hidden = !(r?.id && state.perm.eliminar);
  $("dlgRegistro").showModal();
}
async function guardarRegistro(e) {
  e.preventDefault();
  const f = $("formRegistro"), msg = $("registroMsg"), v = (n) => f.elements[n].value.trim();
  const trabajos = [...f.querySelectorAll(".trabajo")].map((row) => ({ area: row.querySelector("[name=t_area]").value.trim().toUpperCase(), descripcion: row.querySelector("[name=t_desc]").value.trim() }));
  const contrato = editando.id ? editando.contrato : v("contrato");
  const c = contratoDe(contrato);
  const datos = { ...editando, contrato, sitio: editando.sitio || c?.sitio, periodo: v("periodo"), informe: v("informe"), temas: v("temas"), palabras: v("palabras"), trabajos, enlaces: v("enlaces") };
  const file = f.elements.pdf.files[0];
  msg.className = "note";
  try {
    const val = validarRegistro({ ...datos, archivo: datos.archivo || (file ? { pendiente: true } : null) }, state.registros);
    if (file) {
      msg.textContent = "Subiendo el PDF…";
      val.archivo = await state.store.subirInforme(val.sitio, val.contrato, file, `${val.informe || val.periodo}.pdf`, (p) => { msg.textContent = `Subiendo el PDF… ${Math.round(p * 100)} %`; });
    }
    msg.textContent = "Guardando…";
    const g = await state.store.guardarRegistro(val);
    state.registros = state.registros.filter((x) => x.id !== g.id).concat(g);
    $("dlgRegistro").close(); toast(`${etiquetaPeriodo(g.periodo)} guardado.`); render();
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
}
async function quitarRegistro() {
  if (!editando?.id || !confirm(`¿Eliminar ${etiquetaPeriodo(editando.periodo)} de la bitácora? El PDF queda en SharePoint.`)) return;
  try { await state.store.quitarRegistro(editando); state.registros = state.registros.filter((x) => x.id !== editando.id); $("dlgRegistro").close(); toast("Mes eliminado."); render(); }
  catch (err) { $("registroMsg").className = "note err"; $("registroMsg").textContent = err.message; }
}

// Lee el PDF (temas del índice y texto) y muestra las palabras clave sugeridas, que se agregan con un toque.
async function analizarEnDialogo(blob, nombre) {
  const f = $("formRegistro"), nota = $("pdfNuevo"), box = $("sugeridas");
  if (nombre) nota.textContent = `${nombre} · analizando el informe…`;
  box.innerHTML = `<span class="muted sm">${ic("spinner")} Analizando el informe para sugerir palabras clave…</span>`;
  const { temas, texto } = await leerPdf(blob);
  if (!f.isConnected || !$("dlgRegistro").open) return;
  if (temas.length && !f.elements.temas.value.trim()) f.elements.temas.value = temas.join("\n");
  if (nombre) nota.textContent = `${nombre}${temas.length ? ` · ${plural(temas.length, "tema leído", "temas leídos")} del índice` : " · sin índice: escribe los temas a mano"}`;
  pintarSugeridas(sugerirPalabras(texto, { temas: parseLista(f.elements.temas.value), existentes: parseLista(f.elements.palabras.value) }), !texto);
}
function pintarSugeridas(lista, sinTexto = false) {
  const box = $("sugeridas");
  editando.sugeridas = lista;
  box.innerHTML = lista.length
    ? `<span class="sug-t">Sugeridas desde el informe:</span>${lista.map((x, i) => `<button type="button" class="chip sug" data-sug="${i}" title="Aparece ${plural(x.veces, "vez", "veces")} en el informe">+ ${esc(x.palabra)}</button>`).join("")}
       <button type="button" class="linkish sm" id="sugTodas">Agregar todas</button>`
    : `<span class="muted sm">${sinTexto ? "No se pudo leer el texto del PDF (¿es una imagen escaneada?)." : "No encontré palabras clave nuevas para sugerir."}</span>`;
}
function agregarPalabra(p) {
  const ta = $("formRegistro").elements.palabras, act = parseLista(ta.value);
  if (!act.some((x) => x.toLowerCase() === p.toLowerCase())) ta.value = [...act, p].join("\n");
}

// ---------- contratos ----------
let editContrato = null, alGuardarContrato = null;
function abrirContrato(c = null, sugerido = {}, alGuardar = null) {
  alGuardarContrato = alGuardar;
  editContrato = { ...contratoVacio(), sitio: state.sitio || sitiosOk()[0]?.sitio || cfg.sitios[0], ...sugerido, ...(c || {}) };
  $("dlgContratoT").textContent = c ? `Editar ${c.codigo}` : "Nuevo contrato";
  $("contratoBody").innerHTML = `
    <label>Código del contrato<input name="codigo" required value="${esc(editContrato.codigo)}" placeholder="CNT-SPC-0000" ${c ? "readonly" : ""}></label>
    <label>Cliente<input name="cliente" required value="${esc(editContrato.cliente)}"></label>
    <label>Servicio<input name="servicio" value="${esc(editContrato.servicio)}" placeholder="Servicio de mantención mensual sistemas de control"></label>
    <label>Planta o áreas<input name="planta" value="${esc(editContrato.planta)}" placeholder="Planta · área · equipos"></label>
    ${cfg.sitios.length > 1 && !c ? `<p class="note">Se guarda en el sitio <b>${esc(editContrato.sitio)}</b> (${esc(nombreSitio(editContrato.sitio))}). Cada cliente en su sitio: los invitados de un sitio no ven los contratos de otro. Para otro cliente, usa «Cambiar cliente».</p>` : ""}
    <label>Notas internas<textarea name="notas" rows="2">${esc(editContrato.notas)}</textarea></label>
    <p class="note">Los clientes con acceso al sitio ven el cliente, el servicio y la planta. Las notas también se guardan en ese sitio: no pongas montos.</p>
    <p id="contratoMsg" class="note" role="status"></p>`;
  $("btnQuitarContrato").hidden = !(c?.id && state.perm.eliminar);
  $("dlgContrato").showModal();
}
async function guardarContrato(e) {
  e.preventDefault();
  const f = $("formContrato"), v = (n) => (f.elements[n] ? f.elements[n].value.trim() : "");
  const msg = $("contratoMsg");
  try {
    const c = validarContrato({ ...editContrato, codigo: v("codigo"), cliente: v("cliente"), servicio: v("servicio"), planta: v("planta"), notas: v("notas"),
      sitio: v("sitio") || editContrato.sitio }, state.contratos);
    msg.className = "note"; msg.textContent = "Guardando…";
    const g = await state.store.guardarContrato(c);
    state.contratos = state.contratos.filter((x) => x.id !== g.id).concat(g);
    $("dlgContrato").close(); toast(`Contrato ${g.codigo} guardado.`);
    if (alGuardarContrato) await alGuardarContrato(g);
    render();
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
}
async function quitarContrato() {
  const c = editContrato;
  const n = state.registros.filter((r) => r.contrato === c.codigo).length;
  if (n) { $("contratoMsg").className = "note err"; $("contratoMsg").textContent = `El contrato tiene ${plural(n, "mes", "meses")} en la bitácora: elimínalos primero.`; return; }
  if (!confirm(`¿Eliminar el contrato ${c.codigo}?`)) return;
  try { await state.store.quitarContrato(c); state.contratos = state.contratos.filter((x) => x.id !== c.id); $("dlgContrato").close(); toast("Contrato eliminado."); render(); }
  catch (err) { $("contratoMsg").className = "note err"; $("contratoMsg").textContent = err.message; }
}

// ---------- subir varios informes ----------
// Cada PDF se reconoce por el N° de informe de su nombre ("042401_INFMAN_021 REV.1.pdf") y va al mes que tiene ese
// N° en la bitácora. Si ningún mes lo tiene, se elige el mes y se crea.
let subida = null;
function abrirSubir() {
  const cs = contratosEditables();
  if (!cs.length) { banner("Primero crea un contrato (pestaña Contratos y acceso) o importa la bitácora.", true); return; }
  subida = { contrato: state.contrato || cs[0].codigo, archivos: [] };
  pintarSubir();
  $("dlgSubir").showModal();
}
function pintarSubir() {
  const cs = contratosEditables(), s = subida;
  const filas = s.archivos.map((a, i) => {
    const r = registroPorInforme(state.registros, s.contrato, a.informe);
    a.registro = r;
    return `<tr data-i="${i}">
      <td class="c-arch">${ic("file-text")} ${esc(a.file.name)} <span class="muted sm">${esc(mb(a.file.size))}</span></td>
      <td>${a.informe ? esc(a.informe) : '<span class="err sm">Sin N° en el nombre</span>'}</td>
      <td>${r ? `${esc(etiquetaPeriodo(r.periodo))}${r.archivo ? ' <span class="muted sm">(reemplaza el PDF)</span>' : ""}`
        : `<input type="month" name="mes" value="${esc(a.periodo || "")}" aria-label="Mes de ${esc(a.file.name)}"> <span class="muted sm">mes nuevo</span>`}</td>
      <td class="c-est">${esc(a.estado || "")}</td>
    </tr>
    <tr class="sug-fila" data-i="${i}"><td colspan="4">${!a.analisis ? `<span class="muted sm">${ic("spinner")} Analizando el informe…</span>`
      : a.analisis.sugeridas.length ? `<span class="sug-t">Palabras clave para el mes (toca para quitar o agregar):</span>${a.analisis.sugeridas.map((x, k) => `<button type="button" class="chip sug${a.elegidas.has(k) ? " on" : ""}" data-elegir="${k}" aria-pressed="${a.elegidas.has(k)}">${esc(x.palabra)}</button>`).join("")}`
      : '<span class="muted sm">Sin palabras clave nuevas para sugerir.</span>'}${a.analisis?.temas.length ? ` <span class="muted sm">· ${plural(a.analisis.temas.length, "tema", "temas")} del índice</span>` : ""}</td></tr>`;
  }).join("");
  $("subirBody").innerHTML = `
    <label>Contrato<select name="contrato">${opciones(cs.map((c) => [c.codigo, `${c.cliente} · ${c.codigo}`]), s.contrato)}</select></label>
    <label class="btn">${ic("upload")} Elegir PDF (puedes elegir varios)<input type="file" name="pdfs" accept="application/pdf,.pdf" multiple hidden></label>
    <p class="note">Cada informe se asigna al mes que tiene su N° en la bitácora, leído del nombre del archivo (ej. <i>042401_INFMAN_021 REV.1.pdf</i>).
      Los temas del informe se leen de su índice y aparecen en el mes (si el mes ya tenía temas, se conservan). Las palabras clave marcadas se agregan al mes.</p>
    ${filas ? `<div class="table-wrap"><table class="grid subir"><thead><tr><th>Archivo</th><th>N° de informe</th><th>Mes</th><th></th></tr></thead><tbody>${filas}</tbody></table></div>` : ""}
    <p id="subirMsg" class="note" role="status"></p>`;
  $("btnSubirOk").disabled = !s.archivos.length || s.subiendo;
  $("btnSubirOk").textContent = s.archivos.length ? `Subir ${plural(s.archivos.length, "informe")}` : "Subir";
}
async function subirTodos(e) {
  e.preventDefault();
  const s = subida, msg = () => $("subirMsg");
  document.querySelectorAll("#subirBody tr[data-i]:not(.sug-fila)").forEach((tr) => { const m = tr.querySelector("[name=mes]"); if (m) s.archivos[tr.dataset.i].periodo = m.value; });
  const falta = s.archivos.find((a) => !a.registro && !a.periodo);
  if (falta) { msg().className = "note err"; msg().textContent = `Elige el mes de ${falta.file.name}.`; return; }
  const c = contratoDe(s.contrato);
  s.subiendo = true; $("btnSubirOk").disabled = true;
  let ok = 0;
  for (const a of s.archivos) {
    if (a.estado === "Listo") { ok++; continue; }
    try {
      a.estado = "Subiendo…"; pintarEstado(s);
      let r = a.registro || state.registros.find((x) => x.contrato === s.contrato && x.periodo === a.periodo);
      const an = a.analisis || await analizarArchivo(a);
      const archivo = await state.store.subirInforme(c.sitio, c.codigo, a.file, a.informe ? `${a.informe}.pdf` : a.file.name);
      const temas = an.temas, nuevas = an.sugeridas.filter((_, k) => a.elegidas.has(k)).map((x) => x.palabra);
      r = r ? { ...r, archivo, informe: r.informe || a.informe, temas: r.temas?.length ? r.temas : temas, palabras: [...new Set([...(r.palabras || []), ...nuevas])] }
        : validarRegistro({ contrato: c.codigo, sitio: c.sitio, periodo: a.periodo, informe: a.informe, temas, palabras: nuevas, trabajos: [], enlaces: [], archivo }, state.registros);
      const g = await state.store.guardarRegistro(r);
      state.registros = state.registros.filter((x) => x.id !== g.id).concat(g);
      a.estado = "Listo"; ok++;
    } catch (err) { a.estado = "Error: " + err.message; }
    pintarEstado(s);
  }
  s.subiendo = false;
  render();
  if (ok === s.archivos.length) { $("dlgSubir").close(); toast(`${plural(ok, "informe subido", "informes subidos")}.`); }
  else { pintarSubir(); msg().className = "note err"; msg().textContent = `Se subieron ${ok} de ${s.archivos.length}. Revisa los que tienen error y vuelve a intentar.`; }
}
// Temas y palabras clave sugeridas de un PDF de la subida. Se marcan las 5 primeras sugeridas.
async function analizarArchivo(a) {
  const { temas, texto } = await leerPdf(a.file);
  const r = registroPorInforme(state.registros, subida.contrato, a.informe);
  a.analisis = { temas, sugeridas: sugerirPalabras(texto, { temas, existentes: r?.palabras || [], max: 10 }) };
  a.elegidas = new Set(a.analisis.sugeridas.slice(0, 5).map((_, k) => k));
  return a.analisis;
}
function pintarEstado(s) { document.querySelectorAll("#subirBody tr[data-i]:not(.sug-fila)").forEach((tr) => { tr.querySelector(".c-est").textContent = s.archivos[tr.dataset.i].estado || ""; }); }

// ---------- importar bitácora en Excel ----------
let imp = null;
function abrirImportar() {
  imp = { contrato: state.contrato || contratosEditables()[0]?.codigo || "", leido: null, plan: null };
  pintarImportar();
  $("dlgImportar").showModal();
}
async function leerExcel(file) {
  const [{ cargarJSZip }, { leerHojas, bitacoraDeLibro }] = await Promise.all([import("/cotizaciones/word.js"), import("./importar.js")]);
  const libro = bitacoraDeLibro(await leerHojas(await file.arrayBuffer(), await cargarJSZip()));
  if (!libro.registros.length) throw new Error("No encontré la bitácora: ninguna hoja tiene la fila de títulos «Fecha», «Palabras claves» y «Número de Informe».");
  imp.leido = { ...libro, archivo: file.name };
  // El contrato de la planilla, si existe. Si la planilla trae otro que aún no existe, no se propone uno cualquiera.
  const enc = libro.encabezado.contrato.toUpperCase();
  if (enc) imp.contrato = contratoDe(enc) ? enc : "";
  await planear();
}
async function planear() {
  const c = contratoDe(imp.contrato);
  if (!imp.leido || !c) { imp.plan = null; return; }
  const { prepararImportacion } = await import("./importar.js");
  imp.plan = prepararImportacion(imp.leido.registros, state.registros, c);
}
function pintarImportar() {
  const cs = contratosEditables(), l = imp.leido, p = imp.plan, enc = l?.encabezado || {};
  const nuevoDesdeExcel = l && enc.contrato && !contratoDe(enc.contrato.toUpperCase());
  const lista = p ? [...p.nuevos.map((r) => [r, "Nuevo"]), ...p.actualizar.map((r) => [r, "Se actualiza"]), ...p.iguales.map((r) => [r, "Sin cambios"])]
    .sort((a, b) => a[0].periodo.localeCompare(b[0].periodo)) : [];
  const filas = lista.map(([r, est]) => `<tr${r.informeRepetido ? ' class="err"' : ""}><td>${esc(etiquetaPeriodo(r.periodo))}</td><td>${esc(r.informe || "—")}${r.informeRepetido ? ` <span class="sm">(repetido en ${esc(etiquetaPeriodo(r.informeRepetido))})</span>` : ""}</td>
    <td class="num">${(r.palabras || []).length}</td><td class="num">${(r.trabajos || []).length}</td><td>${est}</td></tr>`).join("");
  $("importarBody").innerHTML = `
    <label class="btn">${ic("file-sheet")} ${l ? "Elegir otra planilla" : "Elegir la planilla (.xlsx)"}<input type="file" name="xlsx" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden></label>
    <p class="note">Se lee en este navegador y no se modifica. Entra cada mes con sus palabras clave, N° de informe y trabajos realizados (por área).
      Los PDF se suben después con <b>Subir informes</b>, que los asigna solos por su N°.</p>
    ${l ? `<p><b>${esc(l.archivo)}</b> · hojas ${esc(l.hojas.join(", "))} · ${plural(l.registros.length, "mes", "meses")}${enc.contrato ? ` · contrato ${esc(enc.contrato)}` : ""}</p>` : ""}
    ${l ? `<label>Importar en el contrato<select name="contrato">${opciones(cs.map((c) => [c.codigo, `${c.cliente} · ${c.codigo}`]), imp.contrato, imp.contrato ? undefined : "Elige el contrato")}</select></label>
      ${nuevoDesdeExcel ? `<p class="note">El contrato ${esc(enc.contrato)} de la planilla aún no existe. <button type="button" class="linkish" id="crearDesdeExcel">Crearlo con los datos de la planilla</button></p>` : ""}` : ""}
    ${p ? `<p>${plural(p.nuevos.length, "mes nuevo", "meses nuevos")} · ${plural(p.actualizar.length, "se actualiza", "se actualizan")} · ${p.iguales.length} sin cambios</p>
      ${lista.some(([r]) => r.informeRepetido) ? `<p class="note err">Hay N° de informe repetidos en dos meses: revisa la planilla (o corrígelo después en cada mes). Se importan igual.</p>` : ""}
      <div class="table-wrap"><table class="grid imp"><thead><tr><th>Mes</th><th>N° de informe</th><th class="num">Palabras</th><th class="num">Trabajos</th><th></th></tr></thead><tbody>${filas}</tbody></table></div>` : ""}
    <p id="importarMsg" class="note" role="status"></p>`;
  $("btnImportarOk").disabled = !p || !(p.nuevos.length + p.actualizar.length) || imp.importando;
  $("btnImportarOk").textContent = p ? `Importar ${p.nuevos.length + p.actualizar.length}` : "Importar";
}
async function importar(e) {
  e.preventDefault();
  const p = imp.plan; if (!p) return;
  const todos = [...p.nuevos, ...p.actualizar], msg = () => $("importarMsg");
  imp.importando = true; $("btnImportarOk").disabled = true;
  let ok = 0, errores = [];
  for (const r of todos) {
    try {
      const { informeRepetido, ...limpio } = r;
      const g = await state.store.guardarRegistro(limpio);
      state.registros = state.registros.filter((x) => x.id !== g.id).concat(g); ok++;
      msg().className = "note"; msg().textContent = `Importando… ${ok} de ${todos.length}`;
    } catch (err) { errores.push(`${etiquetaPeriodo(r.periodo)}: ${err.message}`); }
  }
  imp.importando = false;
  render();
  if (!errores.length) { $("dlgImportar").close(); toast(`Bitácora importada: ${plural(ok, "mes", "meses")}.`); }
  else { await planear(); pintarImportar(); msg().className = "note err"; msg().textContent = `Importados ${ok}. Con error: ${errores.join("; ")}`; }
}

// ---------- setup ----------
function renderSetup() {
  const s = $("setup");
  if (!state.perm.interno) { s.hidden = true; return; }
  const filas = state.estado.map((e) => {
    const faltan = [["contratos", cfg.listas.contratos], ["bitacora", cfg.listas.bitacora]].filter(([k]) => e[k] === "missing").map(([, n]) => n);
    if (e.contratos === "sin-acceso") return `<div class="setup-row err"><span>No encontré el sitio <b>${esc(e.sitio)}</b> o no tienes acceso.
      ${state.perm.crearListas ? "Créalo en SharePoint (Crear sitio › Sitio de grupo o de comunicación, con esa dirección) y vuelve a esta página." : "Pide a un administrador que lo cree o te dé acceso."}</span></div>`;
    if (e.contratos === "error") return `<div class="setup-row err"><span>No se pudo leer el sitio ${esc(e.sitio)}: ${esc(e.error || "error desconocido")}.</span></div>`;
    if (!faltan.length) return "";
    return `<div class="setup-row"><span>Faltan ${faltan.length > 1 ? "las listas" : "la lista"} <b>${faltan.map(esc).join("</b> y <b>")}</b> en ${esc(e.sitio)}.</span>
      ${state.perm.crearListas ? `<button class="btn primary" type="button" data-setup="${esc(e.sitio)}">Crear ${faltan.length > 1 ? "las listas" : "la lista"}</button>` : '<span class="muted">Pide a un administrador que las cree desde aquí.</span>'}</div>`;
  }).join("");
  s.hidden = !filas.trim(); s.innerHTML = filas;
}

// ---------- eventos ----------
function wire() {
  document.querySelectorAll("dialog").forEach((dl) => dl.addEventListener("click", (e) => { if (e.target.closest("[data-close]")) dl.close(); }));
  $("dlgPdf").addEventListener("close", () => { $("pdfBody").innerHTML = ""; });
  $("btnNuevo").addEventListener("click", () => abrirRegistro());
  $("btnSubir").addEventListener("click", abrirSubir);
  // Crear informe: otra página (muchas fotos); conserva el modo demo y el contrato elegido.
  $("btnCrearInforme").addEventListener("click", (e) => {
    const q = new URLSearchParams(location.search); if (state.contrato) q.set("contrato", state.contrato);
    if (state.sitio) q.set("sitio", state.sitio);
    e.currentTarget.href = `informe.html${q.toString() ? `?${q}` : ""}`;
  });
  $("btnImportar").addEventListener("click", abrirImportar);
  $("formRegistro").addEventListener("submit", guardarRegistro);
  $("btnQuitarRegistro").addEventListener("click", quitarRegistro);
  $("formContrato").addEventListener("submit", guardarContrato);
  $("btnQuitarContrato").addEventListener("click", quitarContrato);
  $("formSubir").addEventListener("submit", subirTodos);
  $("formImportar").addEventListener("submit", importar);
  $("view").addEventListener("input", (e) => { if (e.target.id === "fQ") { state.q = e.target.value; state.enfocar = true; render(); } });
  $("view").addEventListener("change", (e) => {
    if (e.target.id === "fContrato") { state.contrato = e.target.value; state.anio = ""; state.area = ""; render(); }
    if (e.target.id === "fAnio") { state.anio = e.target.value; render(); }
    if (e.target.id === "fArea") { state.area = e.target.value; render(); }
  });
  $("view").addEventListener("click", (e) => {
    const reg = (id) => state.registros.find((r) => r.id === id);
    const b = e.target.closest("[data-pdf],[data-bajar],[data-editar],[data-contrato],[data-ir],[data-area],[data-plegar-sec],#btnTemasTodos,#btnNuevoContrato,#btnLimpiar");
    if (!b) return;
    if (b.dataset.plegarSec) {
      const k = b.dataset.plegarSec; if (plegados.has(k)) plegados.delete(k); else plegados.add(k);
      guardarPlegados(); render(); document.querySelector(`[data-plegar-sec="${CSS.escape(k)}"]`)?.focus(); return;
    }
    if (b.id === "btnTemasTodos") {
      const plegar = !!b.dataset.plegar;
      for (const x of buscarRegistros(state.registros, state, state.contratos)) for (const k of clavesPlegables(x.registro)) { if (plegar) plegados.add(k); else plegados.delete(k); }
      guardarPlegados(); render(); $("btnTemasTodos")?.focus(); return;
    }
    if (b.dataset.ir) { const r = reg(b.dataset.ir); Object.assign(state, { q: "", anio: r.periodo.slice(0, 4), irA: r.id }); location.hash = "#/"; return; }
    if (b.dataset.area) { state.area = state.area === b.dataset.area ? "" : b.dataset.area; render(); return; }
    if (b.dataset.pdf) verPdf(reg(b.dataset.pdf));
    else if (b.dataset.bajar) verPdf(reg(b.dataset.bajar), true);
    else if (b.dataset.editar) abrirRegistro(reg(b.dataset.editar));
    else if (b.dataset.contrato) abrirContrato(state.contratos.find((c) => c.id === b.dataset.contrato));
    else if (b.id === "btnNuevoContrato") abrirContrato();
    else if (b.id === "btnLimpiar") { state.q = ""; state.anio = ""; state.area = ""; render(); }
  });
  $("dlgRegistro").addEventListener("click", (e) => {
    if (e.target.closest("#addTrabajo")) { const box = $("trabajos"); box.insertAdjacentHTML("beforeend", filaTrabajo()); box.lastElementChild.querySelector("input").focus(); }
    const q = e.target.closest("[data-quitar-trabajo]"); if (q) q.closest(".trabajo").remove();
    const sg = e.target.closest("[data-sug]");
    if (sg) { agregarPalabra(editando.sugeridas[sg.dataset.sug].palabra); sg.remove(); }
    if (e.target.closest("#sugTodas")) { editando.sugeridas.forEach((x) => agregarPalabra(x.palabra)); $("sugeridas").innerHTML = '<span class="muted sm">Agregadas. Revisa y quita las que no correspondan.</span>'; }
    if (e.target.closest("#btnSugerir")) {
      $("sugeridas").innerHTML = `<span class="muted sm">${ic("spinner")} Descargando el informe…</span>`;
      state.store.pdf(editando.archivo).then((b) => analizarEnDialogo(b)).catch((err) => { $("sugeridas").innerHTML = `<span class="err sm">No se pudo leer el informe: ${esc(err.message)}</span>`; });
    }
    if (e.target.closest("#quitarPdf")) { editando.archivo = null; $("pdfActual").innerHTML = '<span class="muted sm">Sin PDF (el archivo queda en SharePoint)</span>'; }
  });
  $("dlgRegistro").addEventListener("change", (e) => {
    if (e.target.name === "pdf") {
      const file = e.target.files[0], f = $("formRegistro");
      $("pdfNuevo").textContent = file ? `${file.name} · ${mb(file.size)}` : "";
      const n = file && informeDeArchivo(file.name);
      if (n && !f.elements.informe.value.trim()) f.elements.informe.value = n;
      // Temas (títulos del índice, si el campo está vacío) y sugerencias de palabras clave.
      if (file) analizarEnDialogo(file, `${file.name} · ${mb(file.size)}`);
    }
    if (e.target.name === "contrato" && !editando.id) {
      const f = $("formRegistro"), c = e.target.value, ult = state.registros.filter((x) => x.contrato === c).sort((a, b) => b.periodo.localeCompare(a.periodo))[0];
      f.elements.informe.value = siguienteInforme(state.registros, c); if (ult) f.elements.periodo.value = siguientePeriodo(ult.periodo);
    }
  });
  $("dlgSubir").addEventListener("click", (e) => {
    const b = e.target.closest("[data-elegir]"); if (!b) return;
    const a = subida.archivos[b.closest("tr").dataset.i], k = Number(b.dataset.elegir);
    if (a.elegidas.has(k)) a.elegidas.delete(k); else a.elegidas.add(k);
    b.classList.toggle("on", a.elegidas.has(k)); b.setAttribute("aria-pressed", a.elegidas.has(k));
  });
  $("dlgSubir").addEventListener("change", (e) => {
    if (e.target.name === "contrato") { subida.contrato = e.target.value; pintarSubir(); }
    if (e.target.name === "pdfs") {
      const nuevos = [];
      for (const file of e.target.files) if (!subida.archivos.some((a) => a.file.name === file.name)) { const a = { file, informe: informeDeArchivo(file.name), elegidas: new Set() }; subida.archivos.push(a); nuevos.push(a); }
      pintarSubir();
      // Se analizan de a uno (PDF.js), y la tabla se repinta al terminar cada uno.
      (async () => { for (const a of nuevos) { await analizarArchivo(a); if ($("dlgSubir").open && !subida.subiendo) pintarSubir(); } })();
    }
  });
  $("dlgImportar").addEventListener("change", async (e) => {
    const msg = () => $("importarMsg");
    try {
      if (e.target.name === "xlsx" && e.target.files[0]) { msg().textContent = "Leyendo…"; await leerExcel(e.target.files[0]); pintarImportar(); }
      if (e.target.name === "contrato") { imp.contrato = e.target.value; await planear(); pintarImportar(); }
    } catch (err) { pintarImportar(); msg().className = "note err"; msg().textContent = err.message; }
  });
  $("dlgImportar").addEventListener("click", (e) => {
    if (!e.target.closest("#crearDesdeExcel")) return;
    const enc = imp.leido.encabezado;
    abrirContrato(null, { codigo: enc.contrato, cliente: enc.cliente, servicio: enc.servicio, planta: enc.planta },
      async (c) => { imp.contrato = c.codigo; await planear(); pintarImportar(); });
  });
  $("btnCambiarSitio").addEventListener("click", abrirSitio);
  $("view").addEventListener("click", (e) => { if (e.target.closest("#btnElegirSitio")) abrirSitio(); });
  $("sitiosLista").addEventListener("click", (e) => { const b = e.target.closest("[data-sitio]"); if (b) elegirSitio(b.dataset.sitio); });
  // Sin cliente elegido no se puede cerrar con Esc: hay que elegir uno.
  $("dlgSitio").addEventListener("cancel", (e) => { if (!state.sitio) e.preventDefault(); });
  $("setup").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-setup]"); if (!b) return;
    b.disabled = true;
    try { await state.store.crearListas(b.dataset.setup); await cargar(); toast("Listas creadas."); }
    catch (err) { b.disabled = false; banner("No se pudieron crear las listas: " + err.message, true); }
  });
}

async function cargar() {
  state.estado = await state.store.estado();
  renderSetup();
  try { [state.todos.contratos, state.todos.registros] = await Promise.all([state.store.contratos(), state.store.registros()]); }
  catch (e) { banner("No se pudo leer la bitácora: " + e.message, true); }
  // Cliente: el de la URL o el último elegido en esta sesión; si hay más de uno y ninguno elegido, se pregunta.
  const ok = sitiosOk().map((s) => s.sitio), guardado = P.get("sitio") || sessionStorage.getItem(CLAVE_SITIO) || "";
  if (!ok.includes(state.sitio)) state.sitio = ok.length === 1 ? ok[0] : ok.includes(guardado) ? guardado : "";
  pintarCliente();
  const cods = codigos();
  if (state.contrato && !cods.includes(state.contrato)) state.contrato = "";
  render();
  if (ok.length > 1 && !state.sitio) abrirSitio();
}

// ---------- elegir cliente (sitio) ----------
const CLAVE_SITIO = "mantenciones.sitio";
// Nombre para mostrar: los clientes de los contratos de ese sitio, o la dirección si aún no tiene contratos.
function nombreSitio(sitio) {
  const cl = [...new Set(state.todos.contratos.filter((c) => c.sitio === sitio).map((c) => c.cliente).filter(Boolean))];
  return cl.length ? cl.join(" · ") : sitio.split("/").pop();
}
function pintarCliente() {
  const varios = sitiosOk().length > 1;
  $("clienteActual").hidden = !varios || !state.sitio;
  $("clienteNombre").textContent = state.sitio ? nombreSitio(state.sitio) : "";
}
function abrirSitio() {
  const dl = $("dlgSitio"), elegido = !!state.sitio;
  $("cerrarSitio").hidden = !elegido;
  $("sitiosLista").innerHTML = sitiosOk().map((e) => {
    const cs = state.todos.contratos.filter((c) => c.sitio === e.sitio), rs = state.todos.registros.filter((r) => sitioDe(r) === e.sitio);
    const ult = rs.map((r) => r.periodo).sort().pop();
    return `<button type="button" class="sitio-op${e.sitio === state.sitio ? " on" : ""}" data-sitio="${esc(e.sitio)}">
      <span class="sitio-ic">${ic("users")}</span>
      <span class="grow"><b>${esc(nombreSitio(e.sitio))}</b>
        <span class="muted sm">${cs.length ? cs.map((c) => esc(c.codigo)).join(", ") : "Sin contratos aún"} · ${plural(rs.length, "mes", "meses")}${ult ? ` · último ${esc(etiquetaPeriodo(ult))}` : ""}</span>
        ${state.perm.interno ? `<span class="muted sm">${esc(e.sitio)}</span>` : ""}</span>
      ${ic("chevron-right")}</button>`;
  }).join("");
  if (!dl.open) dl.showModal();
}
function elegirSitio(sitio) {
  state.sitio = sitio; sessionStorage.setItem(CLAVE_SITIO, sitio);
  Object.assign(state, { contrato: "", q: "", anio: "", area: "" });
  $("dlgSitio").close(); pintarCliente(); render();
}

async function main() {
  wire();
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  // Sin sesión: se entra por el portal (es la dirección registrada para iniciar sesión, también para los clientes).
  if (!acc) { $("sub").textContent = "Inicia sesión"; location.href = "/plataforma/"; return; }
  let roles, cliente = false;
  if (DEMO) {
    const como = P.get("como");
    cliente = como === "cliente";
    const u = DEMO_USERS.find((x) => como && x.correo.startsWith(como)) || DEMO_USERS[0];
    state.account = cliente ? { email: "jefe.planta@cliente.example", name: "Cliente invitado" } : { email: u.correo, name: u.nombre };
    roles = new MockRoleRegistry(DEMO_USERS);
    const { datosDemo } = await import("./demo.js");
    const { pdfDemo } = await import("/compartido/pdf-comentarios.js");
    state.store = new MockMantencionesStore(datosDemo(), ["/sites/Mantenciones", "/sites/MantencionesDemo2"]);
    state.store._pdf = async (a) => new Blob([await pdfDemo(`Informe mensual de mantención · ${a.nombre}`)], { type: "application/pdf" });
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint.");
  } else {
    const g = new GraphLibrary(auth);
    state.account = { email: acc.username, name: acc.name };
    roles = new RoleRegistry((u, o) => g.api(u, o));
    state.store = new MantencionesStore((u, o) => g.api(u, o), (u) => g._blob(u), cfg);
  }
  $("userName").textContent = state.account.name || state.account.email;
  $("sub").textContent = "Cargando…";
  // El cliente invitado no puede leer la lista de usuarios (sitio de administración): queda como no registrado y sólo consulta.
  const who = cliente ? null : await roles.whoAmI(state.account).catch(() => null);
  const u = who?.user;
  state.me = { email: state.account.email, name: u?.name || state.account.name, role: u?.role, registered: !!(u && (u.registered || u.provisional || u.source === "config")) };
  state.perm = permisosMantenciones(state.me);
  await cargar();
  $("sub").textContent = state.perm.editar ? `${u.role} · registra meses e informes` : "Consulta";
}

main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
