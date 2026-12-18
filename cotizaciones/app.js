// Gestión de cotizaciones: resumen con alertas, cotizaciones, clientes, plantillas (bases) y equipo.
//
// Datos en SharePoint (ver /config/cotizaciones.js y datos.js). Usuarios y rol de la plataforma
// desde /sharepoint/roles.js. Modo demo: ?demo=1 (datos simulados; &como=ana.perez para entrar
// como cotizador).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { ProjectRegistry, clientList } from "/sharepoint/proyectos.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS, normEmail, ROLES } from "/sharepoint/roles.js";
import {
  cotConfig, CotStore, MockCotStore, ESTADOS, ESTADO_LIST, ABIERTAS, esAbierta, CATEGORIAS, puedeVer, clientesVisibles,
  hoyISO, sumarDias, diasEntre, vencimiento, fmtMonto, calcular, totalItem, itemCuenta, plazoHitos, pagosHitos,
  numeroCompleto, validar, TIPOS, ordenarTipos, partesNumero, mismaOferta, asignarNumero, numeroProvisorio, anioDe,
  registro, vigencia, textoVigencia, centroDesdeCot, validarCentro, codigoProyecto, carpetaProyecto, alertas, resumen, plantillaVacia, nuevaDesdePlantilla, permisosCot, puedeEditar,
  unirClientes, validarCliente, uid, rutaArchivo, leerNombreOferta, cotizacionAntigua, TIPOS_SECCION, IMG_ANCHO, tipoSeccion, normalizarSeccion, nuevaSeccion,
} from "./datos.js?v=15";
import { generarWord, nombreArchivo } from "./word.js?v=15";
import { libroExcel } from "/compartido/excel.js";
import { montarVistaPrevia } from "./vista-previa.js?v=15";
import { datosDemo } from "./demo.js?v=16";
import { montarOrtografia } from "/compartido/ortografia/ortografia.js?v=1";
import { montarCalculadoras } from "./calculadoras.js?v=1";
import { TipoCambio, TipoCambioDemo } from "/centros-costo/tipo-cambio.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = cotConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const fCorta = new Intl.DateTimeFormat("es-CL", { day: "numeric", month: "short" });
const fLarga = new Intl.DateTimeFormat("es-CL", { day: "numeric", month: "short", year: "numeric" });
const aFecha = (iso) => { const [y, m, d] = String(iso).slice(0, 10).split("-").map(Number); return new Date(y, m - 1, d); };
const fecha = (iso, larga = false) => (iso ? (larga ? fLarga : fCorta).format(aFecha(iso)) : "—");
const num = (v) => { const n = Number(String(v).replace(",", ".")); return Number.isFinite(n) ? n : 0; };
const iniciales = (n) => { const p = String(n || "").trim().split(/\s+/); return ((p[0]?.[0] || "") + (p.length > 1 ? p.at(-1)[0] : "")).toUpperCase() || "?"; };

const state = {
  store: null, roles: null, account: null, me: null, perm: null,
  equipo: [], clientes: [], plantillas: [], cots: [], todas: [], usuarios: [], conocidos: [], centros: [], proyectos: [],
  hoy: hoyISO(), draft: null, dirty: false, filtros: { q: "", estado: "abiertas", cliente: "", resp: "" },
  freg: { anio: hoyISO().slice(2, 4), tipo: "", estado: "", cliente: "" },
};

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const estadoBadge = (e) => `<span class="estado" data-estado="${esc(e)}">${esc(e)}</span>`;
const clientePorId = (id) => state.clientes.find((c) => c.id === id);
const miembro = (correo) => state.equipo.find((m) => m.correo === normEmail(correo));
const nombreDe = (correo) => miembro(correo)?.nombre || state.usuarios.find((u) => u.correo === normEmail(correo))?.nombre || correo || "—";
const logoHtml = (c, cls = "") => c?.logo ? `<img class="clogo ${cls}" src="${esc(c.logo)}" alt="">` : `<span class="clogo ${cls} txt" aria-hidden="true">${esc(c?.iniciales || iniciales(c?.nombre))}</span>`;
const opciones = (list, sel, vacio) => (vacio !== undefined ? `<option value="">${esc(vacio)}</option>` : "") + list.map((o) => {
  const [v, t] = Array.isArray(o) ? o : [o, o];
  return `<option value="${esc(v)}"${String(v) === String(sel ?? "") ? " selected" : ""}>${esc(t)}</option>`;
}).join("");
const equipoOpts = () => {
  const out = new Map(state.equipo.map((m) => [m.correo, m.nombre]));
  for (const u of state.usuarios) if (u.rol === ROLES.ADMIN && !out.has(u.correo)) out.set(u.correo, u.nombre);
  return [...out].sort((a, b) => a[1].localeCompare(b[1], "es"));
};
// Clientes con los que se puede cotizar: toda la Cartera de clientes (pedido de Fabian, 2026-12-11; antes un ingeniero
// sólo veía los clientes asignados en Gestión de usuarios). Los asignados siguen decidiendo qué cotizaciones de
// otras personas ve (puedeVer). Admin y jefes ven además los clientes que sólo vienen de los proyectos (sin id).
const misClientes = () => (state.perm.clientes === null ? state.clientes : state.clientes.filter((c) => c.id));
// Clientes para el selector de una cotización: los de la cartera más el que ya tiene.
const clientesPara = (d) => state.clientes.filter((c) => c.id && (c.id === d.clienteId || misClientes().includes(c)));

// ---------- navegación ----------
function ruta() {
  const h = location.hash.replace(/^#\/?/, "") || "resumen";
  const [vista, id] = h.split("/");
  return { vista, id: id ? decodeURIComponent(id) : "" };
}
let rutaActual = location.hash;
window.addEventListener("hashchange", () => {
  if (state.dirty && !confirm("Hay cambios sin guardar. ¿Salir igual?")) { history.replaceState(null, "", rutaActual); return; }
  state.dirty = false; state.draft = null; rutaActual = location.hash;
  render();
});
window.addEventListener("beforeunload", (e) => { if (state.dirty) { e.preventDefault(); e.returnValue = ""; } });

function render() {
  const { vista, id } = ruta();
  const tab = { cotizacion: "cotizaciones", plantilla: "plantillas" }[vista] || vista;
  document.querySelectorAll("#tabs a").forEach((a) => a.setAttribute("aria-current", a.dataset.tab === tab ? "page" : "false"));
  const enEditor = vista === "cotizacion" || vista === "plantilla";
  $("head").hidden = enEditor;
  $("tabs").hidden = enEditor;
  document.body.classList.toggle("con-vista", enEditor);
  document.body.classList.remove("vista-modal");
  window.scrollTo(0, 0);
  ortografia?.desmontar(); ortografia = null;
  editorAbierto = null;
  const v = $("view");
  try {
    if (vista === "cotizaciones") v.innerHTML = vistaLista();
    else if (vista === "cotizacion") editorCotizacion(id);
    else if (vista === "registro") v.innerHTML = vistaRegistro();
    else if (vista === "clientes") v.innerHTML = vistaClientes();
    else if (vista === "plantillas") v.innerHTML = vistaPlantillas();
    else if (vista === "plantilla") editorPlantilla(id);
    else v.innerHTML = vistaResumen();
  } catch (e) { console.error(e); v.innerHTML = `<p class="empty err">${esc(e.message)}</p>`; }
  calculadoras?.refrescar();
}

// ---------- calculadoras flotantes (utilidad e importaciones; ver calculadoras.js) ----------
// Simuladores: no guardan montos en SharePoint. El precio que resulta se puede pasar a un ítem de la cotización abierta.
let calculadoras = null, editorAbierto = null;
function montarHerramientas() {
  const tc = DEMO ? new TipoCambioDemo() : new TipoCambio({ fuente: cfg.centrosCosto?.tipoCambio?.fuente });
  calculadoras = montarCalculadoras({
    cfg, toast,
    tipoCambio: async (moneda) => (await tc.valor(moneda, state.hoy))?.valor || null,
    editor: () => {
      const e = editorAbierto; if (!e) return null;
      return {
        moneda: e.d.moneda,
        items: (e.d.items || []).map((it, i) => [i, it.descripcion]),
        agregar: ({ descripcion, cantidad, precio }) => {
          (e.d.items ||= []).push({ id: uid("i"), descripcion, detalle: "", categoria: "Servicios", unidad: "gl", cantidad, precio, opcional: false, incluido: true });
          state.dirty = true; e.repintar("items"); e.vista.actualizar();
        },
        fijarPrecio: (i, precio) => { e.d.items[i].precio = precio; state.dirty = true; e.repintar("items"); e.vista.actualizar(); },
      };
    },
  });
}

// ---------- resumen ----------
function vistaResumen() {
  const r = resumen(state.cots, { hoy: state.hoy, cfg });
  const al = alertas(state.cots, state.hoy, cfg);
  const montos = (obj) => Object.keys(obj).length ? Object.entries(obj).map(([m, v]) => `<div>${esc(fmtMonto(v, m, cfg))}</div>`).join("") : "—";
  const kpi = (n, t, sub = "") => `<div class="kpi"><div class="kpi-n">${n}</div><div class="kpi-t">${esc(t)}</div>${sub ? `<div class="kpi-s">${sub}</div>` : ""}</div>`;
  const urg = al.filter((a) => a.nivel !== "proxima").length;
  const lineaAlerta = (a) => {
    const c = state.cots.find((x) => x.id === a.cotId);
    const cuando = a.nivel === "hoy" ? "Hoy" : a.dias < 0 ? `Hace ${-a.dias} día${a.dias === -1 ? "" : "s"}` : `En ${a.dias} día${a.dias === 1 ? "" : "s"}`;
    return `<li class="alerta" data-nivel="${a.nivel}">
      <span class="punto" aria-hidden="true"></span>
      <a class="al-txt" href="#/cotizacion/${esc(a.cotId)}"><b>${esc(a.texto)}</b>
        <span class="muted">N°${esc(a.numero)} · ${esc(c?.titulo || "")} · ${esc(a.cliente || "")}</span></a>
      <span class="al-cuando" title="${esc(fecha(a.fecha, true))}">${cuando}</span></li>`;
  };
  const porEstado = ESTADO_LIST.filter((e) => r.porEstado[e]).map((e) => `<a class="pe" href="#/cotizaciones" data-filtro-estado="${esc(e)}">${estadoBadge(e)}<b>${r.porEstado[e]}</b></a>`).join("");
  const proximas = state.cots.filter((c) => esAbierta(c) && c.estado !== ESTADOS.BORRADOR)
    .map((c) => ({ c, v: vencimiento(c) })).filter((x) => x.v >= state.hoy).sort((a, b) => a.v.localeCompare(b.v)).slice(0, 6);
  return `
    <div class="kpis">
      ${kpi(r.abiertas, "Cotizaciones abiertas", `${r.porEstado[ESTADOS.BORRADOR]} en borrador`)}
      ${kpi(`<span class="kpi-m">${montos(r.abiertoPorMoneda)}</span>`, "En curso (enviadas y en negociación, neto)")}
      ${kpi(r.ganadas, `Ganadas en ${state.hoy.slice(0, 4)}`, `<span class="kpi-m">${montos(r.ganadoPorMoneda)}</span>`)}
      ${kpi(r.tasaExito === null ? "—" : `${Math.round(r.tasaExito * 100)}%`, "Tasa de éxito", `${r.ganadas} ganadas de ${r.ganadas + r.perdidas} cerradas`)}
      ${kpi(urg, "Alertas para hoy o atrasadas", `${al.length - urg} próximas (14 días)`)}
    </div>
    <div class="cols">
      <section class="card">
        <div class="card-head"><h2 class="section-title">Alertas de seguimiento</h2></div>
        ${al.length ? `<ul class="alertas">${al.map(lineaAlerta).join("")}</ul>` : '<p class="empty">Sin alertas. Todo al día.</p>'}
      </section>
      <div class="col-side">
        <section class="card">
          <div class="card-head"><h2 class="section-title">Por estado</h2></div>
          <div class="por-estado">${porEstado || '<p class="empty">Aún no hay cotizaciones.</p>'}</div>
        </section>
        <section class="card">
          <div class="card-head"><h2 class="section-title">Próximos vencimientos de validez</h2></div>
          ${proximas.length ? `<ul class="venc">${proximas.map(({ c, v }) => `<li><a href="#/cotizacion/${esc(c.id)}"><span class="v-fecha">${esc(fecha(v))}</span>
            <span class="v-txt"><b>N°${esc(c.numero)} ${esc(c.titulo)}</b><span class="muted">${esc(c.clienteNombre)} · ${esc(fmtMonto(calcular(c, cfg).neto, c.moneda, cfg))}</span></span></a></li>`).join("")}</ul>`
            : '<p class="empty">No hay ofertas enviadas por vencer.</p>'}
        </section>
      </div>
    </div>`;
}

// ---------- lista ----------
function filtradas() {
  const f = state.filtros, q = f.q.trim().toLowerCase();
  return state.cots
    .filter((c) => !q || `${c.numero} ${c.titulo} ${c.clienteNombre} ${c.responsableNombre}`.toLowerCase().includes(q))
    .filter((c) => !f.estado || (f.estado === "abiertas" ? esAbierta(c) : c.estado === f.estado))
    .filter((c) => !f.cliente || c.clienteNombre === f.cliente)
    .filter((c) => !f.resp || normEmail(c.responsable) === f.resp)
    .sort(porNumero);
}
// Más nuevas primero: año, correlativo, revisión.
function porNumero(a, b) {
  const x = partesNumero(a), y = partesNumero(b);
  return String(y?.anio || anioDe(b.fechaEmision)).localeCompare(String(x?.anio || anioDe(a.fechaEmision))) || (y?.correlativo || 0) - (x?.correlativo || 0)
    || Number(b.revision ?? 0) - Number(a.revision ?? 0) || String(b.fechaEmision).localeCompare(String(a.fechaEmision));
}
const fechaNum = (iso) => { const [y, m, d] = String(iso || "").slice(0, 10).split("-"); return y ? `${d}-${m}-${y}` : "—"; };
const montos = (obj) => Object.keys(obj).length ? Object.entries(obj).map(([m, v]) => esc(fmtMonto(v, m, cfg))).join(" · ") : "—";

// ---------- registro ----------
// Todas las ofertas (última revisión), con vigencia, monto y centro de costo. Se exporta a Excel.
function datosRegistro() { return registro(state.cots, { hoy: state.hoy, cfg, filtro: state.freg, avisoDias: 7 }); }
function vistaRegistro() {
  const f = state.freg, r = datosRegistro();
  const anios = [...new Set(state.cots.map((c) => partesNumero(c)?.anio || anioDe(c.fechaEmision)).concat(state.hoy.slice(2, 4)))].sort().reverse();
  const clientes = [...new Map(state.cots.filter((c) => c.clienteNombre).map((c) => [c.clienteId || c.clienteNombre, c.clienteNombre]))].sort((a, b) => a[1].localeCompare(b[1], "es"));
  const sem = { ok: "ok", proxima: "warn", vencida: "bad", cerrada: "off" };
  const filas = r.filas.map(({ c, v, neto }) => `<tr data-href="#/cotizacion/${esc(c.id)}">
      <td class="c-num"><a href="#/cotizacion/${esc(c.id)}"><b>${esc(c.numero || "—")}</b></a><span class="muted"> Rev.${esc(c.revision ?? 0)}</span>${c.antigua ? ' <span class="tag-ant" title="Cargada como antigua ganada">Antigua</span>' : ""}</td>
      <td data-label="Cliente">${esc(c.clienteNombre || "—")}</td>
      <td class="c-tit" data-label="Proyecto">${esc(c.titulo || "(sin título)")}</td>
      <td class="c-fecha" data-label="Emisión">${esc(fechaNum(c.fechaEmision))}</td>
      <td class="c-fecha" data-label="Vence">${esc(fechaNum(v.vence))}</td>
      <td data-label="Vigencia"><span class="sem ${sem[v.nivel]}">${esc(textoVigencia(v))}</span></td>
      <td class="num" data-label="Monto neto">${esc(fmtMonto(neto, c.moneda, cfg))}</td>
      <td data-label="Estado">${estadoBadge(c.estado)}</td>
      <td data-label="Centro de costo">${c.centroCosto?.codigo ? `<a href="/centros-costo/${c.centroCosto.id ? `#/cc/${encodeURIComponent(c.centroCosto.id)}` : ""}"><b>${esc(c.centroCosto.codigo)}</b></a>` : '<span class="muted">—</span>'}</td>
    </tr>`).join("");
  const kpi = (n, t) => `<div class="kpi"><div class="kpi-n kpi-m">${n}</div><div class="kpi-t">${esc(t)}</div></div>`;
  return `
    <div class="kpis kpis-4">
      ${kpi(montos(r.total), `Cotizado${f.anio ? " 20" + f.anio : ""} (neto), ${r.filas.length} oferta${r.filas.length === 1 ? "" : "s"}`)}
      ${kpi(montos(r.enCurso), `En curso, ${r.nEnCurso} oferta${r.nEnCurso === 1 ? "" : "s"}`)}
      ${kpi(montos(r.ganado), `Ganado, ${r.nGanadas} oferta${r.nGanadas === 1 ? "" : "s"}`)}
      ${kpi(`${r.porVencer}${r.vencidas ? ` <span class="kpi-sub">+ ${r.vencidas} vencida${r.vencidas === 1 ? "" : "s"}</span>` : ""}`, "Vencen en 7 días o menos")}
    </div>
    <div class="filters">
      <select id="rAnio" aria-label="Año">${opciones(anios.map((a) => [a, "20" + a]), f.anio, "Todos los años")}</select>
      <select id="rTipo" aria-label="Tipo de proyecto">${opciones(TIPOS.map((t) => [t.letra, `${t.letra} · ${t.nombre}`]), f.tipo, "Todos los tipos")}</select>
      <select id="rEstado" aria-label="Estado">${opciones([["abiertas", "Abiertas"], ...ESTADO_LIST], f.estado, "Todos los estados")}</select>
      <select id="rCliente" aria-label="Cliente">${opciones(clientes, f.cliente, "Todos los clientes")}</select>
      <span class="grow"></span>
      <button type="button" class="btn" id="btnExcel">${ic("download")} Exportar a Excel</button>
    </div>
    <div class="table-wrap">
      <table class="grid cots registro">
        <thead><tr><th>N°</th><th>Cliente</th><th>Proyecto</th><th>Emisión</th><th>Vence</th><th>Vigencia</th><th class="num">Monto neto</th><th>Estado</th><th>Centro de costo</th></tr></thead>
        <tbody>${filas}</tbody>
        ${r.filas.length ? `<tfoot><tr><td colspan="6">Total de la vista (${r.filas.length} oferta${r.filas.length === 1 ? "" : "s"})</td><td class="num">${montos(r.total)}</td><td colspan="2"></td></tr></tfoot>` : ""}
      </table>
      ${r.filas.length ? "" : '<div class="empty">No hay ofertas con ese filtro.</div>'}
    </div>
    <p class="note">Una fila por oferta, con su última revisión. Vigencia: verde más de 7 días, amarillo 7 días o menos, rojo vencida; las ganadas, perdidas o desistidas quedan en gris.</p>`;
}
async function exportarRegistro() {
  const r = datosRegistro();
  const filas = [["N°", "Revisión", "Tipo", "Cliente", "Proyecto", "Emisión", "Vence", "Vigencia", "Moneda", "Monto neto", "Estado", "Responsable", "Centro de costo"],
    ...r.filas.map(({ c, v, neto }) => [c.numero, Number(c.revision ?? 0), ordenarTipos(c.tipos), c.clienteNombre, c.titulo, fechaNum(c.fechaEmision), fechaNum(v.vence),
      textoVigencia(v), c.moneda, neto, c.estado, c.responsableNombre || c.responsable || "", c.centroCosto?.codigo || ""])];
  try {
    const blob = await libroExcel(filas, "Registro");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = `Registro_cotizaciones_${state.freg.anio ? "20" + state.freg.anio : "todas"}.xlsx`;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 30000);
  } catch (e) { banner("No se pudo exportar: " + e.message, true); }
}
function vistaLista() {
  const f = state.filtros, list = filtradas();
  const clientes = [...new Set(state.cots.map((c) => c.clienteNombre).filter(Boolean))].sort((a, b) => a.localeCompare(b, "es"));
  const filas = list.map((c) => {
    const v = vencimiento(c), t = calcular(c, cfg);
    const vVencida = esAbierta(c) && c.estado !== ESTADOS.BORRADOR && v && v < state.hoy;
    const segAtras = esAbierta(c) && c.fechaSeguimiento && c.fechaSeguimiento <= state.hoy;
    return `<tr data-href="#/cotizacion/${esc(c.id)}">
      <td class="c-num">${esc(c.numero)}<span class="muted"> Rev.${esc(c.revision ?? 0)}</span></td>
      <td class="c-tit"><a href="#/cotizacion/${esc(c.id)}"><b>${esc(c.titulo || "(sin título)")}</b>${c.privada ? `<span class="priv" title="Privada">${ic("lock")}</span>` : ""}</a><span class="muted">${esc(c.clienteNombre || "Sin cliente")}</span></td>
      <td class="c-est">${estadoBadge(c.estado)}</td>
      <td class="num" data-label="Neto">${esc(fmtMonto(t.neto, c.moneda, cfg))}</td>
      <td data-label="Emisión">${esc(fecha(c.fechaEmision))}</td>
      <td data-label="Validez"${vVencida ? ' class="atraso"' : ""}>${esc(fecha(v))}</td>
      <td data-label="Seguimiento"${segAtras ? ' class="atraso"' : ""}>${esc(esAbierta(c) ? fecha(c.fechaSeguimiento) : "—")}</td>
      <td data-label="Responsable" class="c-resp">${esc(c.responsableNombre || nombreDe(c.responsable))}</td>
    </tr>`;
  }).join("");
  return `
    <div class="filters">
      <label class="search">${ic("search")}<input id="fQ" type="search" value="${esc(f.q)}" placeholder="Buscar por número, proyecto o cliente" aria-label="Buscar"></label>
      <select id="fEstado" aria-label="Estado">${opciones([["abiertas", "Abiertas"], ["", "Todos los estados"], ...ESTADO_LIST], f.estado)}</select>
      <select id="fCliente" aria-label="Cliente">${opciones(clientes, f.cliente, "Todos los clientes")}</select>
      <select id="fResp" aria-label="Responsable">${opciones(equipoOpts(), f.resp, "Todos los responsables")}</select>
      <span id="count" class="muted">${list.length} de ${state.cots.length}</span>
    </div>
    <div class="table-wrap">
      <table class="grid cots">
        <thead><tr><th>N°</th><th>Proyecto y cliente</th><th>Estado</th><th class="num">Neto</th><th>Emisión</th><th>Validez</th><th>Seguimiento</th><th>Responsable</th></tr></thead>
        <tbody>${filas}</tbody>
      </table>
      ${list.length ? "" : '<div class="empty">No hay cotizaciones con ese filtro.</div>'}
    </div>`;
}

// ---------- clientes ----------
function vistaClientes() {
  const cards = misClientes().map((c) => {
    const i = state.clientes.indexOf(c);
    const n = state.cots.filter((q) => q.clienteId === c.id || (!c.id && q.clienteNombre === c.nombre)).length;
    const k = c.contactos?.find((x) => x.principal) || c.contactos?.[0];
    return `<button class="ccard" type="button" data-cliente="${i}">
      ${logoHtml(c)}
      <span class="cc-txt"><b>${esc(c.nombre)}</b>${c.iniciales ? `<span class="chip">${esc(c.iniciales)}</span>` : ""}
        <span class="muted">${k ? `${esc(k.nombre)}${k.cargo ? " · " + esc(k.cargo) : ""}` : c.id ? "Sin contactos" : "Viene de los proyectos: completa sus datos"}</span>
        <span class="muted sm">${n} cotización${n === 1 ? "" : "es"} · ${c.contactos?.length || 0} contacto${c.contactos?.length === 1 ? "" : "s"}</span></span>
    </button>`;
  }).join("");
  return `
    <div class="bar"><p class="muted">Clientes con su logo, datos y contactos. Las iniciales son las mismas del código de documentos.
        ${state.perm.admin || state.perm.jefe ? `Son los de la <a href="/clientes/">Cartera de clientes</a>, la misma lista para toda la plataforma.` : `Para agregar un cliente o un contacto, entra a la <a href="/clientes/">Cartera de clientes</a>.`}</p>
      ${state.perm.clientesNuevos ? `<button class="btn primary" type="button" id="btnNuevoCliente">${ic("plus")} Nuevo cliente</button>` : ""}</div>
    <div class="ccards">${cards || '<p class="empty">Aún no hay clientes.</p>'}</div>`;
}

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

let clienteEditando = null, logoNuevo = null;
function abrirCliente(c = null, alGuardar = null) {
  clienteEditando = { ...(c || { nombre: "", iniciales: "", contactos: [] }), alGuardar };
  logoNuevo = c?.logo || "";
  $("dlgClienteT").textContent = c?.id ? `Editar ${c.nombre}` : c ? `Completar ${c.nombre}` : "Nuevo cliente";
  $("clienteBody").innerHTML = `
    <div class="logo-row"><span id="logoPrev">${logoHtml({ ...clienteEditando, logo: logoNuevo }, "lg")}</span>
      <div><label class="btn sm">${ic("image")} Subir logo<input type="file" id="logoFile" accept="image/*" hidden></label>
      <button type="button" class="btn ghost sm" id="logoQuitar"${logoNuevo ? "" : " hidden"}>Quitar</button>
      <p class="note">PNG o JPG. Aparece en la portada del Word.</p></div></div>
    <div class="g2">
      <label>Nombre o razón social<input name="nombre" required value="${esc(clienteEditando.nombre)}"></label>
      <label>Iniciales (2 letras)<input name="iniciales" maxlength="2" value="${esc(clienteEditando.iniciales)}" placeholder="PU" style="text-transform:uppercase"></label>
      <label>RUT<input name="rut" value="${esc(clienteEditando.rut)}" placeholder="76.000.000-0"></label>
      <label>Giro<input name="giro" value="${esc(clienteEditando.giro)}"></label>
      <label>Dirección<input name="direccion" value="${esc(clienteEditando.direccion)}"></label>
      <label>Ciudad<input name="ciudad" value="${esc(clienteEditando.ciudad)}"></label>
    </div>
    <fieldset><legend>Contactos</legend><div id="contactos">${(clienteEditando.contactos || []).map(filaContacto).join("")}</div>
      <button type="button" class="btn ghost sm" id="addContacto">${ic("plus")} Agregar contacto</button></fieldset>
    <label>Notas<textarea name="notas" rows="2">${esc(clienteEditando.notas)}</textarea></label>
    <p id="clienteMsg" class="note" role="status"></p>`;
  // Como en la Cartera de clientes: sólo un administrador elimina (el cliente lo usan otras aplicaciones).
  $("btnQuitarCliente").hidden = !(c?.id && state.perm.admin);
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

async function guardarCliente(e) {
  e.preventDefault();
  const f = $("formCliente"), msg = $("clienteMsg");
  const principal = f.querySelector("input[name=k_principal]:checked")?.value;
  const contactos = [...f.querySelectorAll(".contacto")].map((row, i) => ({
    nombre: row.querySelector("[name=k_nombre]").value.trim(), cargo: row.querySelector("[name=k_cargo]").value.trim(),
    telefono: row.querySelector("[name=k_telefono]").value.trim(), correo: row.querySelector("[name=k_correo]").value.trim(),
    principal: String(principal) === row.dataset.i,
  })).filter((k) => k.nombre || k.correo || k.telefono);
  if (contactos.length && !contactos.some((k) => k.principal)) contactos[0].principal = true;
  const v = (n) => f.elements[n].value;
  const datos = { id: clienteEditando.id || undefined, nombre: v("nombre"), iniciales: v("iniciales"), rut: v("rut").trim(), giro: v("giro").trim(),
    direccion: v("direccion").trim(), ciudad: v("ciudad").trim(), web: clienteEditando.web || "", notas: v("notas").trim(), logo: logoNuevo || "", contactos };
  msg.className = "note"; msg.textContent = "Guardando…";
  try {
    const c = await state.store.guardarCliente(validarCliente(datos, state.clientes));
    await recargar("clientes");
    $("dlgCliente").close();
    toast(`Cliente guardado: ${c.nombre}`);
    clienteEditando.alGuardar?.(c);
    if (!clienteEditando.alGuardar) render();
  } catch (err) { msg.className = "note err"; msg.textContent = err.message; }
}

// ---------- plantillas ----------
function vistaPlantillas() {
  const puede = state.perm.plantillas;
  const cards = state.plantillas.map((p) => {
    const obl = (p.secciones || []).filter((s) => s.obligatoria).length;
    return `<a class="pcard" href="#/plantilla/${esc(p.id)}">
      <span class="pc-ic">${ic("file-text")}</span>
      <span class="pc-txt"><b>${esc(p.nombre)}</b><span class="muted">${esc(p.descripcion || "")}</span>
      <span class="muted sm">${(p.secciones || []).length} secciones (${obl} obligatorias) · ${(p.items || []).length} ítems · ${(p.hitos || []).length} hitos · ${esc(p.moneda)}</span></span>
      ${puede ? `<span class="pc-ed">${ic("pencil")}</span>` : ""}</a>`;
  }).join("");
  return `
    <div class="bar"><p class="muted">Bases para partir cada cotización: secciones obligatorias u opcionales, ítems de precio, moneda, validez e hitos.</p>
      ${puede ? `<a class="btn primary" href="#/plantilla/nueva">${ic("plus")} Nueva plantilla</a>` : ""}</div>
    <div class="pcards">${cards || `<div class="empty">Aún no hay plantillas.${puede ? ' <a href="#/plantilla/nueva">Crea la primera</a>: parte con el formato de la oferta técnico-económica de Absolute.' : ""}</div>`}</div>`;
}

// ---------- editor común ----------
// Los campos llevan data-k (campo), y opcionalmente data-arr + data-i (fila de una lista) o data-sub (objeto).
function enlazar(root, obj, alCambiar) {
  const set = (el) => {
    const k = el.dataset.k; if (!k) return;
    const val = el.type === "checkbox" ? el.checked : el.dataset.num !== undefined ? num(el.value) : el.value;
    const destino = el.dataset.arr ? obj[el.dataset.arr][Number(el.dataset.i)] : el.dataset.sub ? (obj[el.dataset.sub] ||= {}) : obj;
    destino[k] = val;
    state.dirty = true;
    alCambiar?.(el);
  };
  root.addEventListener("input", (e) => { if (e.target.type !== "checkbox" && e.target.tagName !== "SELECT") set(e.target); });
  root.addEventListener("change", (e) => set(e.target));
}
const campo = (label, k, val, extra = "", attrs = "") => `<label${extra ? ` class="${extra}"` : ""}>${esc(label)}<input data-k="${k}" value="${esc(val)}" ${attrs}></label>`;
const ro = (draft) => draft._soloLectura ? " disabled" : "";

function htmlSecciones(d, plantilla = false) {
  const html = (d.secciones || []).map((s, i) => {
    const t = tipoSeccion(normalizarSeccion(s));
    return `
    <div class="seccion${!plantilla && !s.obligatoria && s.incluida === false ? " excluida" : ""}" data-sec="${i}">
      <div class="sec-top">
        <input class="sec-tit" data-arr="secciones" data-i="${i}" data-k="titulo" value="${esc(s.titulo)}" aria-label="Título de la sección"${ro(d)}>
        <select class="sec-tipo sm" data-sec-tipo="${i}" aria-label="Tipo de sección" title="Tipo de sección"${ro(d)}>${opciones(TIPOS_SECCION.map((x) => [x.tipo, x.nombre]), t)}</select>
        ${plantilla ? `<label class="check sm"><input type="checkbox" data-arr="secciones" data-i="${i}" data-k="obligatoria"${s.obligatoria ? " checked" : ""}> Obligatoria</label>`
          : s.obligatoria ? '<span class="tag">Obligatoria</span>'
          : `<label class="check sm"><input type="checkbox" data-arr="secciones" data-i="${i}" data-k="incluida"${s.incluida !== false ? " checked" : ""}${ro(d)}> Incluir</label>`}
        <span class="sec-btns">
        <button type="button" class="icon-btn sm" data-mover="secciones:${i}:-1" aria-label="Subir"${ro(d)}>${ic("arrow-up")}</button>
        <button type="button" class="icon-btn sm" data-mover="secciones:${i}:1" aria-label="Bajar"${ro(d)}>${ic("arrow-down")}</button>
        ${plantilla || !s.obligatoria ? `<button type="button" class="icon-btn sm" data-quitar="secciones:${i}" aria-label="Quitar sección"${ro(d)}>${ic("trash")}</button>` : ""}
        </span>
      </div>
      <div class="sec-cuerpo">
      <textarea data-arr="secciones" data-i="${i}" data-k="texto" rows="${Math.min(12, Math.max(t === "texto" ? 3 : 2, String(s.texto || "").split("\n").length + 1))}" placeholder="${t !== "texto" ? (t === "tabla" ? "Texto antes de la tabla (opcional)" : "Texto antes de las imágenes (opcional)") : s.obligatoria ? "Obligatoria: escribe el contenido" : "Contenido"}"${ro(d)}>${esc(s.texto)}</textarea>
      ${t === "tabla" ? htmlTablaSeccion(d, s, i) : t === "imagen" ? htmlImagenesSeccion(d, s, i) : ""}
      </div>
    </div>`; }).join("");
  if ((d.secciones || []).some((s) => tipoSeccion(s) === "imagen")) setTimeout(cargarMiniaturas, 0);
  return html + `<div class="agregar-sec"><span class="muted sm">Agregar sección:</span>
      ${TIPOS_SECCION.map((x) => `<button type="button" class="btn ghost sm" data-agregar="secciones" data-sectipo="${x.tipo}"${ro(d)}>${ic(x.tipo === "tabla" ? "file-sheet" : x.tipo === "imagen" ? "image" : "plus")} ${esc(x.tipo === "texto" ? "Texto" : x.tipo === "tabla" ? "Con tabla" : "Con imágenes")}</button>`).join("")}</div>
    <p class="note">Una línea en blanco separa párrafos. "- " al inicio es viñeta y "## " es subtítulo. {cliente} y {proyecto} se reemplazan en el Word. Las tablas salen con el formato Absolute (barra celeste y encabezados en mayúsculas) y sus filas vacías no se imprimen.</p>`;
}

// Tabla editable de una sección: celdas, agregar o quitar filas y columnas, y columna N° opcional.
function htmlTablaSeccion(d, s, i) {
  const tb = s.tabla, dis = ro(d);
  return `<div class="tabla-sec">
    <input class="tabla-tit" data-tabla-tit="${i}" value="${esc(tb.titulo)}" placeholder="Título de la tabla (vacío = ${esc(String(s.titulo || "").toLocaleUpperCase("es-CL"))})" aria-label="Título de la tabla"${dis}>
    <div class="tabla-scroll"><table>
      <thead><tr>${tb.numerar ? '<th class="c-n">N°</th>' : ""}${tb.columnas.map((c, j) => `<th><div class="th-ed"><input data-celda="${i}:h:${j}" value="${esc(c)}" placeholder="Columna ${j + 1}" aria-label="Encabezado de la columna ${j + 1}"${dis}>
        ${tb.columnas.length > 1 ? `<button type="button" class="icon-btn sm" data-tabla="${i}:qcol:${j}" aria-label="Quitar columna ${j + 1}" title="Quitar columna"${dis}>${ic("x")}</button>` : ""}</div></th>`).join("")}<th class="c-op"></th></tr></thead>
      <tbody>${tb.filas.map((f, r) => `<tr>${tb.numerar ? `<td class="c-n">${r + 1}</td>` : ""}${f.map((v, j) => `<td><input data-celda="${i}:${r}:${j}" value="${esc(v)}" aria-label="Fila ${r + 1}, ${esc(tb.columnas[j] || `columna ${j + 1}`)}"${dis}></td>`).join("")}
        <td class="c-op"><button type="button" class="icon-btn sm" data-tabla="${i}:qfila:${r}" aria-label="Quitar fila ${r + 1}" title="Quitar fila"${dis}>${ic("trash")}</button></td></tr>`).join("")}</tbody>
    </table></div>
    <div class="tabla-acc">
      <button type="button" class="btn ghost sm" data-tabla="${i}:fila"${dis}>${ic("plus")} Fila</button>
      <button type="button" class="btn ghost sm" data-tabla="${i}:col"${dis}>${ic("plus")} Columna</button>
      <label class="check sm"><input type="checkbox" data-tabla-num="${i}"${tb.numerar ? " checked" : ""}${dis}> Numerar ítems (columna N°)</label>
    </div></div>`;
}

// Imágenes de una sección: miniatura, título opcional, ancho en cm y borde negro delgado.
function htmlImagenesSeccion(d, s, i) {
  const dis = ro(d), n = s.imagenes.length;
  return `<div class="imgs-sec">${s.imagenes.map((im, k) => `
    <div class="img-sec">
      <div class="img-mini${im.borde !== false ? " con-borde" : ""}"><img data-ref="${esc(im.archivo)}" alt="${esc(im.titulo || im.nombre || "Imagen")}"></div>
      <div class="img-campos">
        <input data-img="${i}:${k}:titulo" value="${esc(im.titulo)}" placeholder="Título (opcional)" aria-label="Título de la imagen"${dis}>
        <label class="img-ancho">Ancho <input type="range" min="${IMG_ANCHO.min}" max="${IMG_ANCHO.max}" step="0.5" data-img="${i}:${k}:anchoCm" value="${esc(im.anchoCm || IMG_ANCHO.defecto)}"${dis}> <output>${esc(im.anchoCm || IMG_ANCHO.defecto)} cm</output></label>
        <label class="check sm"><input type="checkbox" data-img="${i}:${k}:borde"${im.borde !== false ? " checked" : ""}${dis}> Borde negro</label>
      </div>
      <div class="img-acc">
        <button type="button" class="icon-btn sm" data-imgacc="${i}:${k}:-1" aria-label="Subir imagen"${k === 0 ? " disabled" : dis}>${ic("arrow-up")}</button>
        <button type="button" class="icon-btn sm" data-imgacc="${i}:${k}:1" aria-label="Bajar imagen"${k === n - 1 ? " disabled" : dis}>${ic("arrow-down")}</button>
        <button type="button" class="icon-btn sm" data-imgacc="${i}:${k}:x" aria-label="Quitar imagen"${dis}>${ic("trash")}</button>
      </div>
    </div>`).join("")}
    ${d._soloLectura ? "" : `<label class="btn ghost sm subir-img">${ic("image")} Agregar imágenes<input type="file" accept="image/png,image/jpeg,image/webp,image/gif" multiple hidden data-img-subir="${i}"></label>`}
    <span class="muted sm img-estado" data-img-estado="${i}"></span>
  </div>`;
}

// Imágenes ya bajadas (o recién subidas) de esta página: archivo → Promise<Blob>.
const imgCache = new Map(), imgUrls = new Map();
function blobImagen(im) {
  const k = im?.archivo;
  if (!k) return Promise.reject(new Error("Imagen sin archivo."));
  if (!imgCache.has(k)) { const p = state.store.leerImagen(k); p.catch(() => imgCache.delete(k)); imgCache.set(k, p); }
  return imgCache.get(k);
}
function cargarMiniaturas() {
  for (const el of document.querySelectorAll("img[data-ref]:not([src])")) {
    const k = el.dataset.ref;
    if (imgUrls.has(k)) { el.src = imgUrls.get(k); continue; }
    el.src = "data:image/gif;base64,R0lGODlhAQABAAAAACw="; // vacío mientras baja
    blobImagen({ archivo: k }).then((b) => {
      if (!imgUrls.has(k)) imgUrls.set(k, URL.createObjectURL(b));
      document.querySelectorAll(`img[data-ref="${CSS.escape(k)}"]`).forEach((x) => { x.src = imgUrls.get(k); });
    }).catch((e) => { console.warn(e); el.closest(".img-mini")?.classList.add("falla"); el.alt = "No se pudo cargar la imagen"; });
  }
}

// Achica la foto (lado mayor 1800 px) antes de subirla; PNG queda PNG (diagramas, transparencias), el resto JPEG.
async function prepararImagen(file) {
  const bmp = await createImageBitmap(file);
  const r = Math.min(1, 1800 / Math.max(bmp.width, bmp.height));
  const w = Math.max(1, Math.round(bmp.width * r)), h = Math.max(1, Math.round(bmp.height * r));
  const cv = document.createElement("canvas"); cv.width = w; cv.height = h;
  const cx = cv.getContext("2d"), png = file.type === "image/png";
  if (!png) { cx.fillStyle = "#fff"; cx.fillRect(0, 0, w, h); }
  cx.drawImage(bmp, 0, 0, w, h);
  bmp.close?.();
  const blob = await new Promise((ok) => cv.toBlob(ok, png ? "image/png" : "image/jpeg", 0.88));
  return { blob, ancho: w, alto: h, ext: png ? "png" : "jpg" };
}

// Tablas e imágenes de las secciones (cotización y plantilla). avisar(): actualiza la vista preliminar.
function enlazarSecciones(root, d, repintar, avisar) {
  const sec = (i) => normalizarSeccion(d.secciones[Number(i)]);
  root.addEventListener("input", (e) => {
    const el = e.target;
    if (el.dataset.tablaTit !== undefined) { sec(el.dataset.tablaTit).tabla.titulo = el.value; state.dirty = true; }
    else if (el.dataset.celda) {
      const [i, r, j] = el.dataset.celda.split(":"), tb = sec(i).tabla;
      if (r === "h") tb.columnas[Number(j)] = el.value; else tb.filas[Number(r)][Number(j)] = el.value;
      state.dirty = true;
    } else if (el.dataset.img && el.type !== "checkbox") {
      const [i, k, campo] = el.dataset.img.split(":"), im = sec(i).imagenes[Number(k)];
      im[campo] = campo === "anchoCm" ? num(el.value) : el.value;
      if (campo === "anchoCm") el.nextElementSibling.textContent = `${el.value} cm`;
      state.dirty = true;
    }
  });
  root.addEventListener("change", async (e) => {
    const el = e.target;
    if (el.dataset.secTipo !== undefined) {
      const s = d.secciones[Number(el.dataset.secTipo)];
      if (el.value === "texto") delete s.tipo; else s.tipo = el.value;
      normalizarSeccion(s); state.dirty = true; repintar("secciones");
    } else if (el.dataset.tablaNum !== undefined) {
      sec(el.dataset.tablaNum).tabla.numerar = el.checked; state.dirty = true; repintar("secciones");
    } else if (el.dataset.img && el.type === "checkbox") {
      const [i, k] = el.dataset.img.split(":"), im = sec(i).imagenes[Number(k)];
      im.borde = el.checked; el.closest(".img-sec").querySelector(".img-mini").classList.toggle("con-borde", el.checked); state.dirty = true;
    } else if (el.dataset.imgSubir !== undefined) {
      const i = Number(el.dataset.imgSubir), s = sec(i), files = [...el.files];
      el.value = "";
      if (!files.length) return;
      const estado = root.querySelector(`[data-img-estado="${i}"]`);
      let ok = 0;
      for (const [n, f] of files.entries()) {
        if (estado) estado.textContent = `Subiendo ${n + 1} de ${files.length}…`;
        try {
          const p = await prepararImagen(f);
          const nombre = `${uid("img")}.${p.ext}`;
          const r = await state.store.subirImagen(p.blob, nombre);
          imgCache.set(r.archivo, Promise.resolve(p.blob));
          s.imagenes.push({ id: uid("g"), archivo: r.archivo, ruta: r.ruta, nombre: f.name, ancho: p.ancho, alto: p.alto, titulo: "", anchoCm: IMG_ANCHO.defecto, borde: true });
          ok++;
        } catch (err) { console.warn(err); toast(`No se pudo subir ${f.name}: ${err.message}`); }
      }
      if (ok) { state.dirty = true; repintar("secciones"); avisar(); }
      else if (estado) estado.textContent = "";
    }
  });
  root.addEventListener("click", (e) => {
    const b = e.target.closest("[data-tabla],[data-imgacc]");
    if (!b || b.disabled) return;
    if (b.dataset.tabla) {
      const [i, acc, x] = b.dataset.tabla.split(":"), tb = sec(i).tabla;
      if (acc === "fila") tb.filas.push(tb.columnas.map(() => ""));
      if (acc === "col") { tb.columnas.push(`Columna ${tb.columnas.length + 1}`); tb.filas.forEach((f) => f.push("")); }
      if (acc === "qfila") tb.filas.splice(Number(x), 1);
      if (acc === "qcol" && tb.columnas.length > 1) { tb.columnas.splice(Number(x), 1); tb.filas.forEach((f) => f.splice(Number(x), 1)); }
      state.dirty = true; repintar("secciones");
      if (acc === "fila") root.querySelector(`[data-sec="${i}"] tbody tr:last-child input`)?.focus();
      if (acc === "col") root.querySelector(`[data-sec="${i}"] thead th:nth-last-child(2) input`)?.select();
    } else {
      const [i, k, acc] = b.dataset.imgacc.split(":"), arr = sec(i).imagenes, a = Number(k);
      if (acc === "x") arr.splice(a, 1);
      else { const z = a + Number(acc); if (z < 0 || z >= arr.length) return; [arr[a], arr[z]] = [arr[z], arr[a]]; }
      state.dirty = true; repintar("secciones");
    }
    avisar();
  });
}

function htmlItems(d, plantilla = false) {
  const m = d.moneda;
  const filas = (d.items || []).map((it, i) => `
    <tr class="${!plantilla && !itemCuenta(it) ? "excluido" : ""}">
      <td class="c-n">${i + 1}</td>
      <td class="c-desc"><input data-arr="items" data-i="${i}" data-k="descripcion" value="${esc(it.descripcion)}" placeholder="Descripción" aria-label="Descripción"${ro(d)}>
        <textarea data-arr="items" data-i="${i}" data-k="detalle" rows="1" placeholder="Detalle (opcional, una línea por punto)" aria-label="Detalle"${ro(d)}>${esc(it.detalle)}</textarea></td>
      <td data-label="Tipo"><select data-arr="items" data-i="${i}" data-k="categoria" aria-label="Tipo"${ro(d)}>${opciones(CATEGORIAS, it.categoria || "Servicios")}</select></td>
      <td data-label="Unidad"><input class="w-un" data-arr="items" data-i="${i}" data-k="unidad" value="${esc(it.unidad)}" aria-label="Unidad"${ro(d)}></td>
      <td data-label="Cantidad"><input class="w-num" data-arr="items" data-i="${i}" data-k="cantidad" data-num value="${esc(it.cantidad)}" inputmode="decimal" aria-label="Cantidad"${ro(d)}></td>
      <td data-label="P. unitario (${esc(m)})"><input class="w-num" data-arr="items" data-i="${i}" data-k="precio" data-num value="${esc(it.precio)}" inputmode="decimal" aria-label="Precio unitario"${ro(d)}></td>
      <td class="num c-tot" data-label="Total" data-tot="${i}">${esc(fmtMonto(totalItem(it), m, cfg))}</td>
      <td class="c-op" data-label="Opcional">${plantilla
        ? `<label class="check sm"><input type="checkbox" data-arr="items" data-i="${i}" data-k="opcional"${it.opcional ? " checked" : ""}> Opcional</label>`
        : it.opcional ? `<label class="check sm" title="Ítem opcional: inclúyelo en el total si el cliente lo pide"><input type="checkbox" data-arr="items" data-i="${i}" data-k="incluido"${it.incluido ? " checked" : ""}${ro(d)}> Incluir</label>` : ""}</td>
      <td class="c-act"><button type="button" class="icon-btn sm" data-quitar="items:${i}" aria-label="Quitar ítem"${ro(d)}>${ic("trash")}</button></td>
    </tr>`).join("");
  return `<div class="table-wrap"><table class="grid items"><thead><tr><th>Ítem</th><th>Descripción</th><th>Tipo</th><th>Unidad</th><th>Cant.</th><th>P. unitario</th><th class="num">Total</th><th></th><th></th></tr></thead>
    <tbody>${filas}</tbody></table></div>
    <button type="button" class="btn ghost sm" data-agregar="items"${ro(d)}>${ic("plus")} Agregar ítem</button>`;
}

function htmlTotales(d) {
  const t = calcular(d, cfg), m = (n) => esc(fmtMonto(n, d.moneda, cfg));
  return `<dl class="totales">
    <dt>Subtotal</dt><dd>${m(t.subtotal)}</dd>
    ${t.descuento ? `<dt>Descuento ${esc(d.descuentoPct)}%</dt><dd>− ${m(t.descuento)}</dd>` : ""}
    <dt><b>Total neto</b></dt><dd><b>${m(t.neto)}</b></dd>
    <dt>IVA ${esc(d.ivaPct)}%</dt><dd>${m(t.iva)}</dd>
    <dt>Total con IVA</dt><dd>${m(t.total)}</dd>
    ${t.opcionales ? `<dt class="muted">Opcionales no incluidos</dt><dd class="muted">${m(t.opcionales)}</dd>` : ""}
  </dl>`;
}

function htmlHitos(d, plantilla = false) {
  const filas = (d.hitos || []).map((h, i) => `
    <tr>
      <td class="c-n">${i + 1}</td>
      <td class="c-desc"><input data-arr="hitos" data-i="${i}" data-k="nombre" value="${esc(h.nombre)}" placeholder="Hito" aria-label="Hito"${ro(d)}></td>
      <td data-label="Semana de inicio"><input class="w-num" data-arr="hitos" data-i="${i}" data-k="inicio" data-num value="${esc(h.inicio)}" inputmode="numeric" aria-label="Semana de inicio"${ro(d)}></td>
      <td data-label="Duración (sem.)"><input class="w-num" data-arr="hitos" data-i="${i}" data-k="duracion" data-num value="${esc(h.duracion)}" inputmode="numeric" aria-label="Duración en semanas"${ro(d)}></td>
      <td data-label="Pago %"><input class="w-num" data-arr="hitos" data-i="${i}" data-k="pago" data-num value="${esc(h.pago)}" inputmode="decimal" aria-label="Pago en porcentaje"${ro(d)}></td>
      <td class="c-op" data-label="">${plantilla ? `<label class="check sm"><input type="checkbox" data-arr="hitos" data-i="${i}" data-k="obligatorio"${h.obligatorio ? " checked" : ""}> Obligatorio</label>` : h.obligatorio ? '<span class="tag">Obligatorio</span>' : ""}</td>
      <td class="c-act">${plantilla || !h.obligatorio ? `<button type="button" class="icon-btn sm" data-quitar="hitos:${i}" aria-label="Quitar hito"${ro(d)}>${ic("trash")}</button>` : ""}</td>
    </tr>`).join("");
  return `<div class="table-wrap"><table class="grid items hitos"><thead><tr><th>N°</th><th>Hito</th><th>Semana inicio</th><th>Duración (sem.)</th><th>Pago %</th><th></th><th></th></tr></thead>
    <tbody>${filas}</tbody></table></div>
    <button type="button" class="btn ghost sm" data-agregar="hitos"${ro(d)}>${ic("plus")} Agregar hito</button>
    <div id="gantt">${htmlGantt(d)}</div>`;
}

function htmlGantt(d) {
  const hitos = d.hitos || [], total = Math.max(plazoHitos(hitos), 1);
  if (!hitos.length) return "";
  const pagos = pagosHitos(hitos);
  return `<div class="gantt" style="--sem:${total}">
    <div class="g-head"><span></span><div class="g-weeks">${Array.from({ length: total }, (_, i) => `<span>${i + 1}</span>`).join("")}</div></div>
    ${hitos.map((h) => { const ini = Math.max(1, num(h.inicio) || 1), dur = Math.max(0, num(h.duracion));
      return `<div class="g-row"><span class="g-name" title="${esc(h.nombre)}">${esc(h.nombre || "—")}</span><div class="g-track">
        <span class="g-bar" style="grid-column:${ini} / span ${Math.max(1, dur)}${dur ? "" : ";opacity:.35"}">${num(h.pago) ? esc(h.pago) + "%" : ""}</span></div></div>`; }).join("")}
    <p class="note">Plazo total: ${total} semana${total === 1 ? "" : "s"}${pagos ? ` · pagos ${pagos}%${Math.abs(pagos - 100) > 0.01 ? " (deben sumar 100%)" : ""}` : ""}</p>
  </div>`;
}

// Acciones comunes de las listas (agregar, quitar, mover filas).
function accionesListas(root, d, repintar) {
  root.addEventListener("click", (e) => {
    const b = e.target.closest("[data-agregar],[data-quitar],[data-mover]");
    if (!b || b.disabled) return;
    if (b.dataset.agregar) {
      const k = b.dataset.agregar;
      const nuevo = { secciones: nuevaSeccion(b.dataset.sectipo || "texto"),
        items: { id: uid("i"), descripcion: "", detalle: "", categoria: "Servicios", unidad: "gl", cantidad: 1, precio: 0, opcional: false, incluido: true },
        hitos: { id: uid("h"), nombre: "", inicio: plazoHitos(d.hitos) + 1, duracion: 1, pago: 0, obligatorio: false } }[k];
      (d[k] ||= []).push(nuevo);
      state.dirty = true; repintar(k);
      root.querySelector(`#sec-${k} tr:last-child input, #sec-${k} .seccion:last-of-type input`)?.focus();
    } else if (b.dataset.quitar) {
      const [k, i] = b.dataset.quitar.split(":");
      d[k].splice(Number(i), 1); state.dirty = true; repintar(k);
    } else {
      const [k, i, dir] = b.dataset.mover.split(":"), a = Number(i), z = a + Number(dir);
      if (z < 0 || z >= d[k].length) return;
      [d[k][a], d[k][z]] = [d[k][z], d[k][a]]; state.dirty = true; repintar(k);
    }
  });
}

// ---------- editor de cotización ----------
// ---------- ortografía ----------
// Corrector tipo Word en los cuadros de texto del editor (ver /compartido/ortografia/ortografia.js).
// No marca como error los nombres de clientes, contactos, equipo ni de la empresa.
let ortografia = null;
const BTN_ORTOGRAFIA = `<button type="button" class="btn ghost" id="btnOrto" title="Revisar ortografía (F7)">${ic("ortografia")}<span class="lbl"> Ortografía</span><span class="orto-n" id="ortoN" hidden></span></button>`;
function montarCorrector(form) {
  const b = $("btnOrto"), n = $("ortoN");
  ortografia = montarOrtografia(form, {
    palabras: () => [cfg.empresa?.nombre, cfg.empresa?.razonSocial, ...state.clientes.flatMap((c) => [c.nombre, ...(c.contactos || []).map((k) => k.nombre)]),
      ...state.equipo.map((m) => m.nombre), ...state.usuarios.map((u) => u.nombre)].filter(Boolean),
    alContar: (k) => {
      if (!b) return;
      b.hidden = k < 0;
      n.hidden = k <= 0; n.textContent = k > 0 ? String(k) : "";
      b.classList.toggle("con-errores", k > 0);
      b.title = k > 0 ? `${k} posible${k === 1 ? "" : "s"} falta${k === 1 ? "" : "s"} de ortografía: clic para revisarlas (F7)` : "Sin faltas de ortografía (F7 revisa)";
    },
    alTerminar: (k) => toast(k ? "Revisión terminada." : "Revisión terminada: no hay faltas de ortografía."),
  });
  b?.addEventListener("click", () => ortografia?.revisar());
}
addEventListener("keydown", (e) => { if (e.key === "F7" && ortografia) { e.preventDefault(); ortografia.revisar(); } });

function editorCotizacion(id) {
  let d;
  if (id === "nueva") {
    const pl = state.plantillas.find((p) => p.id === P.get("plantilla")) || state.plantillas.find((p) => p.id === sessionStorage.getItem("cot.plantilla")) || null;
    d = nuevaDesdePlantilla(pl, { responsable: { email: state.me.email, name: miembro(state.me.email)?.nombre || state.me.name }, hoy: state.hoy, cfg });
    d.privada = state.perm.privadaPorDefecto;
    state.dirty = true;
  } else {
    const c = state.cots.find((x) => x.id === id);
    if (!c) { $("view").innerHTML = '<p class="empty">No encontré esa cotización. <a href="#/cotizaciones">Volver</a></p>'; return; }
    d = structuredClone(c);
  }
  d._soloLectura = !puedeEditar(state.perm, d, state.me.email);
  state.draft = d;
  const cl = clientePorId(d.clienteId);
  const v = $("view");
  v.innerHTML = `
    <div class="ed-head">
      <a class="btn ghost sm" href="#/cotizaciones">${ic("arrow-left")} Cotizaciones</a>
      <div class="ed-title"><p class="eyebrow" id="edNumero">${esc(textoNumero(d))}${d.plantillaNombre ? ` · ${esc(d.plantillaNombre)}` : ""}</p>
        <h1 id="edTitulo">${esc(d.titulo || "Nueva cotización")}</h1></div>
      <div class="ed-estado">${estadoBadge(d.estado)}${d._soloLectura ? "" : `<button type="button" class="btn sm" id="btnEstado">Cambiar estado</button>`}${BTN_VISTA}</div>
    </div>
    ${d.antigua ? `<div class="banner">Cotización antigua cargada como ganada (antes de usar la app): el archivo original queda enlazado abajo y el Word de la app sólo muestra lo cargado aquí.</div>` : ""}
    ${d._soloLectura ? `<div class="banner">Sólo lectura: la cotización es de ${esc(d.responsableNombre || d.responsable)}. Puedes descargar el Word.</div>` : ""}
    <div id="faltan" class="faltan" hidden></div>
    <p id="archivoWord" class="archivo"></p>
    <div class="ed-split" id="edSplit">
    <form id="edForm" class="editor" autocomplete="off" onsubmit="return false">
      <section class="card" id="sec-datos">
        <h2 class="section-title">Datos de la oferta</h2>
        <div class="g3">
          ${campo("Proyecto (título)", "titulo", d.titulo, "span2", `required placeholder="Integración de filtros línea B"${ro(d)}`)}
          <div class="g2 sub"><label>N° oferta<input id="numVista" value="${esc(d.id ? d.numero : numeroProvisorio(d, state.todas, cfg))}" disabled title="Correlativo del año + año + tipo de proyecto"></label>${campo("Revisión", "revision", d.revision ?? 0, "", `data-num inputmode="numeric" disabled`)}</div>
          <div class="span3 tipos-box"><span class="lbl-t">Tipo de proyecto</span>${htmlTipos(d)}
            <span class="note" id="numNota">${d.id ? `Correlativo ${esc(partesNumero(d)?.correlativo ?? "—")} del 20${esc(partesNumero(d)?.anio || anioDe(d.fechaEmision))}.` : "El correlativo se asigna al guardar."}</span></div>
          <label>Cliente<span class="row"><select data-k="clienteId" id="selCliente"${ro(d)}>${opciones(clientesPara(d).map((c) => [c.id, c.nombre]), d.clienteId, "Elige un cliente")}</select>
            ${state.perm.clientesNuevos ? `<button type="button" class="icon-btn" id="btnClienteNuevo" title="Nuevo cliente" aria-label="Nuevo cliente"${ro(d)}>${ic("plus")}</button>` : ""}</span></label>
          <label>Atención (contacto)<select id="selContacto"${ro(d)}>${opcionesContacto(cl, d.contacto)}</select></label>
          <div class="contacto-info muted" id="contactoInfo">${infoContacto(d.contacto)}</div>
          <label>Preparada por<select data-k="responsable" id="selResp"${ro(d) || (state.perm.editarTodas ? "" : " disabled")}>${opciones(equipoOpts(), d.responsable, "—")}</select></label>
          <label>Revisada / aprobada por<select data-k="aprobador" id="selAprob"${ro(d)}>${opciones(equipoOpts(), d.aprobador, "—")}</select></label>
          ${campo("Fecha de emisión", "fechaEmision", d.fechaEmision, "", `type="date"${ro(d)}`)}
          <label>Validez de la oferta<span class="row"><input class="w-num" data-k="validezDias" data-num value="${esc(d.validezDias)}" inputmode="numeric"${ro(d)}><span class="muted" id="vence">días · vence ${esc(fecha(vencimiento(d), true))}</span></span></label>
          <label>Moneda<select data-k="moneda"${ro(d)}>${opciones(cfg.monedas.map((m) => [m.codigo, `${m.codigo} · ${m.nombre}`]), d.moneda)}</select></label>
          <div class="g2 sub">${campo("IVA %", "ivaPct", d.ivaPct, "", `data-num inputmode="decimal"${ro(d)}`)}${campo("Descuento %", "descuentoPct", d.descuentoPct, "", `data-num inputmode="decimal"${ro(d)}`)}</div>
          ${state.perm.privadaPorDefecto || d.privada ? `<label class="check privada span3"><input type="checkbox" data-k="privada"${d.privada ? " checked" : ""}${ro(d) || (state.perm.admin || normEmail(d.responsable) === state.perm.correo || !d.responsable ? "" : " disabled")}>
            ${ic("lock")} Privada: sólo la ven ${esc(normEmail(d.responsable) === state.perm.correo || !d.responsable ? "tú" : d.responsableNombre || d.responsable)} y los administradores</label>` : ""}
        </div>
      </section>
      <section class="card" id="sec-secciones"><h2 class="section-title">Contenido de la oferta</h2><div class="sec-body">${htmlSecciones(d)}</div></section>
      <section class="card" id="sec-items"><h2 class="section-title">Detalle de servicios (tabla de precios)</h2><div class="sec-body">${htmlItems(d)}</div><div id="totales">${htmlTotales(d)}</div></section>
      <section class="card" id="sec-hitos"><h2 class="section-title">Plazos e hitos</h2><div class="sec-body">${htmlHitos(d)}</div>
        ${campo("Duración de los servicios (texto del Word; vacío = suma de los hitos)", "duracionTexto", d.duracionTexto, "", `placeholder="12 semanas"${ro(d)}`)}</section>
      <section class="card" id="sec-cond"><h2 class="section-title">Condiciones</h2>
        <div class="g2">
          ${campo("Condiciones de pago", "condicionesPago", d.condicionesPago, "", `placeholder="30 días."${ro(d)}`)}
          <span></span>
          <label>Condiciones comerciales<textarea data-k="condiciones" rows="3"${ro(d)}>${esc(d.condiciones)}</textarea></label>
          <label>Observaciones del detalle de servicios<textarea data-k="observaciones" rows="3"${ro(d)}>${esc(d.observaciones)}</textarea></label>
        </div></section>
      <section class="card" id="sec-seg"><h2 class="section-title">Seguimiento</h2>${htmlSeguimiento(d)}</section>
    </form>
    <aside class="vista" id="vista" aria-label="Vista preliminar del Word"></aside>
    </div>
    <div class="ed-bar">
      ${d._soloLectura ? "" : `<button type="button" class="btn primary" id="btnGuardar">${ic("check")} Guardar</button>`}
      <button type="button" class="btn" id="btnWord">${ic("download")}<span class="lbl"> Descargar</span> Word</button>
      ${d._soloLectura ? "" : BTN_ORTOGRAFIA}
      ${!d._soloLectura && d.id && d.estado === ESTADOS.GANADA && !d.centroCosto ? `<button type="button" class="btn" id="btnCentro">${ic("plus")}<span class="lbl"> Crear</span> centro de costo</button>` : ""}
      ${!d._soloLectura && d.id ? `<button type="button" class="btn ghost" id="btnRevision" title="Copia esta oferta como Rev.${(d.revision ?? 0) + 1}">${ic("history")}<span class="lbl"> Nueva revisión</span></button>` : ""}
      <span class="grow"></span>
      ${d.id && state.perm.editarTodas ? `<button type="button" class="btn danger" id="btnEliminar">${ic("trash")}<span class="lbl"> Eliminar</span></button>` : ""}
      <span id="edMsg" class="muted" role="status"></span>
    </div>`;

  const form = $("edForm");
  const repintar = (k) => {
    if (k === "secciones") form.querySelector("#sec-secciones .sec-body").innerHTML = htmlSecciones(d);
    if (k === "items") { form.querySelector("#sec-items .sec-body").innerHTML = htmlItems(d); $("totales").innerHTML = htmlTotales(d); }
    if (k === "hitos") form.querySelector("#sec-hitos .sec-body").innerHTML = htmlHitos(d);
    if (k === "seg") $("sec-seg").innerHTML = `<h2 class="section-title">Seguimiento</h2>${htmlSeguimiento(d)}`;
  };
  enlazar(form, d, (el) => {
    const k = el.dataset.k, arr = el.dataset.arr;
    if (k === "titulo") $("edTitulo").textContent = d.titulo || "Nueva cotización";
    if (k === "tipos" || k === "fechaEmision") pintarNumero(d);
    if (k === "validezDias" || k === "fechaEmision") $("vence").textContent = `días · vence ${fecha(vencimiento(d), true)}`;
    if (k === "clienteId") { const c = clientePorId(d.clienteId); d.clienteNombre = c?.nombre || ""; d.contacto = { ...(c?.contactos?.find((x) => x.principal) || c?.contactos?.[0] || {}) }; $("selContacto").innerHTML = opcionesContacto(c, d.contacto); $("contactoInfo").innerHTML = infoContacto(d.contacto); }
    if (k === "responsable") d.responsableNombre = nombreDe(d.responsable);
    if (k === "aprobador") d.aprobadorNombre = d.aprobador ? nombreDe(d.aprobador) : "";
    if (arr === "items" || ["moneda", "ivaPct", "descuentoPct"].includes(k)) {
      if (arr === "items" && (k === "cantidad" || k === "precio")) { const td = form.querySelector(`[data-tot="${el.dataset.i}"]`); if (td) td.textContent = fmtMonto(totalItem(d.items[el.dataset.i]), d.moneda, cfg); }
      if (arr === "items" && (k === "incluido" || k === "opcional")) el.closest("tr").classList.toggle("excluido", !itemCuenta(d.items[el.dataset.i]));
      if (k === "moneda") repintar("items");
      $("totales").innerHTML = htmlTotales(d);
    }
    if (arr === "hitos") $("gantt").innerHTML = htmlGantt(d);
    if (arr === "secciones" && k === "incluida") el.closest(".seccion").classList.toggle("excluida", !el.checked);
    if (arr === "alertas" || k === "fechaSeguimiento") state.dirty = true;
  });
  accionesListas(form, d, repintar);
  enlazarTipos(form, d, () => { pintarNumero(d); state.dirty = true; });
  const vista = montarVistaPrevia({ split: $("edSplit"), aside: $("vista"), boton: $("btnVista"),
    obtener: () => ({ cot: { ...limpiar(d), numero: d.id ? d.numero : numeroProvisorio(d, state.todas, cfg) }, cliente: clientePorId(d.clienteId), cfg, equipo: state.equipo, imagen: blobImagen }) });
  enlazarSecciones(form, d, repintar, vista.actualizar);
  enVistaCambios(form, vista);
  if (!d._soloLectura) montarCorrector(form);
  editorAbierto = d._soloLectura ? null : { d, repintar, vista };
  $("selContacto").addEventListener("change", (e) => {
    const c = clientePorId(d.clienteId), k = c?.contactos?.[Number(e.target.value)];
    d.contacto = k ? { nombre: k.nombre, cargo: k.cargo, correo: k.correo, telefono: k.telefono } : { nombre: "", cargo: "", correo: "", telefono: "" };
    $("contactoInfo").innerHTML = infoContacto(d.contacto); state.dirty = true;
  });
  $("btnClienteNuevo")?.addEventListener("click", () => abrirCliente(null, (c) => {
    d.clienteId = c.id; d.clienteNombre = c.nombre; d.contacto = { ...(c.contactos?.find((x) => x.principal) || c.contactos?.[0] || {}) };
    $("selCliente").innerHTML = opciones(clientesPara(d).map((x) => [x.id, x.nombre]), d.clienteId, "Elige un cliente");
    $("selContacto").innerHTML = opcionesContacto(c, d.contacto); $("contactoInfo").innerHTML = infoContacto(d.contacto); state.dirty = true;
    vista.actualizar();
  }));
  $("sec-seg").addEventListener("click", (e) => {
    const b = e.target.closest("[data-seg]"); if (!b) return;
    const [acc, i] = b.dataset.seg.split(":");
    if (acc === "add") {
      const f = $("sec-seg").querySelector("[name=alFecha]"), n = $("sec-seg").querySelector("[name=alNota]");
      if (!f.value) { f.focus(); return; }
      d.alertas = [...(d.alertas || []), { id: uid("a"), fecha: f.value, nota: n.value.trim() || "Recordatorio", hecha: false }];
    }
    if (acc === "hecha") d.alertas[Number(i)].hecha = !d.alertas[Number(i)].hecha;
    if (acc === "quitar") d.alertas.splice(Number(i), 1);
    if (acc === "nota") {
      const n = $("sec-seg").querySelector("[name=histNota]");
      if (!n.value.trim()) { n.focus(); return; }
      d.historial = [...(d.historial || []), { fecha: new Date().toISOString(), usuario: state.me.name, texto: n.value.trim() }];
    }
    state.dirty = true; repintar("seg");
  });
  $("btnGuardar")?.addEventListener("click", () => guardarCot(d));
  $("btnWord").addEventListener("click", () => descargarWord(d));
  pintarArchivo(d);
  $("btnEstado")?.addEventListener("click", () => abrirEstado(d));
  $("btnRevision")?.addEventListener("click", () => nuevaRevision(d));
  $("btnCentro")?.addEventListener("click", () => abrirCentro(d));
  $("btnEliminar")?.addEventListener("click", async () => {
    if (!confirm(`¿Eliminar la cotización N°${d.numero} "${d.titulo}"? No se puede deshacer.`)) return;
    await state.store.quitarCotizacion(d.id); state.dirty = false; await recargar("cotizaciones"); toast("Cotización eliminada."); location.hash = "#/cotizaciones";
  });
}

function opcionesContacto(cl, actual) {
  const ks = cl?.contactos || [];
  const sel = ks.findIndex((k) => k.nombre === actual?.nombre);
  return `<option value="">${ks.length ? "Elige el contacto" : cl ? "El cliente no tiene contactos" : "Elige primero el cliente"}</option>`
    + ks.map((k, i) => `<option value="${i}"${i === sel ? " selected" : ""}>${esc(k.nombre)}${k.cargo ? " · " + esc(k.cargo) : ""}</option>`).join("");
}
const infoContacto = (k) => k?.nombre ? [k.cargo, k.correo, k.telefono].filter(Boolean).map(esc).join(" · ") || "" : "";

function htmlSeguimiento(d) {
  const ro_ = ro(d);
  return `<div class="g3">
      ${campo("Fecha de envío al cliente", "fechaEnvio", d.fechaEnvio, "", `type="date"${ro_}`)}
      ${campo("Próximo seguimiento", "fechaSeguimiento", d.fechaSeguimiento, "", `type="date"${ro_}`)}
      ${d.fechaCierre ? campo(`Fecha de cierre (${d.estado})`, "fechaCierre", d.fechaCierre, "", `type="date"${ro_}`) : "<span></span>"}
      ${d.motivoCierre ? `<p class="note span3">Motivo: ${esc(d.motivoCierre)}</p>` : ""}
      ${d.centroCosto ? `<p class="span3 cc-info">${ic("check")} Centro de costo <b>${esc(d.centroCosto.codigo)}</b>${d.centroCosto.proyecto ? ` · proyecto <b>${esc(d.centroCosto.proyecto)}</b> en Control documental` : ""}${d.centroCosto.carpetaUrl ? ` · <a href="${esc(d.centroCosto.carpetaUrl)}" target="_blank" rel="noopener">carpeta del proyecto</a>` : ""}${d.centroCosto.id ? ` · <a href="/centros-costo/#/cc/${encodeURIComponent(d.centroCosto.id)}">gastos y utilidad</a>` : ""}</p>` : ""}
    </div>
    <h3 class="sub-title">Recordatorios</h3>
    <ul class="recordatorios">${(d.alertas || []).map((a, i) => `<li class="${a.hecha ? "hecha" : a.fecha < state.hoy ? "atraso" : ""}">
        <button type="button" class="icon-btn sm" data-seg="hecha:${i}" aria-label="${a.hecha ? "Marcar pendiente" : "Marcar hecho"}"${ro_}>${ic(a.hecha ? "check" : "clock")}</button>
        <span><b>${esc(fecha(a.fecha, true))}</b> ${esc(a.nota)}</span>
        <button type="button" class="icon-btn sm" data-seg="quitar:${i}" aria-label="Quitar"${ro_}>${ic("x")}</button></li>`).join("") || '<li class="muted">Sin recordatorios.</li>'}</ul>
    ${d._soloLectura ? "" : `<div class="row add-al"><input type="date" name="alFecha" aria-label="Fecha del recordatorio"><input name="alNota" placeholder="Qué hay que hacer (ej. llamar al cliente)" aria-label="Recordatorio">
      <button type="button" class="btn sm" data-seg="add">${ic("plus")} Recordatorio</button></div>`}
    <h3 class="sub-title">Historial</h3>
    <ul class="historial">${[...(d.historial || [])].reverse().map((h) => `<li><span class="muted">${esc(new Date(h.fecha).toLocaleString("es-CL", { dateStyle: "medium", timeStyle: "short" }))} · ${esc(h.usuario)}</span> ${esc(h.texto)}</li>`).join("")}</ul>
    ${d._soloLectura ? "" : `<div class="row"><input name="histNota" placeholder="Agregar nota (ej. cliente pidió ajustar plazo)" aria-label="Nota"><button type="button" class="btn sm" data-seg="nota">Agregar nota</button></div>`}`;
}

function limpiar(d) { const { _soloLectura, ...c } = d; return c; }
function mostrarFaltan(lista) {
  const f = $("faltan"); if (!f) { if (lista.length) banner(lista.join(" "), true); return; }
  f.hidden = !lista.length;
  f.innerHTML = lista.length ? `<b>Falta completar:</b><ul>${lista.map((x) => `<li>${esc(x)}</li>`).join("")}</ul>` : "";
  if (lista.length) f.scrollIntoView({ behavior: "smooth", block: "center" });
}

// Mensaje de la barra del editor (no existe cuando se guarda desde el registro, p. ej. al crear el centro de una antigua).
const edMsg = (t) => { const e = $("edMsg"); if (e) e.textContent = t; };
async function guardarCot(d, { silencioso = false } = {}) {
  if (!String(d.titulo || "").trim()) { mostrarFaltan(["Falta el título de la cotización."]); return null; }
  edMsg("Guardando…");
  try {
    const nueva = !d.id;
    // El correlativo de una nueva se toma recién ahora, con la lista recién leída, para no repetir números.
    if (nueva && !partesNumero(d)) { await recargar("cotizaciones"); d.correlativo = 0; d.numero = ""; }
    asignarNumero(d, state.todas, cfg);
    const dup = state.todas.find((c) => c.id !== d.id && mismaOferta(c, d) && Number(c.revision ?? 0) === Number(d.revision ?? 0));
    if (dup) { edMsg(""); mostrarFaltan([`Ya existe la oferta N°${dup.numero} Rev.${d.revision ?? 0} (${dup.titulo}).`]); return null; }
    const g = await state.store.guardarCotizacion(limpiar(d));
    Object.assign(d, { id: g.id, creado: g.creado || d.creado });
    state.dirty = false;
    await recargar("cotizaciones");
    edMsg("");
    if (!silencioso) toast(`Guardada: N°${d.numero} Rev.${d.revision ?? 0}`);
    if (nueva) { rutaActual = `#/cotizacion/${encodeURIComponent(g.id)}`; history.replaceState(null, "", rutaActual); render(); }
    return g;
  } catch (e) { edMsg(""); banner("No se pudo guardar: " + e.message, true); return null; }
}

function pintarArchivo(d) {
  const el = $("archivoWord");
  if (el) el.innerHTML = d.archivoWord?.url ? `${ic("file-text")} ${d.antigua ? "Oferta original" : "Último Word guardado"}: <a href="${esc(d.archivoWord.url)}" target="_blank" rel="noopener">${esc(d.archivoWord.ruta)}</a> <span class="muted">(${esc(new Date(d.archivoWord.fecha).toLocaleString("es-CL", { dateStyle: "medium", timeStyle: "short" }))})</span>` : "";
}

async function descargarWord(d) {
  const falta = validar(d);
  mostrarFaltan(falta);
  if (falta.length) { toast("Completa lo obligatorio para descargar el Word."); return; }
  const faltas = ortografia?.total() || 0;
  if (faltas > 0 && !confirm(`Hay ${faltas} posible${faltas === 1 ? "" : "s"} falta${faltas === 1 ? "" : "s"} de ortografía (subrayadas en rojo).\n\nAceptar: descargar el Word igual.\nCancelar: revisarlas ahora.`)) { ortografia.revisar(); return; }
  const b = $("btnWord"); b.disabled = true; $("edMsg").textContent = "Generando Word…";
  try {
    const blob = await generarWord(limpiar(d), { cliente: clientePorId(d.clienteId), cfg, equipo: state.equipo, imagen: blobImagen });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = nombreArchivo(d);
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 30000);
    // Copia en la biblioteca del sitio Cotizaciones (si falla, la descarga ya se hizo).
    $("edMsg").textContent = "Guardando copia en SharePoint…";
    try {
      const ruta = rutaArchivo(d, nombreArchivo(d), cfg);
      const f = await state.store.guardarArchivo(ruta, blob);
      d.archivoWord = { url: f.webUrl, ruta, fecha: new Date().toISOString() };
      d.historial = [...(d.historial || []), { fecha: new Date().toISOString(), usuario: state.me.name, texto: `Word guardado en SharePoint: ${ruta}` }];
      if (d.id && !d._soloLectura) await guardarCot(d, { silencioso: true });
      else state.dirty = true;
      pintarArchivo(d);
      toast("Word descargado y guardado en SharePoint (sitio Cotizaciones).");
    } catch (err) {
      console.warn(err);
      toast("Word descargado, pero no se pudo guardar la copia en SharePoint.");
    }
    $("edMsg").textContent = "";
  } catch (e) { $("edMsg").textContent = ""; banner("No se pudo generar el Word: " + e.message, true); }
  finally { b.disabled = false; }
}

async function nuevaRevision(d) {
  if (state.dirty && !(await guardarCot(d, { silencioso: true }))) return;
  const max = Math.max(...state.todas.filter((c) => mismaOferta(c, d)).map((c) => Number(c.revision ?? 0)), Number(d.revision ?? 0));
  const c = { ...structuredClone(limpiar(d)), id: undefined, creado: undefined, revision: max + 1, estado: ESTADOS.BORRADOR, fechaEmision: state.hoy,
    fechaEnvio: "", fechaCierre: "", motivoCierre: "", alertas: [], centroCosto: null,
    historial: [{ fecha: new Date().toISOString(), usuario: state.me.name, texto: `Revisión ${max + 1} creada desde la Rev.${d.revision ?? 0}` }] };
  const g = await state.store.guardarCotizacion(c);
  await recargar("cotizaciones");
  state.dirty = false;
  toast(`Creada la Rev.${max + 1}`);
  location.hash = `#/cotizacion/${encodeURIComponent(g.id)}`;
}

// ---------- estado ----------
function abrirEstado(d) {
  $("estadoBody").innerHTML = `
    <div class="estados">${ESTADO_LIST.map((e) => `<label class="opt"><input type="radio" name="estado" value="${esc(e)}"${e === d.estado ? " checked" : ""}> ${estadoBadge(e)}</label>`).join("")}</div>
    <label id="motivoBox" hidden>Motivo (precio, plazo, alcance…)<input name="motivo" value="${esc(d.motivoCierre)}"></label>
    <label id="segBox" hidden>Próximo seguimiento<input type="date" name="seg" value="${esc(d.fechaSeguimiento || sumarDias(state.hoy, cfg.alertas.sinRespuestaDias))}"></label>
    <p class="note" id="estadoNota"></p>`;
  const f = $("formEstado");
  const upd = () => {
    const e = f.elements.estado.value;
    $("motivoBox").hidden = ![ESTADOS.PERDIDA, ESTADOS.DESISTIDA, ESTADOS.GANADA].includes(e);
    $("segBox").hidden = ![ESTADOS.ENVIADA, ESTADOS.NEGOCIACION].includes(e);
    $("estadoNota").textContent = e === ESTADOS.GANADA ? "Más adelante las ganadas pasarán a control de costos." : e === ESTADOS.ENVIADA ? "Se guarda la fecha de envío y se agenda el seguimiento." : "";
  };
  f.onchange = upd; upd();
  f.onsubmit = async (ev) => {
    ev.preventDefault();
    const e = f.elements.estado.value;
    if (e === d.estado) { $("dlgEstado").close(); return; }
    if ([ESTADOS.ENVIADA, ESTADOS.NEGOCIACION, ESTADOS.GANADA].includes(e)) {
      const falta = validar(d);
      if (falta.length) { $("dlgEstado").close(); mostrarFaltan(falta); toast("Completa lo obligatorio antes de enviarla."); return; }
    }
    const antes = d.estado;
    d.estado = e;
    if (e === ESTADOS.ENVIADA && !d.fechaEnvio) d.fechaEnvio = state.hoy;
    if ([ESTADOS.ENVIADA, ESTADOS.NEGOCIACION].includes(e)) { d.fechaSeguimiento = f.elements.seg.value; d.fechaCierre = ""; d.motivoCierre = ""; }
    if ([ESTADOS.GANADA, ESTADOS.PERDIDA, ESTADOS.DESISTIDA].includes(e)) { d.fechaCierre = state.hoy; d.motivoCierre = f.elements.motivo.value.trim(); }
    if (e === ESTADOS.BORRADOR) d.fechaCierre = "";
    d.historial = [...(d.historial || []), { fecha: new Date().toISOString(), usuario: state.me.name, texto: `Estado: ${antes} → ${e}${d.motivoCierre && !esAbierta(d) ? ` (${d.motivoCierre})` : ""}` }];
    $("dlgEstado").close();
    if (await guardarCot(d, { silencioso: true })) {
      toast(`Estado: ${e}`); state.dirty = false; render();
      if (e === ESTADOS.GANADA && !d.centroCosto) abrirCentro(state.draft || d);
    }
  };
  $("dlgEstado").showModal();
}

// ---------- editor de plantilla ----------
function editorPlantilla(id) {
  const base = id === "nueva" ? { ...plantillaVacia(cfg), nombre: state.plantillas.length ? "" : "Oferta técnico-económica" } : state.plantillas.find((p) => p.id === id);
  if (!base) { $("view").innerHTML = '<p class="empty">No encontré esa plantilla. <a href="#/plantillas">Volver</a></p>'; return; }
  const d = structuredClone(base);
  d._soloLectura = !state.perm.plantillas;
  if (id === "nueva") state.dirty = true;
  $("view").innerHTML = `
    <div class="ed-head">
      <a class="btn ghost sm" href="#/plantillas">${ic("arrow-left")} Plantillas</a>
      <div class="ed-title"><p class="eyebrow">Plantilla de cotización</p><h1 id="edTitulo">${esc(d.nombre || "Nueva plantilla")}</h1></div>
      <div class="ed-estado"><button type="button" class="btn sm" id="btnUsar">${ic("plus")} Usar en una cotización</button>${BTN_VISTA}</div>
    </div>
    ${d._soloLectura ? '<div class="banner">Sólo los supervisores y administradores cambian las plantillas.</div>' : ""}
    <div class="ed-split" id="edSplit">
    <form id="edForm" class="editor" autocomplete="off" onsubmit="return false">
      <section class="card"><h2 class="section-title">Datos de la plantilla</h2><div class="g3">
        ${campo("Nombre", "nombre", d.nombre, "span2", `required${ro(d)}`)}
        <label>Moneda<select data-k="moneda"${ro(d)}>${opciones(cfg.monedas.map((m) => [m.codigo, `${m.codigo} · ${m.nombre}`]), d.moneda)}</select></label>
        ${campo("Descripción", "descripcion", d.descripcion, "span2", ro(d))}
        <div class="g2 sub">${campo("Validez (días)", "validezDias", d.validezDias, "", `data-num inputmode="numeric"${ro(d)}`)}${campo("IVA %", "ivaPct", d.ivaPct, "", `data-num inputmode="decimal"${ro(d)}`)}</div>
        <div class="span3 tipos-box"><span class="lbl-t">Tipo de proyecto por defecto</span>${htmlTipos(d)}<span class="note">Las cotizaciones hechas con esta plantilla parten con estos tipos.</span></div>
      </div></section>
      <section class="card" id="sec-secciones"><h2 class="section-title">Secciones</h2><p class="note">Las obligatorias no se pueden quitar de la cotización y deben tener texto para descargar el Word.</p><div class="sec-body">${htmlSecciones(d, true)}</div></section>
      <section class="card" id="sec-items"><h2 class="section-title">Ítems de precio predefinidos</h2><p class="note">Los opcionales quedan fuera del total hasta que se incluyan en la cotización.</p><div class="sec-body">${htmlItems(d, true)}</div></section>
      <section class="card" id="sec-hitos"><h2 class="section-title">Hitos</h2><div class="sec-body">${htmlHitos(d, true)}</div></section>
      <section class="card"><h2 class="section-title">Condiciones</h2><div class="g2">
        ${campo("Condiciones de pago", "condicionesPago", d.condicionesPago, "", ro(d))}<span></span>
        <label class="span2">Condiciones comerciales<textarea data-k="condiciones" rows="3"${ro(d)}>${esc(d.condiciones)}</textarea></label></div></section>
    </form>
    <aside class="vista" id="vista" aria-label="Vista preliminar del Word"></aside>
    </div>
    <div class="ed-bar">
      ${d._soloLectura ? "" : `<button type="button" class="btn primary" id="btnGuardar">${ic("check")} Guardar plantilla</button>${BTN_ORTOGRAFIA}`}
      <span class="grow"></span>
      ${d.id && !d._soloLectura ? `<button type="button" class="btn danger" id="btnEliminar">${ic("trash")}<span class="lbl"> Eliminar</span></button>` : ""}
      <span id="edMsg" class="muted" role="status"></span>
    </div>`;
  const form = $("edForm");
  const repintar = (k) => {
    form.querySelector(`#sec-${k} .sec-body`).innerHTML = k === "secciones" ? htmlSecciones(d, true) : k === "items" ? htmlItems(d, true) : htmlHitos(d, true);
  };
  enlazar(form, d, (el) => {
    if (el.dataset.k === "nombre") $("edTitulo").textContent = d.nombre || "Nueva plantilla";
    if (el.dataset.arr === "hitos") $("gantt").innerHTML = htmlGantt(d);
    if (el.dataset.arr === "items" && ["cantidad", "precio"].includes(el.dataset.k)) { const td = form.querySelector(`[data-tot="${el.dataset.i}"]`); if (td) td.textContent = fmtMonto(totalItem(d.items[el.dataset.i]), d.moneda, cfg); }
    if (el.dataset.k === "moneda") repintar("items");
  });
  accionesListas(form, d, repintar);
  enlazarTipos(form, d, () => { state.dirty = true; });
  const vista = montarVistaPrevia({ split: $("edSplit"), aside: $("vista"), boton: $("btnVista"), obtener: () => ({ ...ejemploPlantilla(d), imagen: blobImagen }),
    nota: "Ejemplo con un cliente y proyecto ficticios; en la cotización se completan con los datos reales." });
  enlazarSecciones(form, d, repintar, vista.actualizar);
  enVistaCambios(form, vista);
  if (!d._soloLectura) montarCorrector(form);
  $("btnUsar").addEventListener("click", () => { if (state.dirty && d.id === undefined) { toast("Guarda la plantilla primero."); return; } nuevaCot(d.id); });
  $("btnGuardar")?.addEventListener("click", async () => {
    if (!String(d.nombre || "").trim()) { toast("Ponle nombre a la plantilla."); form.querySelector("[data-k=nombre]").focus(); return; }
    try {
      const { _soloLectura, ...p } = d;
      const g = await state.store.guardarPlantilla(p);
      d.id = g.id; state.dirty = false; await recargar("plantillas"); toast("Plantilla guardada.");
      if (id === "nueva") { rutaActual = `#/plantilla/${encodeURIComponent(g.id)}`; history.replaceState(null, "", rutaActual); render(); }
    } catch (e) { banner("No se pudo guardar: " + e.message, true); }
  });
  $("btnEliminar")?.addEventListener("click", async () => {
    if (!confirm(`¿Eliminar la plantilla "${d.nombre}"? Las cotizaciones hechas con ella no cambian.`)) return;
    await state.store.quitarPlantilla(d.id); state.dirty = false; await recargar("plantillas"); location.hash = "#/plantillas";
  });
}

// ---------- tipo de proyecto y número ----------
// Botones V, P, M, E (uno o varios). Cambian d.tipos y, en una cotización, las letras del N°.
function htmlTipos(d) {
  const t = ordenarTipos(d.tipos);
  return `<div class="tipos" role="group" aria-label="Tipo de proyecto">${TIPOS.map((x) => `<button type="button" class="tipo" data-tipo="${x.letra}" aria-pressed="${t.includes(x.letra)}"${ro(d)}><b>${x.letra}</b> ${esc(x.nombre)}</button>`).join("")}</div>`;
}
function enlazarTipos(root, d, alCambiar) {
  root.addEventListener("click", (e) => {
    const b = e.target.closest("[data-tipo]"); if (!b || b.disabled) return;
    const on = b.getAttribute("aria-pressed") !== "true";
    b.setAttribute("aria-pressed", String(on));
    const t = ordenarTipos(d.tipos);
    d.tipos = on ? ordenarTipos(t + b.dataset.tipo) : t.replace(b.dataset.tipo, "");
    alCambiar();
    root.dispatchEvent(new Event("change"));
  });
}
const textoNumero = (d) => `N°${(d.id ? d.numero : numeroProvisorio(d, state.todas, cfg)) || "—"} Rev.${d.revision ?? 0}`;
function pintarNumero(d) {
  if (d.id) asignarNumero(d, state.todas, cfg);
  if ($("numVista")) $("numVista").value = d.id ? d.numero : numeroProvisorio(d, state.todas, cfg);
  const eb = $("edNumero"); if (eb) eb.textContent = textoNumero(d) + (d.plantillaNombre ? ` · ${d.plantillaNombre}` : "");
}

// ---------- centro de costo ----------
// Al ganar una oferta: centro de costo CC-<N°> con el monto y presupuesto por categoría y, si se marca,
// el proyecto en Control documental: uno nuevo (carpeta en el sitio Cotizaciones + lista Proyectos) o uno ya
// registrado, cuya carpeta se reutiliza.
function abrirCentro(d) {
  const cc = centroDesdeCot(limpiar(d), { hoy: d.antigua ? d.fechaCierre || state.hoy : state.hoy, cfg });
  const cl = clientePorId(d.clienteId);
  const m = (n) => esc(fmtMonto(n, d.moneda, cfg));
  const proys = proyectosDelCliente(cc.clienteNombre, cl?.iniciales), hayProy = proys.mismos.length + proys.otros.length > 0;
  $("centroBody").innerHTML = `
    <p class="note">Desde la oferta N°${esc(d.numero)} Rev.${esc(d.revision ?? 0)} · ${esc(d.titulo)}</p>
    <div class="g2">
      <label>Código<input name="codigo" value="${esc(cc.codigo)}" required></label>
      <label>Jefe de proyecto<select name="jefe">${opciones(equipoOpts(), cc.jefe, "—")}</select></label>
      <label>Cliente<input value="${esc(cc.clienteNombre)}" disabled></label>
      <label>N° orden de compra del cliente<input name="oc" value="${esc(d.ocCliente || "")}" placeholder="OC 4500…"></label>
      <label>Monto adjudicado neto (${esc(d.moneda)})<input name="monto" value="${esc(cc.monto)}" inputmode="decimal"></label>
      <label>Fecha de inicio<input type="date" name="inicio" value="${esc(cc.fechaInicio)}"></label>
    </div>
    <h3 class="sub-title">Presupuesto inicial (desde los ítems de la oferta)</h3>
    <dl class="totales izq">${cc.presupuesto.map((x) => `<dt>${esc(x.categoria)}</dt><dd>${m(x.monto)}</dd>`).join("")}<dt><b>Total</b></dt><dd><b>${m(cc.presupuesto.reduce((s, x) => s + x.monto, 0))}</b></dd></dl>
    <fieldset class="opt-proy" role="radiogroup">
      <legend>Proyecto en Control documental</legend>
      <label class="check"><input type="radio" name="proyecto" value="nuevo" checked> Crear el proyecto nuevo <b>${esc(codigoProyecto(cc))}</b> con su carpeta</label>
      <label class="check"><input type="radio" name="proyecto" value="existente"${hayProy ? "" : " disabled"}> Usar la carpeta de un proyecto existente${hayProy ? "" : ` <span class="muted">(no hay proyectos registrados)</span>`}</label>
      <label class="check"><input type="radio" name="proyecto" value="no"> Sin proyecto por ahora</label>
    </fieldset>
    <div class="g2" id="proyBox">
      <label>Iniciales del cliente (código de documentos)<input name="iniciales" value="${esc(cl?.iniciales || "")}" maxlength="2" placeholder="TO"></label>
      <p class="note">Carpeta: ${esc(carpetaProyecto(cc, cfg))} (sitio Cotizaciones)</p>
    </div>
    <div id="proyExBox" hidden>
      <label>Proyecto<select name="proyExistente">${opcionesProyectos(proys.mismos, proys.otros, cc.clienteNombre)}</select></label>
      <p class="note" id="proyExNota"></p>
    </div>
    <p class="note err" id="centroMsg" role="status"></p>`;
  const f = $("formCentro");
  const modo = () => f.querySelector("[name=proyecto]:checked")?.value || "no";
  const proyElegido = () => state.proyectos.find((p) => p.codigo === f.elements.proyExistente.value);
  const notaEx = () => { const p = proyElegido(); $("proyExNota").innerHTML = p ? (p.url ? `Carpeta: <a href="${esc(p.url)}" target="_blank" rel="noopener">${esc(p.nombre)}</a>` : "Este proyecto no tiene enlace a su carpeta.") : ""; };
  const verModo = () => { $("proyBox").hidden = modo() !== "nuevo"; $("proyExBox").hidden = modo() !== "existente"; if (modo() === "existente") notaEx(); };
  f.querySelectorAll("[name=proyecto]").forEach((r) => r.addEventListener("change", () => (modo() === "existente" ? $("proyExBox") : $("proyBox")).scrollIntoView({ block: "nearest" })));
  f.querySelectorAll("[name=proyecto]").forEach((r) => { r.onchange = verModo; });
  f.elements.proyExistente.onchange = notaEx;
  verModo();
  f.onsubmit = async (ev) => {
    ev.preventDefault();
    const btn = f.querySelector("[type=submit]"), msg = $("centroMsg");
    msg.textContent = "";
    try {
      const datos = validarCentro({ ...cc, codigo: f.elements.codigo.value.trim().toUpperCase(), oc: f.elements.oc.value.trim(), monto: num(f.elements.monto.value),
        fechaInicio: f.elements.inicio.value, jefe: f.elements.jefe.value, jefeNombre: f.elements.jefe.value ? nombreDe(f.elements.jefe.value) : "" }, state.centros);
      const conProyecto = modo() === "nuevo", iniciales = f.elements.iniciales.value.trim().toUpperCase();
      const existente = modo() === "existente" ? proyElegido() : null;
      if (conProyecto && !/^[A-Z]{2}$/.test(iniciales)) throw new Error("Las iniciales del cliente deben ser 2 letras (ej. TO).");
      if (modo() === "existente" && !existente) throw new Error("Elige el proyecto existente.");
      btn.disabled = true; msg.className = "note"; msg.textContent = "Creando centro de costo…";
      let g = await state.store.guardarCentro(datos);
      let aviso = "";
      if (conProyecto) {
        try {
          msg.textContent = "Creando la carpeta y el proyecto…";
          const carpeta = await state.store.crearCarpeta(carpetaProyecto(g, cfg));
          const p = await state.store.crearProyecto({ codigo: codigoProyecto(g), nombre: `${g.codigo} · ${g.nombre}`, carpetaUrl: carpeta.webUrl, cliente: g.clienteNombre, iniciales });
          g = await state.store.guardarCentro({ ...g, proyecto: { codigo: p.codigo, carpetaUrl: carpeta.webUrl } });
        } catch (e) { console.warn(e); aviso = ` El proyecto no se pudo crear: ${e.message}`; }
      } else if (existente) {
        // Se vincula al proyecto ya registrado: no se crea carpeta ni se toca la lista Proyectos.
        try { g = await state.store.guardarCentro({ ...g, proyecto: { codigo: existente.codigo, carpetaUrl: existente.url || "" } }); }
        catch (e) { console.warn(e); aviso = ` No se pudo vincular el proyecto: ${e.message}`; }
      }
      d.centroCosto = { id: g.id, codigo: g.codigo, proyecto: g.proyecto?.codigo || "", carpetaUrl: g.proyecto?.carpetaUrl || "" };
      d.historial = [...(d.historial || []), { fecha: new Date().toISOString(), usuario: state.me.name, texto: `Centro de costo ${g.codigo} creado${g.proyecto ? `, ${existente ? "vinculado al proyecto existente" : "con el proyecto"} ${g.proyecto.codigo} en Control documental` : ""}` }];
      await guardarCot(d, { silencioso: true });
      await recargar("centros");
      $("dlgCentro").close();
      render();
      toast(`Centro de costo ${g.codigo} creado.${aviso}`);
      if (aviso) banner(aviso.trim(), true);
    } catch (e) { msg.className = "note err"; msg.textContent = e.message; }
    finally { btn.disabled = false; }
  };
  $("dlgCentro").showModal();
}

// ---------- cotización antigua ya ganada ----------
// Ofertas enviadas y ganadas antes de la app: se cargan con su N° de siempre, el monto adjudicado y el archivo
// original (PDF o Word, a la misma carpeta Ofertas/<Cliente>/<N° Rev - Proyecto>/), quedan Ganadas y se ofrece
// crear su centro de costo enseguida, para registrar después sus facturas y pagos en Finanzas.
function abrirAntigua() {
  const yo = normEmail(state.me.email);
  const clientes = misClientes().filter((c) => c.nombre).map((c) => [c.id || `nombre:${c.nombre}`, c.nombre]).sort((a, b) => a[1].localeCompare(b[1], "es"));
  const a = { tipos: "" };
  const montoCampo = (k) => `<label>${esc(k)}<input name="m${k}" inputmode="decimal" placeholder="0"></label>`;
  $("antiguaBody").innerHTML = `
    <p class="note">Para ofertas que ya se enviaron y se ganaron antes de usar la app. Quedan en el registro como <b>Ganadas</b>,
      con su N° de siempre, y enseguida puedes crear su centro de costo para ordenar sus facturas y pagos.</p>
    <label class="archivo-ant">Archivo de la oferta enviada (PDF o Word, opcional)
      <input type="file" name="archivo" accept=".pdf,.doc,.docx,application/pdf,application/msword,application/vnd.openxmlformats-officedocument.wordprocessingml.document"></label>
    <p class="note" id="antLeido"></p>
    <div class="g3">
      <label>N° de oferta<input name="numero" required placeholder="6925 o 7026VP" autocapitalize="characters"></label>
      <label>Revisión<input name="revision" value="0" inputmode="numeric"></label>
      <label>Moneda<select name="moneda">${opciones(cfg.monedas.map((m) => [m.codigo, `${m.codigo} · ${m.nombre}`]), cfg.monedaPorDefecto)}</select></label>
      <label class="span2">Proyecto (título)<input name="titulo" required placeholder="Integración de filtros línea B"></label>
      <label>Cliente<select name="cliente" required>${opciones(clientes, "", "Elige un cliente")}</select></label>
      <div class="span3 tipos-box"><span class="lbl-t">Tipo de proyecto</span>${htmlTipos(a)}</div>
      <label>Fecha de emisión<input type="date" name="emision" required max="${esc(state.hoy)}"></label>
      <label>Fecha en que se ganó<input type="date" name="cierre" max="${esc(state.hoy)}"></label>
      <label>Preparada por<select name="resp">${opciones(equipoOpts(), equipoOpts().some(([c]) => c === yo) ? yo : "", "—")}</select></label>
    </div>
    <h3 class="sub-title">Monto adjudicado neto (sin IVA)</h3>
    <div class="g3">${CATEGORIAS.map(montoCampo).join("")}</div>
    <p class="note">Total adjudicado: <b id="antTotal">—</b>. Si no sabes el desglose, pon todo en Servicios. Es el presupuesto inicial del centro de costo.</p>
    <div class="g2">
      <label>N° orden de compra del cliente (opcional)<input name="oc" placeholder="OC 4500…"></label>
      <label>Nota (opcional)<input name="nota" placeholder="Ej. se adjudicó por correo del 12-03"></label>
    </div>
    <label class="check"><input type="checkbox" name="crearCC" checked> Crear el centro de costo al guardar</label>
    <p class="note err" id="antMsg" role="status"></p>`;
  const f = $("formAntigua"), el = f.elements;
  const total = () => CATEGORIAS.reduce((s, k) => s + num(el["m" + k].value), 0);
  const pintarTotal = () => { $("antTotal").textContent = total() > 0 ? fmtMonto(total(), el.moneda.value, cfg) : "—"; };
  const pintarTipos = () => f.querySelectorAll("[data-tipo]").forEach((b) => b.setAttribute("aria-pressed", String(ordenarTipos(a.tipos).includes(b.dataset.tipo))));
  enlazarTipos(f.querySelector(".tipos-box"), a, () => {});
  f.oninput = (e) => { if (/^m|^moneda$/.test(e.target.name)) pintarTotal(); };
  f.onchange = (e) => {
    if (e.target.name === "moneda") pintarTotal();
    if (e.target.name === "numero" && !a.tipos) { a.tipos = ordenarTipos(e.target.value.replace(/^[^A-Z]*\d+/i, "")); pintarTipos(); }
    if (e.target.name !== "archivo") return;
    const file = e.target.files[0]; $("antLeido").textContent = "";
    if (!file) return;
    const r = leerNombreOferta(file.name), puse = [];
    if (r.numero && !el.numero.value) { el.numero.value = r.numero; puse.push(`N°${r.numero}`); if (!a.tipos) { a.tipos = ordenarTipos(r.numero.replace(/^\d+/, "")); pintarTipos(); } }
    if (r.revision !== null && el.revision.value === "0") { el.revision.value = r.revision; puse.push(`Rev.${r.revision}`); }
    if (r.titulo && !el.titulo.value) { el.titulo.value = r.titulo; puse.push("el proyecto"); }
    $("antLeido").textContent = puse.length ? `Del nombre del archivo se completó ${puse.join(", ")}. Revísalo.` : "";
  };
  f.onsubmit = async (ev) => {
    ev.preventDefault();
    const btn = f.querySelector("[type=submit]"), msg = $("antMsg");
    msg.className = "note err"; msg.textContent = "";
    try {
      const cv = el.cliente.value, cl = cv.startsWith("nombre:") ? null : clientePorId(cv);
      const resp = el.resp.value;
      const c = cotizacionAntigua({
        numero: el.numero.value, revision: el.revision.value, tipos: a.tipos, titulo: el.titulo.value,
        clienteId: cl?.id || "", clienteNombre: cl?.nombre || cv.replace(/^nombre:/, ""),
        fechaEmision: el.emision.value, fechaCierre: el.cierre.value, moneda: el.moneda.value,
        montos: Object.fromEntries(CATEGORIAS.map((k) => [k, num(el["m" + k].value)])),
        responsable: resp, responsableNombre: resp ? nombreDe(resp) : "", oc: el.oc.value, nota: el.nota.value,
      }, { cots: state.todas, cfg, usuario: state.me.name });
      btn.disabled = true; msg.className = "note";
      const file = el.archivo.files[0];
      if (file) {
        msg.textContent = "Subiendo el archivo a SharePoint…";
        const nombre = file.name.replace(/[\\/:*?"<>|#%]+/g, " ").trim() || "oferta";
        const ruta = rutaArchivo(c, nombre, cfg);
        try { const g = await state.store.guardarArchivo(ruta, file); c.archivoWord = { url: g.webUrl, ruta, fecha: new Date().toISOString() }; c.historial[0].texto += ` (archivo: ${ruta})`; }
        catch (e) { throw new Error(`No se pudo subir el archivo: ${e.message}`); }
      }
      msg.textContent = "Guardando la cotización…";
      const g = await state.store.guardarCotizacion(c);
      await recargar("cotizaciones");
      $("dlgAntigua").close();
      const d = state.todas.find((x) => x.id === g.id) || { ...c, id: g.id };
      toast(`Cargada como ganada: N°${d.numero} Rev.${d.revision ?? 0}`);
      if (location.hash !== "#/registro") location.hash = "#/registro"; else render();
      if (el.crearCC.checked) abrirCentro(structuredClone(d));
    } catch (e) { msg.className = "note err"; msg.textContent = e.message; }
    finally { btn.disabled = false; }
  };
  $("dlgAntigua").showModal();
  el.archivo.focus();
}

// Proyectos registrados (lista Proyectos + /config/proyectos.js), primero los del mismo cliente.
const normNombre = (x) => String(x || "").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
function proyectosDelCliente(nombre, iniciales) {
  const norm = normNombre, n = norm(nombre), ini = String(iniciales || "").toUpperCase();
  const mismo = (p) => (n && norm(p.cliente) === n) || (ini && p.iniciales === ini);
  const todos = (state.proyectos || []).filter((p) => p.codigo);
  return { mismos: todos.filter(mismo), otros: todos.filter((p) => !mismo(p)) };
}
function opcionesProyectos(mismos, otros, cliente) {
  const op = (p) => `<option value="${esc(p.codigo)}">${esc(p.nombre)}${p.nombre.includes(p.codigo) ? "" : ` (${esc(p.codigo)})`}</option>`;
  if (!mismos.length) return otros.map(op).join("");
  return `<optgroup label="${esc(cliente || "Mismo cliente")}">${mismos.map(op).join("")}</optgroup>${otros.length ? `<optgroup label="Otros clientes">${otros.map(op).join("")}</optgroup>` : ""}`;
}

// ---------- vista preliminar ----------
const BTN_VISTA = `<button type="button" class="btn sm" id="btnVista" aria-pressed="true">${ic("eye")}<span class="lbl"> Vista previa</span></button>`;
// Cualquier cambio del formulario (escribir, marcar, agregar o mover filas) actualiza la vista.
function enVistaCambios(form, vista) {
  form.addEventListener("input", vista.actualizar);
  form.addEventListener("change", vista.actualizar);
  form.addEventListener("click", (e) => { if (e.target.closest("[data-agregar],[data-quitar],[data-mover],[data-tabla],[data-imgacc]")) vista.actualizar(); });
}
// Una plantilla se muestra como una cotización de ejemplo, con datos ficticios donde irán los reales.
function ejemploPlantilla(p) {
  const { _soloLectura, ...pl } = p;
  const yo = { email: state.me?.email || "", name: miembro(state.me?.email)?.nombre || state.me?.name || "" };
  const c = nuevaDesdePlantilla({ ...pl, nombre: pl.nombre || "Plantilla" }, { responsable: yo, hoy: state.hoy, cfg });
  c.numero = numeroProvisorio(c, state.todas, cfg);
  Object.assign(c, { titulo: "Nombre del proyecto", clienteNombre: "Cliente de ejemplo", contacto: { nombre: "Nombre del contacto", cargo: "Cargo" } });
  return { cot: c, cliente: null, cfg, equipo: state.equipo };
}

// ---------- nueva cotización ----------
function nuevaCot(plantillaId) {
  try { sessionStorage.setItem("cot.plantilla", plantillaId || ""); } catch {}
  if (location.hash === "#/cotizacion/nueva") render(); else location.hash = "#/cotizacion/nueva";
}
function elegirBase() {
  if (!state.plantillas.length) { nuevaCot(""); return; }
  $("listaBases").innerHTML = state.plantillas.map((p) => `<button type="button" class="base" data-base="${esc(p.id)}">${ic("file-text")}
      <span><b>${esc(p.nombre)}</b><span class="muted">${esc(p.descripcion || "")}</span></span></button>`).join("")
    + `<button type="button" class="base vacia" data-base="">${ic("file")}<span><b>En blanco</b><span class="muted">Con las secciones estándar de Absolute.</span></span></button>`;
  $("dlgNueva").showModal();
}

// ---------- datos ----------
async function recargar(...que) {
  const s = state.store;
  const tareas = {
    equipo: async () => { state.equipo = await s.equipo(); },
    clientes: async () => { state.clientes = unirClientes(await s.clientes(), state.conocidos); },
    plantillas: async () => { state.plantillas = (await s.plantillas()).sort((a, b) => a.nombre.localeCompare(b.nombre, "es")); },
    cotizaciones: async () => { state.todas = await s.cotizaciones(); state.cots = state.todas.filter((c) => puedeVer(state.perm, c)); },
    centros: async () => { state.centros = await s.centros().catch(() => []); },
  };
  await Promise.all((que.length ? que : Object.keys(tareas)).map((k) => tareas[k]()));
}

// Listas que faltan y que esta persona sí necesita. Para SharePoint, una lista sin permiso de lectura "no existe"
// (responde 404). CentrosCosto está en /sites/Administracion y es de otra aplicación (Centros de costo): Cotizaciones
// funciona sin ella, así que sólo se avisa al administrador (que puede crearla). A un jefe que aún no está en el grupo
// "Centros Usuarios" o a un ingeniero le salía "no puedo abrir la lista" y se le escondía Nueva cotización.
// Se filtra aquí y no sólo con faltan(["centros"]): justo después de publicar, el navegador puede tener aún el
// datos.js anterior (sin ese parámetro) y el aviso volvía a salir (pasó el 2026-12-11 tras el PR #99).
function faltanListas() {
  const centros = state.store.l?.centros?.name;
  return state.store.faltan().filter((n) => state.perm?.admin || n !== centros);
}

function renderSetup(estado) {
  const faltan = faltanListas();
  const partes = [];
  if (faltan.length) {
    partes.push(state.perm.admin
      ? `<div class="setup-row"><div><b>Primera vez: faltan las listas de cotizaciones.</b> Se crean en ${esc(state.store.location)}: ${faltan.map((x) => `<b>${esc(x)}</b>`).join(", ")} (hace falta ser propietario del sitio).</div>
        <button class="btn primary" type="button" data-setup="listas">Crear listas</button></div>`
      : `<div class="setup-row err"><div>No puedo abrir ${faltan.length === 1 ? "la lista" : "las listas"} ${faltan.map((x) => `<b>${esc(x)}</b>`).join(", ")}: tu cuenta aún no tiene permiso en SharePoint (o la lista no existe). Pide a un administrador que entre a <b>Gestión de usuarios › Acceso en SharePoint</b> y pulse <b>Volver a aplicar</b> en Cotizaciones; luego cierra y vuelve a abrir esta página.</div></div>`);
  }
  for (const x of state.store.columnasFaltan?.() || []) {
    partes.push(`<div class="setup-row err">A la lista <b>${esc(x.lista)}</b> le faltan columnas (${x.columnas.map(esc).join(", ")}) y no pude crearlas. Un propietario del sitio debe entrar a Cotizaciones para que se creen solas, o agregarlas como columnas de texto con esos nombres.</div>`);
  }
  const errores = new Set(Object.entries(estado).filter(([, v]) => v === "error").map(([k]) => state.store.l?.[k]?.error || "error"));
  for (const e of errores) partes.push(`<div class="setup-row err">No se pudieron leer las listas de cotizaciones: ${esc(e)}</div>`);
  $("setup").innerHTML = partes.join(""); $("setup").hidden = !partes.length;
}

// ---------- inicio ----------
function wire() {
  $("btnNueva").addEventListener("click", elegirBase);
  $("btnAntiguaHead").addEventListener("click", abrirAntigua);
  $("listaBases").addEventListener("click", (e) => { const b = e.target.closest("[data-base]"); if (!b) return; $("dlgNueva").close(); nuevaCot(b.dataset.base); });
  document.querySelectorAll("dialog").forEach((dl) => dl.addEventListener("click", (e) => { if (e.target.closest("[data-close]")) dl.close(); }));
  const v = $("view");
  v.addEventListener("input", (e) => { if (e.target.id === "fQ") { state.filtros.q = e.target.value; const pos = e.target.selectionStart; v.innerHTML = vistaLista(); const q = $("fQ"); q.focus(); q.setSelectionRange(pos, pos); } });
  v.addEventListener("change", (e) => {
    const m = { fEstado: "estado", fCliente: "cliente", fResp: "resp" }[e.target.id];
    if (m) { state.filtros[m] = e.target.value; v.innerHTML = vistaLista(); }
    const r = { rAnio: "anio", rTipo: "tipo", rEstado: "estado", rCliente: "cliente" }[e.target.id];
    if (r) { state.freg[r] = e.target.value; v.innerHTML = vistaRegistro(); }
  });
  v.addEventListener("click", (e) => {
    const t = e.target;
    const fe = t.closest("[data-filtro-estado]"); if (fe) state.filtros.estado = fe.dataset.filtroEstado;
    const tr = t.closest("tr[data-href]"); if (tr && !t.closest("a")) location.hash = tr.dataset.href;
    const cc = t.closest("[data-cliente]"); if (cc) abrirCliente(state.clientes[Number(cc.dataset.cliente)]);
    if (t.closest("#btnNuevoCliente")) abrirCliente(null);
    if (t.closest("#btnExcel")) exportarRegistro();
  });
  $("formCliente").addEventListener("submit", guardarCliente);
  $("formCliente").addEventListener("click", async (e) => {
    if (e.target.closest("#addContacto")) { const box = $("contactos"); box.insertAdjacentHTML("beforeend", filaContacto({ principal: !box.children.length }, Date.now())); box.lastElementChild.querySelector("input").focus(); }
    const q = e.target.closest("[data-quitar-contacto]"); if (q) q.closest(".contacto").remove();
    if (e.target.closest("#logoQuitar")) { logoNuevo = ""; $("logoPrev").innerHTML = logoHtml({ ...clienteEditando, logo: "" }, "lg"); $("logoQuitar").hidden = true; }
  });
  $("formCliente").addEventListener("change", async (e) => {
    if (e.target.id !== "logoFile" || !e.target.files[0]) return;
    try { logoNuevo = await reducirLogo(e.target.files[0]); $("logoPrev").innerHTML = logoHtml({ ...clienteEditando, logo: logoNuevo }, "lg"); $("logoQuitar").hidden = false; }
    catch { $("clienteMsg").className = "note err"; $("clienteMsg").textContent = "No pude leer esa imagen."; }
  });
  $("btnQuitarCliente").addEventListener("click", async () => {
    if (!confirm(`¿Eliminar el cliente ${clienteEditando.nombre}? Sus cotizaciones se conservan.`)) return;
    await state.store.quitarCliente(clienteEditando.id); await recargar("clientes"); $("dlgCliente").close(); render();
  });
  $("setup").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-setup]"); if (!b) return;
    b.disabled = true;
    try { await state.store.crearListas(); renderSetup(await state.store.estado()); await recargar(); render(); toast("Listas creadas."); }
    catch (err) { b.disabled = false; banner("No se pudieron crear las listas: " + err.message, true); }
  });
}

async function main() {
  wire();
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  if (!acc) { $("sub").textContent = "Inicia sesión"; await auth.login(); return; }
  let projects = Promise.resolve([]);
  if (DEMO) {
    const como = P.get("como");
    const u = DEMO_USERS.find((x) => como && x.correo.startsWith(como)) || DEMO_USERS[0];
    state.account = { email: u.correo, name: u.nombre };
    state.roles = new MockRoleRegistry(DEMO_USERS);
    const demo = datosDemo(state.hoy);
    state.store = new MockCotStore(demo);
    projects = Promise.resolve(demo.proyectos || []);
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint.");
  } else {
    const g = new GraphLibrary(auth), api = (u, o) => g.api(u, o);
    state.account = { email: acc.username, name: acc.name };
    state.roles = new RoleRegistry(api);
    state.store = new CotStore(api, cfg);
    // Los proyectos (para la lista de clientes conocidos) se leen en paralelo con el resto, no antes.
    projects = new ProjectRegistry(api).load().catch(() => []);
  }
  $("userName").textContent = state.account.name || state.account.email;
  $("sub").textContent = "Cargando…";
  const [who, estado, proyectos] = await Promise.all([state.roles.whoAmI(state.account), state.store.estado(), projects]);
  state.me = who.user; state.usuarios = who.users;
  const iso = window.ABSOLUTE_ISO?.codigo?.segmentos?.find((s) => s.clave === "proyecto")?.opciones || [];
  state.conocidos = clientList(iso, proyectos);
  state.proyectos = proyectos || [];
  if (estado.equipo === "ok") state.equipo = await state.store.equipo().catch(() => []);
  state.perm = permisosCot(state.me, state.equipo);
  renderSetup(estado);
  if (!state.perm.ver) {
    $("sub").textContent = "Sin acceso";
    $("head").hidden = true; $("setup").hidden = true;
    $("view").innerHTML = `<div class="empty">No tienes acceso a Cotizaciones. Un administrador lo asigna en Gestión de usuarios.</div>`;
    return;
  }
  // El equipo ya se leyó arriba (para los permisos): no se vuelve a pedir.
  await recargar("clientes", "plantillas", "cotizaciones", "centros").catch((e) => banner("No se pudieron leer las cotizaciones: " + e.message, true));
  $("sub").textContent = state.perm.permiso;
  $("tabs").hidden = false;
  $("btnNueva").hidden = !state.perm.crear || !!faltanListas().length;
  $("btnAntiguaHead").hidden = $("btnNueva").hidden;
  montarHerramientas();
  render();
}

main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
