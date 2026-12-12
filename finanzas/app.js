// Finanzas: facturas de cada centro de costo por estado de pago, pagos confirmados a mano y avisos de vencimiento.
//
// Las listas FacturasCC, PagosCC y ConfigFinanzas viven en el sitio de ADMINISTRACIÓN (datos de dinero, CLAUDE.md).
// Los centros de costo, sus gastos y las cotizaciones se leen con CentrosStore (/centros-costo/datos.js).
// Sólo entran los administradores y las personas con acceso a finanzas (ConfigFinanzas.Acceso).
// Los avisos diarios por correo los manda un flujo de Power Automate (AVISOS-POWER-AUTOMATE.md); aquí se ve qué
// incluye el correo de hoy y se puede mandar a mano desde el correo de quien está conectado.
// Modo demo: ?demo=1 (datos simulados, nada se guarda); ?demo=1&como=ana entra como una persona de finanzas.
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { AccesoSharePoint } from "/sharepoint/permisos-apps.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS, normEmail } from "/sharepoint/roles.js";
import { libroExcel, descargar } from "/compartido/excel.js";
import { centrosConfig, CentrosStore, MockCentrosStore, resumenCentro, fmt } from "/centros-costo/datos.js";
import { TipoCambio, TipoCambioDemo } from "/centros-costo/tipo-cambio.js";
import {
  finConfig, FinanzasStore, MockFinanzasStore, ESTADOS_FACT, CONFIG_VACIA, estadoFactura, textoEstado, montosFactura, vencimientoFactura,
  facturasDesdeEstadosPago, validarFactura, validarPago, resumenCobranza, resumenCentroFin, pendientes, avisosDelDia, correoResumen,
  puedeFinanzas, puedeConfigurarAcceso, normalizarCorreos, nombreEP, rutaArchivoFin, fmtCLP, hoyISO,
  esHistorica, centroTxt, deudaPorCliente, facturadoPorMes, diasCobro,
} from "./datos.js";
import { leerLibro, registrosHistorico, prepararImportacion, foliosFaltantes, fechaCorta, sugerirCentro, datosCentro } from "./importar.js";
import { cargarJSZip } from "/cotizaciones/word.js";
import { FILTROS_AV_VACIOS, filtrarAvanzado, totalesSeleccion, pagosEnLote, lotesDePagos } from "./masivo.js";
import { datosDemo, VALORES_DEMO } from "./demo.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = finConfig();
const ccCfg = centrosConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const fechaNum = (iso) => { const [y, m, d] = String(iso || "").slice(0, 10).split("-"); return y ? `${d}-${m}-${y}` : "—"; };
const num = (v) => { const s = String(v ?? "").trim(); if (!s) return 0;
  const limpio = /,/.test(s) ? s.replace(/\./g, "").replace(",", ".") : /^\d{1,3}(\.\d{3})+$/.test(s) ? s.replace(/\./g, "") : s;
  const n = Number(limpio); return Number.isFinite(n) ? n : 0; };
const fmtNum = (n, dec = 0) => new Intl.NumberFormat("es-CL", { maximumFractionDigits: dec }).format(Number(n) || 0);
const m = (n, moneda) => esc(fmt(n, moneda, ccCfg));
const clp = (n) => esc(fmtCLP(n));
const opciones = (list, sel, vacio) => (vacio !== undefined ? `<option value="">${esc(vacio)}</option>` : "") + list.map((o) => {
  const [v, t] = Array.isArray(o) ? o : [o, o];
  return `<option value="${esc(v)}"${String(v) === String(sel ?? "") ? " selected" : ""}>${esc(t)}</option>`;
}).join("");

const state = {
  auth: null, fin: null, cc: null, roles: null, me: null, tc: null, conf: { ...CONFIG_VACIA },
  facturas: [], pagos: [], centros: [], cots: [], gastos: [],
  hoy: hoyISO(), filtro: { estado: "pendientes", q: "", centro: "" },
  // Importación del histórico (Excel): se lee en el navegador; el archivo no se modifica.
  imp: { nombre: "", registros: null, plazo: null, asignar: {}, correcciones: {}, centroElegido: {}, ver: "problemas", cargando: false, progreso: "", hecho: null },
  clientes: null, clientesError: "",
};

function toast(msg) { const t = $("toast"); t.textContent = msg; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500); }
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const centroDe = (id) => state.centros.find((c) => c.id === id) || null;
const cotDe = (cc) => (cc ? state.cots.find((c) => c.id === cc.cotId) || null : null);
const est = (f) => estadoFactura(f, state.pagos, state.hoy);
const claseEstado = { [ESTADOS_FACT.POR_EMITIR]: "por-emitir", [ESTADOS_FACT.EMITIDA]: "emitida", [ESTADOS_FACT.PARCIAL]: "parcial",
  [ESTADOS_FACT.VENCIDA]: "vencida", [ESTADOS_FACT.PAGADA]: "pagada", [ESTADOS_FACT.ANULADA]: "anulada" };
const pronto = (e) => e.venceEn !== null && e.venceEn !== undefined && e.venceEn <= state.conf.diasAntes;
const pill = (e) => `<span class="fpill ${claseEstado[e.estado]}${pronto(e) ? " pronto" : ""}">${esc(textoEstado(e))}</span>`;
// En tablas: el estado corto y el detalle (días, abono) debajo.
const detalleEstado = (e) => e.estado === ESTADOS_FACT.VENCIDA ? `hace ${e.diasVencida} día${e.diasVencida === 1 ? "" : "s"}${e.parcial ? ", con abono" : ""}`
  : e.venceEn === 0 ? "vence hoy" : e.venceEn !== null && e.venceEn !== undefined && e.venceEn <= 7 ? `vence en ${e.venceEn} día${e.venceEn === 1 ? "" : "s"}` : "";
const pillCorto = (e) => `<span class="fpill ${claseEstado[e.estado]}${pronto(e) ? " pronto" : ""}">${esc(e.estado)}</span>${detalleEstado(e) ? `<span class="sub">${esc(detalleEstado(e))}</span>` : ""}`;

// ---------- navegación ----------
function ruta() {
  const h = location.hash.replace(/^#\/?/, "");
  const [vista, id] = h.split("/");
  return { vista: vista || "resumen", id: id ? decodeURIComponent(id) : "" };
}
window.addEventListener("hashchange", render);

function render() {
  if (!state.acceso) return;
  const { vista, id } = ruta();
  const v = $("view");
  document.querySelectorAll("#tabs a").forEach((a) => a.setAttribute("aria-current", a.dataset.tab === vista ? "page" : "false"));
  $("tabs").hidden = vista === "cc";
  $("head").hidden = vista === "cc";
  try {
    v.innerHTML = vista === "cc" ? vistaCentro(id) : vista === "facturas" ? vistaFacturas() : vista === "avisos" ? vistaAvisos() : vista === "importar" ? vistaImportar() : vistaResumen();
  } catch (e) { console.error(e); v.innerHTML = `<p class="empty err">${esc(e.message)}</p>`; }
}

// ---------- resumen ----------
function vistaResumen() {
  const r = resumenCobranza(state.facturas, state.pagos, state.hoy);
  const porEmitir = Object.entries(r.porEmitir).map(([mo, v]) => `<div>${m(v, mo)}</div>`).join("") || "—";
  const kpi = (val, tit, sub = "", cls = "") => `<div class="kpi ${cls}"><div class="kpi-n kpi-m">${val}</div><div class="kpi-t">${esc(tit)}</div>${sub ? `<div class="kpi-s">${sub}</div>` : ""}</div>`;
  const ag = [["Al día", r.aging.alDia, ""], ["1 a 30 días", r.aging.d30, "warn"], ["31 a 60 días", r.aging.d60, "bad"], ["61 a 90 días", r.aging.d90, "bad"], ["Más de 90", r.aging.mas90, "bad"]];
  const max = Math.max(1, ...ag.map((x) => x[1]));
  const pend = pendientes(state.facturas, state.pagos, state.cots, state.conf, state.hoy);
  const hoyAv = avisosDelDia(state.facturas, state.pagos, state.cots, state.conf, state.hoy);
  const sinPlan = state.centros.filter((cc) => (cc.estado || "Activo") === "Activo" && !state.facturas.some((f) => f.centroId === cc.id));
  return `
    <div class="kpis kpis-4">
      ${kpi(clp(r.porCobrar), "Por cobrar", `${r.nPorCobrar} factura${r.nPorCobrar === 1 ? "" : "s"} emitida${r.nPorCobrar === 1 ? "" : "s"} con saldo`)}
      ${kpi(`<span class="${r.vencido ? "neg" : ""}">${clp(r.vencido)}</span>`, "Vencido", `${r.nVencidas} factura${r.nVencidas === 1 ? "" : "s"} pasada${r.nVencidas === 1 ? "" : "s"} de fecha`)}
      ${kpi(`<span class="pos">${clp(r.cobrado30)}</span>`, "Cobrado últimos 30 días", "pagos confirmados")}
      ${kpi(porEmitir, "Por emitir (neto)", `${r.nPorEmitir} estado${r.nPorEmitir === 1 ? "" : "s"} de pago sin factura`)}
    </div>
    <div class="cols cc-cols">
      <section class="card">
        <div class="card-head"><h2 class="section-title">Antigüedad de lo que falta cobrar</h2></div>
        <div class="aging">${ag.map(([t, v, c]) => `<div class="ag-row"><span>${t}</span><div class="meter"><div class="t"><div class="f ${c}" style="width:${(v / max * 100).toFixed(1)}%"></div></div></div><span class="num">${clp(v)}</span></div>`).join("")}</div>
        <p class="note">Saldo de las facturas emitidas según los días desde su vencimiento. Plazo por defecto: ${cfg.plazoPagoDias} días desde la emisión (Ley 21.131).</p>
      </section>
      <section class="card">
        <div class="card-head"><h2 class="section-title">Requiere atención</h2><span class="grow"></span><a class="btn sm" href="#/avisos">Correo de hoy: ${hoyAv.length} aviso${hoyAv.length === 1 ? "" : "s"}</a></div>
        ${pend.length ? `<ul class="alertas">${pend.slice(0, 12).map(filaPendiente).join("")}</ul>` : '<p class="empty">Nada vencido ni por vencer.</p>'}
      </section>
    </div>
    ${seccionClientesYMeses()}
    ${sinPlan.length ? `<section class="card mt">
      <div class="card-head"><h2 class="section-title">Centros sin facturas preparadas</h2></div>
      <ul class="alertas">${sinPlan.map((cc) => { const eps = facturasDesdeEstadosPago(cc, cotDe(cc));
        return `<li class="alerta" data-nivel="proxima"><span class="punto"></span><a class="al-txt" href="#/cc/${esc(cc.id)}"><b>${esc(cc.codigo)} · ${esc(cc.nombre || "")}</b>
          <span class="muted">${esc(cc.clienteNombre || "")} · ${eps.length === 1 && !eps[0].numeroEP ? "sin estados de pago: una factura por el proyecto completo" : `${eps.length} estados de pago en la oferta`}</span></a>
          <button type="button" class="btn sm" data-preparar="${esc(cc.id)}">Preparar facturas</button></li>`; }).join("")}</ul>
    </section>` : ""}`;
}
// Lo que reemplaza el dashboard del Excel: deuda por cliente, facturado por mes, días de cobro y retenciones.
function seccionClientesYMeses() {
  const emitidas = state.facturas.filter((f) => f.folio);
  if (!emitidas.length) return "";
  const r = resumenCobranza(state.facturas, state.pagos, state.hoy);
  const dc = diasCobro(state.facturas, state.pagos, state.hoy);
  const clientes = deudaPorCliente(state.facturas, state.pagos, state.hoy);
  const meses = facturadoPorMes(state.facturas, state.hoy, 12), maxMes = Math.max(1, ...meses.map((x) => x.total));
  const nomMes = (k) => new Intl.DateTimeFormat("es-CL", { month: "short", year: "2-digit" }).format(new Date(`${k}-15T12:00:00`));
  return `
    <section class="card mt">
        <div class="card-head"><h2 class="section-title">Deuda por cliente</h2></div>
        <div class="table-wrap"><table class="grid cots deuda"><thead><tr><th>Cliente</th><th class="num">Al día</th><th class="num">Vencido</th><th class="num">Retenciones</th><th class="num">Facturado</th></tr></thead>
        <tbody>${clientes.map((c) => `<tr><td data-label="Cliente"><b>${esc(c.cliente)}</b><span class="muted">${c.n} factura${c.n === 1 ? "" : "s"}${c.nVencidas ? ` · ${c.nVencidas} vencida${c.nVencidas === 1 ? "" : "s"}` : ""}</span></td>
          <td class="num" data-label="Al día">${c.alDia ? clp(c.alDia) : "—"}</td><td class="num" data-label="Vencido">${c.vencido ? `<span class="neg">${clp(c.vencido)}</span>` : "—"}</td>
          <td class="num" data-label="Retenciones">${c.retencion ? clp(c.retencion) : "—"}</td><td class="num" data-label="Facturado">${clp(c.facturado)}</td></tr>`).join("")}</tbody></table></div>
    </section>
    <section class="card mt">
        <div class="card-head"><h2 class="section-title">Facturado por mes</h2></div>
        <div class="aging meses">${meses.map((x) => `<div class="ag-row"><span>${esc(nomMes(x.mes))}</span><div class="meter"><div class="t"><div class="f" style="width:${(x.total / maxMes * 100).toFixed(1)}%"></div></div></div><span class="num">${x.total ? clp(x.total) : "—"}</span></div>`).join("")}</div>
        <div class="wf mt">
          <div class="row"><span>Días promedio de cobro <span class="muted">(pagadas en los últimos 12 meses)</span></span><span>${dc.promedio === null ? "—" : `${dc.promedio} días`}</span></div>
          <div class="row"><span>Retenciones por cobrar <span class="muted">(${r.nRetenciones} factura${r.nRetenciones === 1 ? "" : "s"})</span></span><span>${clp(r.retenciones)}</span></div>
          ${r.porRevisar ? `<div class="row"><span>Facturas del histórico por revisar</span><span><a href="#/facturas" data-ir-revisar>${r.porRevisar}</a></span></div>` : ""}
        </div>
        <p class="note">Facturado con IVA según la fecha de emisión. Las retenciones son lo que el mandante retiene según sus condiciones: no vencen con la factura y se cobran aparte.</p>
    </section>`;
}
function filaPendiente(a) {
  const href = a.tipo === "factura" ? (a.ref.centroId ? `#/cc/${encodeURIComponent(a.ref.centroId)}` : "#/facturas") : `/cotizaciones/#/cotizacion/${encodeURIComponent(a.ref.id)}`;
  return `<li class="alerta" data-nivel="${a.nivel === "vencida" ? "vencida" : "hoy"}"><span class="punto"></span>
    <a class="al-txt" href="${href}"><b>${esc(a.titulo)}</b><span class="muted">${esc(a.detalle)}</span></a>
    <span class="al-cuando">${a.monto ? m(a.monto, a.moneda) : ""}</span></li>`;
}

// ---------- facturas ----------
const FILTROS = [["pendientes", "Por cobrar"], ["vencidas", "Vencidas"], ["emitir", "Por emitir"], ["pagadas", "Pagadas"], ["retenciones", "Retenciones"], ["revisar", "Por revisar"], ["", "Todas"]];
function pasaFiltro(f, k) {
  const ee = est(f), e = ee.estado;
  if (k === "retenciones") return ee.retencion > 0;
  if (k === "revisar") return !!f.porRevisar && ee.saldo > 0;
  if (k === "pendientes") return [ESTADOS_FACT.EMITIDA, ESTADOS_FACT.PARCIAL, ESTADOS_FACT.VENCIDA].includes(e);
  if (k === "vencidas") return e === ESTADOS_FACT.VENCIDA;
  if (k === "emitir") return e === ESTADOS_FACT.POR_EMITIR;
  if (k === "pagadas") return e === ESTADOS_FACT.PAGADA;
  return true;
}
const SIN_CENTRO = "__sin";
// Las del histórico (sin centro) van al final, de la más reciente a la más antigua.
const ordenFact = (a, b) => (!a.centroId - !b.centroId) || (!a.centroId && !b.centroId ? String(b.fechaEmision || "").localeCompare(String(a.fechaEmision || "")) || Number(b.folio) - Number(a.folio) : 0)
  || String(a.centro).localeCompare(String(b.centro)) || (a.numeroEP || 0) - (b.numeroEP || 0) || String(a.fechaEmision || "9").localeCompare(String(b.fechaEmision || "9"));
function facturasFiltradas() {
  const f = state.filtro, q = f.q.trim().toLowerCase();
  return state.facturas.filter((x) => pasaFiltro(x, f.estado)).filter((x) => !f.centro || (f.centro === SIN_CENTRO ? !x.centroId : x.centroId === f.centro))
    .filter((x) => !q || [x.folio, x.centro, x.centroNombre, x.cliente, x.estadoPago, x.oc].some((s) => String(s || "").toLowerCase().includes(q))).sort(ordenFact);
}
function tablaFacturas(lista, { conCentro = true } = {}) {
  if (!lista.length) return "";
  const filas = lista.map((f) => { const e = est(f), cc = centroDe(f.centroId);
    const acc = e.estado === ESTADOS_FACT.POR_EMITIR ? `<button type="button" class="btn sm" data-emitir="${esc(f.id)}">Emitir</button>`
      : e.saldo + e.retencion > 0 ? `<button type="button" class="btn sm primary" data-pagar="${esc(f.id)}">Registrar pago</button>`
      : e.pagado ? `<button type="button" class="btn sm ghost" data-pagar="${esc(f.id)}">Ver pagos</button>` : "";
    return `<tr data-factura="${esc(f.id)}">
      <td class="c-tit" data-label="Factura">${f.folio ? `<b>N° ${esc(f.folio)}</b>` : '<span class="muted">Sin emitir</span>'}${esHistorica(f) ? ' <span class="ftag">Histórico</span>' : ""}${f.porRevisar && e.saldo ? ' <span class="ftag revisar">Por revisar</span>' : ""}${f.oc ? `<span class="sub">OC ${esc(f.oc)}</span>` : ""}${f.pdf?.url ? ` <a class="adj" href="${esc(f.pdf.url)}" target="_blank" rel="noopener">${ic("link")} PDF</a>` : ""}</td>
      ${conCentro ? `<td class="c-cc" data-label="Centro">${f.centroId ? `<a href="#/cc/${esc(f.centroId)}"><b>${esc(f.centro)}</b></a>` : `<b class="muted">${esc(centroTxt(f))}</b>`}<span class="muted">${esc(f.cliente || cc?.clienteNombre || "")}</span></td>` : ""}
      <td class="c-ep" data-label="Estado de pago">${esc(nombreEP(f))}${f.porcentaje ? ` <span class="muted">${esc(fmtNum(f.porcentaje, 2))} %</span>` : ""}</td>
      <td class="c-fecha" data-label="Emisión">${esc(fechaNum(f.fechaEmision))}</td>
      <td class="c-fecha" data-label="Vence">${esc(fechaNum(e.vence))}</td>
      <td class="num" data-label="Total">${f.folio ? clp(f.total) : `<span class="muted">${m(f.netoCentro, f.moneda)} neto</span>`}</td>
      <td class="num" data-label="Saldo">${f.folio && e.estado !== ESTADOS_FACT.ANULADA ? clp(e.saldo) : "—"}${e.retencion ? `<span class="sub">+ ${clp(e.retencion)} retención</span>` : ""}</td>
      <td class="c-est" data-label="Estado">${pillCorto(e)}</td>
      <td class="c-act">${acc}</td></tr>`; }).join("");
  return `<div class="table-wrap"><table class="grid cots facturas"><thead><tr><th>Factura</th>${conCentro ? "<th>Centro</th>" : ""}<th>Estado de pago</th><th>Emisión</th><th>Vence</th>
    <th class="num">Total</th><th class="num">Saldo</th><th>Estado</th><th></th></tr></thead><tbody>${filas}</tbody></table></div>`;
}
function vistaFacturas() {
  const f = state.filtro, lista = facturasFiltradas();
  const seg = FILTROS.filter(([v]) => !["retenciones", "revisar"].includes(v) || state.facturas.some((x) => pasaFiltro(x, v)) || f.estado === v).map(([v, t]) => `<button type="button" role="radio" data-estado="${v}" aria-checked="${f.estado === v}">${t} <span class="muted">${state.facturas.filter((x) => pasaFiltro(x, v)).length}</span></button>`).join("");
  const centros = state.centros.map((c) => [c.id, `${c.codigo} · ${c.nombre || ""}`]);
  if (state.facturas.some((x) => !x.centroId)) centros.push([SIN_CENTRO, "Sin centro (histórico)"]);
  return `
    <div class="filters">
      <div class="seg" role="radiogroup" aria-label="Estado" id="segEstado">${seg}</div>
      <label class="search">${ic("search")}<input id="fQ" type="search" placeholder="Buscar folio, centro o cliente" value="${esc(f.q)}" aria-label="Buscar"></label>
      <select id="fCentro" aria-label="Centro de costo">${opciones(centros, f.centro, "Todos los centros")}</select>
      <button type="button" class="btn" id="btnExcel">${ic("download")} Exportar a Excel</button>
      ${state.facturas.some((x) => esHistorica(x) && !x.centroId) && state.centros.length ? `<button type="button" class="btn" id="btnAsignar">Asignar centros</button>` : ""}
      <button type="button" class="btn" id="btnAvanzadas" aria-haspopup="dialog">${ic("settings")} Acciones avanzadas</button>
      <button type="button" class="btn primary" id="btnNueva">${ic("plus")} Nueva factura</button>
    </div>
    ${tablaFacturas(lista) || `<div class="empty">${state.facturas.length ? "No hay facturas con ese filtro." : "Aún no hay facturas. Ábrelas desde un centro de costo con “Preparar facturas”, o con “Nueva factura”."}</div>`}
    <p class="note">“Vencida” la pone la plataforma sola cuando pasa la fecha de vencimiento y queda saldo. Cada pago se confirma a mano al verlo en el banco.</p>`;
}
async function exportar(lista = facturasFiltradas(), nombre = "Facturas") {
  const filas = [["Centro", "Proyecto", "Cliente", "Estado de pago", "%", "Folio", "OC", "Emisión", "Vence", "Neto", "IVA", "Total", "Pagado", "Saldo", "Retención por cobrar", "Estado", "Días vencida", "Origen", "Por revisar"],
    ...lista.map((f) => { const e = est(f);
      return [centroTxt(f), f.centroNombre || centroDe(f.centroId)?.nombre || "", f.cliente, nombreEP(f), f.porcentaje || "", f.folio || "", f.oc || "", fechaNum(f.fechaEmision), fechaNum(e.vence),
        f.neto || "", f.iva || "", f.total || "", e.pagado, e.saldo, e.retencion || "", e.estado, e.diasVencida || "", f.origen || "App", f.porRevisar && e.saldo ? "Sí" : ""]; })];
  try { descargar(await libroExcel(filas, "Facturas"), `${nombre}_${state.hoy}.xlsx`); } catch (e) { banner("No se pudo exportar: " + e.message, true); }
}

// ---------- centro ----------
function vistaCentro(id) {
  const cc = centroDe(id);
  if (!cc) return `<p class="empty">No encontré ese centro de costo. <a href="#/resumen">Volver</a></p>`;
  const rc = resumenCentro(cc, state.gastos, cotDe(cc), ccCfg);
  const r = resumenCentroFin(cc, state.facturas, state.pagos, { hoy: state.hoy, gastadoCLP: rc.gastadoCLP });
  const propias = state.facturas.filter((f) => f.centroId === cc.id).sort(ordenFact);
  const pctCobrado = r.facturado ? r.pctFacturado * r.cobrado / r.facturado : 0;
  const fila = (t, v, cls = "") => `<div class="row ${cls}"><span>${t}</span><span>${v}</span></div>`;
  const eps = facturasDesdeEstadosPago(cc, cotDe(cc));
  return `
    <div class="ed-head cc-head">
      <a class="btn ghost sm" href="#/facturas">${ic("arrow-left")} Facturas</a>
      <div class="ed-title"><h1>${esc(cc.codigo)} <span class="muted">· ${esc(cc.nombre || "")}</span></h1>
        <p class="muted">${esc(cc.clienteNombre || "")}${cc.oc ? ` · ${esc(cc.oc)}` : ""} · Adjudicado ${m(cc.monto, cc.moneda)} neto</p></div>
      <div class="cc-acts">
        <a class="btn" href="/centros-costo/#/cc/${encodeURIComponent(cc.id)}">${ic("file-text")}<span class="lbl"> Gastos y utilidad</span></a>
        ${propias.length ? "" : `<button type="button" class="btn" data-preparar="${esc(cc.id)}">Preparar facturas</button>`}
        <button type="button" class="btn primary" data-nueva-cc="${esc(cc.id)}">${ic("plus")} Agregar factura</button>
      </div>
    </div>
    <div class="cols cc-cols">
      <section class="card">
        <div class="card-head"><h2 class="section-title">Facturado y cobrado</h2></div>
        <div class="meter fin"><div class="t"><div class="f cobrado" style="width:${pctCobrado.toFixed(1)}%"></div><div class="f facturado" style="width:${(r.pctFacturado - pctCobrado).toFixed(1)}%"></div></div></div>
        <div class="legend"><span><i class="cobrado"></i>Cobrado</span><span><i class="facturado"></i>Facturado sin cobrar</span><span><i></i>Por facturar ${esc(fmtNum(r.pctPorFacturar, 1))} %</span></div>
        <div class="wf">
          ${fila(`Facturado <span class="muted">(${esc(fmtNum(r.pctFacturado, 1))} % de lo adjudicado)</span>`, clp(r.facturado))}
          ${fila("Cobrado", `<span class="pos">${clp(r.cobrado)}</span>`)}
          ${fila("Por cobrar", clp(r.saldo))}
          ${r.vencido ? fila("De eso, vencido", `<span class="neg">${clp(r.vencido)}</span>`) : ""}
          ${r.retencion ? fila("De eso, retenciones del mandante", clp(r.retencion)) : ""}
          ${fila(`Caja del proyecto <span class="muted">(cobrado − gastado ${clp(rc.gastadoCLP)})</span>`, `<span class="${r.caja < 0 ? "neg" : "pos"}">${r.caja < 0 ? "− " : ""}${clp(Math.abs(r.caja))}</span>`, "tot")}
        </div>
        <p class="note">Montos en pesos, como se emiten las facturas. La caja muestra si el proyecto ya se financia con lo cobrado.</p>
      </section>
      <section class="card">
        <div class="card-head"><h2 class="section-title">Estados de pago de la oferta</h2></div>
        <ul class="por-cat">${eps.map((x) => `<li><span>${esc(nombreEP(x))}</span><b>${esc(fmtNum(x.porcentaje, 2))} % · ${m(x.netoCentro, x.moneda)}</b></li>`).join("")}</ul>
        <p class="note">${eps.length === 1 && !eps[0].numeroEP ? "La oferta no tiene estados de pago: se factura el proyecto completo." : "Salen de la columna Pago % de la oferta ganada, sobre el monto adjudicado."}</p>
      </section>
    </div>
    <section class="card mt">
      <div class="card-head"><h2 class="section-title">Facturas</h2></div>
      ${tablaFacturas(propias, { conCentro: false }) || '<p class="empty">Aún no hay facturas de este centro. Usa “Preparar facturas” para crearlas desde los estados de pago.</p>'}
    </section>`;
}
async function preparar(ccId, btn) {
  const cc = centroDe(ccId); if (!cc) return;
  if (state.facturas.some((f) => f.centroId === cc.id)) { toast("Este centro ya tiene facturas."); return; }
  if (btn) btn.disabled = true;
  try {
    const nuevas = facturasDesdeEstadosPago(cc, cotDe(cc)).map((f) => ({ ...f, plazoDias: cfg.plazoPagoDias, ivaPct: cfg.iva, creadoPor: state.me.email }));
    for (const f of nuevas) state.facturas.push(await state.fin.guardarFactura(validarFactura(f, state.facturas, state.hoy), state.pagos, state.hoy));
    render(); toast(`${nuevas.length} factura${nuevas.length === 1 ? "" : "s"} por emitir en ${cc.codigo}.`);
  } catch (e) { if (btn) btn.disabled = false; banner("No se pudieron preparar las facturas: " + e.message, true); }
}

// ---------- asignar centros a facturas del histórico ----------
// Las del histórico sin centro: se buscan por OC, cliente o detalle, se marcan y se asignan a un centro de una vez.
// La app sugiere el centro por la OC del centro o por el número de la cotización ganada.
const asig = { q: "", marcadas: new Set() };
const sugDe = (f) => sugerirCentro({ oc: f.oc, cotizacion: f.cotizacion, detalle: f.detalle || f.estadoPago, tipoServicio: f.tipoServicio, clienteId: f.clienteId, cliente: f.cliente }, state.centros, state.cots);
function abrirAsignar() { asig.q = ""; asig.marcadas = new Set(); renderAsignar(); $("dlgAsignar").showModal(); }
function renderAsignar() {
  const q = asig.q.trim().toLowerCase();
  const sin = state.facturas.filter((f) => esHistorica(f) && !f.centroId && !f.anulada)
    .filter((f) => !q || [f.folio, f.oc, f.cliente, f.estadoPago, f.detalle, f.cotizacion].some((x) => String(x || "").toLowerCase().includes(q)))
    .sort((a, b) => String(b.fechaEmision).localeCompare(String(a.fechaEmision)));
  const conSug = sin.map((f) => [f, sugDe(f)]);
  const nSug = conSug.filter(([, s]) => s).length;
  const optsCC = state.centros.map((x) => [x.id, `${x.codigo} · ${x.nombre || ""} · ${x.clienteNombre || ""}`]);
  $("asignarBody").innerHTML = `
    <p class="note">Facturas del histórico sin centro de costo. Busca por OC, cliente o detalle, marca las del mismo proyecto y asígnales un centro. Al asignarlas cuentan en la facturación y la caja de ese centro.</p>
    <div class="filters">
      <label class="search">${ic("search")}<input id="asigQ" type="search" placeholder="OC, cliente, detalle o folio" value="${esc(asig.q)}" aria-label="Buscar"></label>
      <button type="button" class="btn" id="asigSug"${nSug ? "" : " disabled"}>Aplicar ${nSug} sugerencia${nSug === 1 ? "" : "s"}</button>
    </div>
    <div class="g3 mt">
      <label class="span2">Centro de costo<select id="asigCC">${opciones(optsCC, "", "Elige el centro")}</select></label>
      <label>&nbsp;<button type="button" class="btn primary" id="asigOk">Asignar a ${asig.marcadas.size} marcada${asig.marcadas.size === 1 ? "" : "s"}</button></label>
    </div>
    ${sin.length ? `<div class="table-wrap mt"><table class="grid cots asignar"><thead><tr><th><input type="checkbox" id="asigTodas" aria-label="Marcar todas"${sin.length && sin.every((f) => asig.marcadas.has(f.id)) ? " checked" : ""}></th><th>Factura</th><th>Cliente y detalle</th><th class="num">Total</th><th>Sugerido</th></tr></thead><tbody>
      ${conSug.map(([f, sg]) => `<tr><td><input type="checkbox" data-asig="${esc(f.id)}"${asig.marcadas.has(f.id) ? " checked" : ""} aria-label="Marcar factura ${esc(f.folio)}"></td>
        <td data-label="Factura"><b>N° ${esc(f.folio)}</b><span class="sub">${esc(fechaNum(f.fechaEmision))}${f.oc ? ` · OC ${esc(f.oc)}` : ""}</span></td>
        <td data-label="Cliente"><b>${esc(f.cliente)}</b><span class="sub">${esc(f.estadoPago)}</span></td>
        <td class="num" data-label="Total">${clp(f.total)}</td>
        <td data-label="Sugerido">${sg ? `${esc(sg.centro.codigo)}<span class="sub">por ${esc(sg.por)}</span>` : '<span class="muted">—</span>'}</td></tr>`).join("")}
    </tbody></table></div>` : `<p class="empty">${q ? "Nada calza con la búsqueda." : "Todas las facturas del histórico tienen centro."}</p>`}`;
}
async function asignarCentros(pares) {
  const msg = $("asignarMsg");
  let n = 0;
  for (const [f, cc] of pares) {
    try {
      const datos = { ...f, ...datosCentro(cc) };
      const g = await state.fin.guardarFactura(datos, state.pagos, state.hoy);
      state.facturas = state.facturas.map((x) => (x.id === g.id ? g : x));
      for (const p of state.pagos.filter((x) => x.facturaId === f.id)) {
        const gp = await state.fin.guardarPago({ ...p, centroId: cc.id, centro: cc.codigo });
        state.pagos = state.pagos.map((x) => (x.id === gp.id ? gp : x));
      }
      n++; msg.textContent = `Asignando… ${n} de ${pares.length}`;
    } catch (e) { msg.textContent = `Factura ${f.folio}: ${e.message}`; break; }
  }
  asig.marcadas = new Set();
  renderAsignar(); render();
  toast(`${n} factura${n === 1 ? "" : "s"} asignada${n === 1 ? "" : "s"} a su centro de costo.`);
}

// ---------- acciones avanzadas ----------
// Filtros combinados y acciones en bloque (pedido de Ignacio, 2026-12-12): registrar el pago del saldo de muchas
// facturas a la vez (con vista previa, confirmación y lote para deshacer), marcar o quitar «por revisar» y exportar.
const av = { f: { ...FILTROS_AV_VACIOS }, excluidas: new Set(), accion: "pago", ocupado: false };
const ACCIONES_AV = [["pago", "Registrar pago"], ["revisar", "Marcar por revisar"], ["norevisar", "Quitar por revisar"], ["exportar", "Exportar a Excel"]];
const avFilas = () => filtrarAvanzado(state.facturas, state.pagos, { ...av.f, saldoMin: av.f.saldoMin === "" ? "" : num(av.f.saldoMin), saldoMax: av.f.saldoMax === "" ? "" : num(av.f.saldoMax) }, state.hoy);
const avSeleccion = () => avFilas().filter(({ f }) => !av.excluidas.has(f.id));
const plural = (k, s, p = s + "s") => `${fmtNum(k)} ${k === 1 ? s : p}`;
function abrirAvanzadas() {
  av.excluidas = new Set(); $("avMsg").textContent = "";
  // Parte de lo que ya está filtrado en la pestaña.
  if (["pendientes", "vencidas", "revisar", "retenciones", "pagadas", ""].includes(state.filtro.estado)) av.f.estado = state.filtro.estado;
  av.f.centro = state.filtro.centro || "";
  renderAvFiltros(); renderAvLista(); renderAvAccion(); renderAvLotes();
  $("dlgAvanzadas").showModal();
}
function renderAvFiltros() {
  const f = av.f;
  const clientes = [...new Set(state.facturas.map((x) => String(x.cliente || "").trim()).filter(Boolean))].sort((a, b) => a.localeCompare(b, "es"));
  const centros = state.centros.map((c) => [c.id, `${c.codigo} · ${c.nombre || ""}`]);
  if (state.facturas.some((x) => !x.centroId)) centros.push(["__sin", "Sin centro (histórico)"]);
  const estados = [["pendientes", "Por cobrar"], ["vencidas", "Vencidas"], ["revisar", "Por revisar"], ["retenciones", "Con retención por cobrar"], ["pagadas", "Pagadas"], ["", "Todas"]];
  $("avFiltros").innerHTML = `
    <div class="av-grid">
      <label>Estado<select data-av="estado">${opciones(estados, f.estado)}</select></label>
      <label>Vencida hace más de (días)<input data-av="vencidaMasDe" type="number" min="0" step="1" inputmode="numeric" value="${esc(f.vencidaMasDe)}" placeholder="Cualquiera"></label>
      <div class="av-chips" role="group" aria-label="Atajos de antigüedad">${[30, 90, 180, 365].map((d) => `<button type="button" class="chip${String(f.vencidaMasDe) === String(d) ? " on" : ""}" data-av-dias="${d}">${d === 365 ? "+1 año" : `+${d} días`}</button>`).join("")}
        ${f.vencidaMasDe !== "" ? '<button type="button" class="chip" data-av-dias="">Cualquiera</button>' : ""}</div>
      <label>Emitida desde<input data-av="emisionDesde" type="date" value="${esc(f.emisionDesde)}"></label>
      <label>Emitida hasta<input data-av="emisionHasta" type="date" value="${esc(f.emisionHasta)}"></label>
      <label>Cliente<select data-av="cliente">${opciones(clientes, f.cliente, "Todos los clientes")}</select></label>
      <label>Centro de costo<select data-av="centro">${opciones(centros, f.centro, "Todos los centros")}</select></label>
      <label>Origen<select data-av="origen">${opciones([["Histórico", "Histórico (Excel)"], ["App", "Creadas en la plataforma"]], f.origen, "Todas")}</select></label>
      <label>Saldo desde ($)<input data-av="saldoMin" inputmode="decimal" value="${esc(f.saldoMin)}" placeholder="0"></label>
      <label>Saldo hasta ($)<input data-av="saldoMax" inputmode="decimal" value="${esc(f.saldoMax)}" placeholder="Sin tope"></label>
      <div class="av-chips"><button type="button" class="btn sm ghost" data-av-limpiar>Limpiar filtros</button></div>
    </div>`;
}
function renderAvLista() {
  const filas = avFilas(), sel = filas.filter(({ f }) => !av.excluidas.has(f.id)), t = totalesSeleccion(sel);
  $("avLista").innerHTML = !filas.length ? '<p class="empty">Ninguna factura calza con esos filtros.</p>' : `
    <div class="av-tot" role="status"><b>${plural(t.n, "factura")} seleccionada${t.n === 1 ? "" : "s"}</b> de ${fmtNum(filas.length)} · saldo ${clp(t.saldo)}${t.retencion ? ` · retención por cobrar ${clp(t.retencion)}` : ""}</div>
    <div class="table-wrap"><table class="grid cots av-tabla"><thead><tr><th><input type="checkbox" id="avTodas" aria-label="Marcar todas"${sel.length === filas.length ? " checked" : ""}></th>
      <th>Factura</th><th>Cliente</th><th>Emisión</th><th>Vence</th><th class="num">Saldo</th><th>Estado</th></tr></thead><tbody>
      ${filas.map(({ f, e }) => `<tr><td><input type="checkbox" data-av-fac="${esc(f.id)}"${av.excluidas.has(f.id) ? "" : " checked"} aria-label="Incluir factura ${esc(f.folio)}"></td>
        <td data-label="Factura"><b>N° ${esc(f.folio)}</b>${esHistorica(f) ? ' <span class="ftag">Histórico</span>' : ""}${f.porRevisar && e.saldo ? ' <span class="ftag revisar">Por revisar</span>' : ""}<span class="sub">${esc(centroTxt(f))}</span></td>
        <td data-label="Cliente">${esc(f.cliente || centroDe(f.centroId)?.clienteNombre || "")}</td>
        <td data-label="Emisión">${esc(fechaNum(f.fechaEmision))}</td><td data-label="Vence">${esc(fechaNum(e.vence))}</td>
        <td class="num" data-label="Saldo">${clp(e.saldo)}${e.retencion ? `<span class="sub">+ ${clp(e.retencion)} ret.</span>` : ""}</td>
        <td data-label="Estado">${pillCorto(e)}</td></tr>`).join("")}
    </tbody></table></div>`;
  const b = $("avAplicar"); if (b) actualizarBotonAv();
}
function renderAvAccion() {
  const seg = ACCIONES_AV.map(([v, t]) => `<button type="button" role="radio" data-av-accion="${v}" aria-checked="${av.accion === v}">${t}</button>`).join("");
  const form = av.accion === "pago" ? `
    <div class="g3">
      <label>Fecha del pago<input type="date" name="fecha" value="${esc(state.hoy)}" max="${esc(state.hoy)}" required></label>
      <label>Medio<select name="medio">${opciones(cfg.medios, cfg.medios[0])}</select></label>
      <label>Referencia o N° de operación<input name="referencia" placeholder="Opcional"></label>
    </div>
    <label>Nota del lote<input name="nota" placeholder="Ej.: conciliado con cartola de octubre 2024"></label>
    <label class="check"><input type="checkbox" name="conRetencion"> Incluir también la retención del mandante (cuando ya la devolvió)</label>
    <label class="check"><input type="checkbox" name="verificado"> Verifiqué estos abonos en la cartola del banco o en el SII</label>
    <p class="note">Se registra un pago por el saldo completo de cada factura seleccionada, todos con el mismo número de lote. Si te equivocas, abajo puedes deshacer el lote completo.</p>`
    : av.accion === "exportar" ? '<p class="note">Descarga en Excel sólo las facturas seleccionadas.</p>'
    : `<p class="note">${av.accion === "revisar" ? "Las facturas «por revisar» no salen en el correo diario de avisos mientras buscas el pago." : "Vuelven a avisarse por correo si están vencidas."}</p>`;
  $("avAccion").innerHTML = `<div class="seg" role="radiogroup" aria-label="Acción" id="avSeg">${seg}</div><div class="av-form">${form}</div>`;
  actualizarBotonAv();
}
function actualizarBotonAv() {
  const sel = avSeleccion(), t = totalesSeleccion(sel), b = $("avAplicar");
  const conRet = !!$("avAccion").querySelector("[name=conRetencion]")?.checked;
  b.textContent = av.accion === "pago" ? `Registrar pago de ${plural(t.n, "factura")} · ${fmtCLP(t.saldo + (conRet ? t.retencion : 0))}`
    : av.accion === "exportar" ? `Exportar ${plural(t.n, "factura")}` : `${av.accion === "revisar" ? "Marcar" : "Quitar marca a"} ${plural(t.n, "factura")}`;
  b.disabled = !t.n || av.ocupado;
}
function renderAvLotes() {
  const lotes = lotesDePagos(state.pagos);
  $("avLotes").innerHTML = !lotes.length ? "" : `<h3 class="sub-title">Pagos registrados en lote</h3>
    <ul class="av-lotes">${lotes.map((l) => `<li><span><b>${plural(l.n, "factura")} · ${clp(l.total)}</b>
      <span class="sub">Pago del ${esc(fechaNum(l.fecha))} · ${esc(l.medio || "")}${l.referencia ? ` ${esc(l.referencia)}` : ""}${l.nota ? ` · ${esc(l.nota)}` : ""} · registró ${esc(l.confirmadoNombre)} el ${esc(fechaNum(l.fechaConfirmacion))}</span>
      <span class="sub">Folios ${esc(l.folios.slice(0, 15).join(", "))}${l.folios.length > 15 ? "…" : ""}</span></span>
      <button type="button" class="btn sm danger" data-av-deshacer="${esc(l.lote)}">${ic("undo")} Deshacer lote</button></li>`).join("")}</ul>`;
}
async function aplicarAvanzada() {
  const msg = $("avMsg"), sel = avSeleccion();
  msg.className = "note"; msg.textContent = "";
  if (!sel.length) return;
  if (av.accion === "exportar") { await exportar(sel.map(({ f }) => f), "Facturas_seleccion"); return; }
  if (av.accion === "revisar" || av.accion === "norevisar") {
    const val = av.accion === "revisar";
    const cambian = sel.filter(({ f }) => !!f.porRevisar !== val);
    if (!cambian.length) { msg.textContent = `Todas ya ${val ? "están" : "están sin marca de"} «por revisar».`; return; }
    if (!confirm(`¿${val ? "Marcar" : "Quitar la marca a"} ${plural(cambian.length, "factura")} ${val ? "como «por revisar»" : "«por revisar»"}?`)) return;
    await enBloque(cambian, async ({ f }) => actualizarColumnasFactura({ ...f, porRevisar: val }), val ? "marcada" : "actualizada");
    return;
  }
  // Pago en lote
  const form = $("avAccion");
  const val = (n) => form.querySelector(`[name=${n}]`);
  let plan;
  try {
    plan = pagosEnLote(sel, { fecha: val("fecha").value, medio: val("medio").value, referencia: val("referencia").value, nota: val("nota").value,
      verificado: val("verificado").checked, conRetencion: val("conRetencion").checked, lote: `L${Date.now().toString(36).toUpperCase()}`,
      confirmadoPor: state.me.email, confirmadoNombre: state.me.name, fechaConfirmacion: new Date().toISOString() }, state.pagos, state.hoy);
  } catch (e) { msg.className = "note err"; msg.textContent = e.message; return; }
  if (!plan.pagos.length) { msg.className = "note err"; msg.textContent = plan.omitidas[0]?.motivo || "No hay pagos que registrar."; return; }
  const total = plan.pagos.reduce((s, p) => s + p.monto, 0);
  const omit = plan.omitidas.length ? `\n\nSe omiten ${plural(plan.omitidas.length, "factura")}: ${plan.omitidas.slice(0, 5).map((o) => `N° ${o.f.folio} (${o.motivo})`).join("; ")}${plan.omitidas.length > 5 ? "…" : ""}` : "";
  const resp = prompt(`Vas a registrar ${plural(plan.pagos.length, "pago")} por un total de ${fmtCLP(total)}, con fecha ${fechaNum(plan.pagos[0].fecha)}.${omit}\n\nPara confirmar, escribe la cantidad de facturas (${plan.pagos.length}).`);
  if (resp === null) return;
  if (String(resp).trim() !== String(plan.pagos.length)) { msg.className = "note err"; msg.textContent = "La cantidad no coincide; no se registró nada."; return; }
  const porId = new Map(sel.map((x) => [x.f.id, x]));
  await enBloque(plan.pagos.map((p) => ({ f: porId.get(p.facturaId).f, p })), async ({ f, p }) => {
    const g = await state.fin.guardarPago(p); state.pagos.push(g);
    await actualizarColumnasFactura(f).catch((e) => console.warn("No se actualizó el saldo de la factura", e));
  }, "pagada", `Lote de ${fmtCLP(total)} registrado.`);
}
// Aplica fn a cada elemento en orden; si una falla, se detiene y dice cuántas quedaron hechas.
async function enBloque(lista, fn, participio, fin = "") {
  const msg = $("avMsg"); av.ocupado = true; actualizarBotonAv();
  let n = 0;
  try {
    for (const x of lista) { await fn(x); n++; msg.className = "note"; msg.textContent = `Procesando… ${n} de ${lista.length}`; }
    msg.textContent = ""; toast(`${plural(n, "factura")} ${participio}${n === 1 ? "" : "s"}. ${fin}`.trim());
  } catch (e) { msg.className = "note err"; msg.textContent = `Se detuvo en la factura N° ${lista[n]?.f?.folio}: ${e.message}. Quedaron ${n} de ${lista.length} hechas.`; }
  finally { av.ocupado = false; av.excluidas = new Set(); renderAvLista(); renderAvAccion(); renderAvLotes(); render(); }
}
async function deshacerLote(lote) {
  const l = lotesDePagos(state.pagos).find((x) => x.lote === lote); if (!l) return;
  if (!confirm(`¿Deshacer el lote del ${fechaNum(l.fecha)}? Se quitan ${plural(l.n, "pago")} por ${fmtCLP(l.total)} y esas facturas vuelven a tener saldo.`)) return;
  const msg = $("avMsg"); av.ocupado = true; actualizarBotonAv();
  let n = 0;
  try {
    for (const id of l.ids) {
      const p = state.pagos.find((x) => x.id === id); if (!p) continue;
      await state.fin.quitarPago(id); state.pagos = state.pagos.filter((x) => x.id !== id); n++;
      const f = state.facturas.find((x) => x.id === p.facturaId);
      if (f) await actualizarColumnasFactura(f).catch((e) => console.warn(e));
      msg.className = "note"; msg.textContent = `Deshaciendo… ${n} de ${l.n}`;
    }
    msg.textContent = ""; toast(`Lote deshecho: ${plural(n, "pago")} quitado${n === 1 ? "" : "s"}.`);
  } catch (e) { msg.className = "note err"; msg.textContent = `Se quitaron ${n} de ${l.n} pagos: ${e.message}. Vuelve a intentar para quitar el resto.`; }
  finally { av.ocupado = false; renderAvLista(); renderAvAccion(); renderAvLotes(); render(); }
}
function wireAvanzadas() {
  const fl = $("avFiltros");
  const leer = (t) => { if (!t.dataset.av) return false; av.f[t.dataset.av] = t.value; av.excluidas = new Set(); renderAvLista(); return true; };
  fl.addEventListener("change", (e) => { if (leer(e.target) && e.target.dataset.av === "vencidaMasDe") renderAvFiltros(); });
  fl.addEventListener("input", (e) => { if (e.target.tagName === "INPUT" && e.target.type !== "date") leer(e.target); });
  fl.addEventListener("click", (e) => {
    const c = e.target.closest("[data-av-dias]");
    if (c) { av.f.vencidaMasDe = c.dataset.avDias; if (c.dataset.avDias && !["", "pendientes", "vencidas", "revisar"].includes(av.f.estado)) av.f.estado = "pendientes"; av.excluidas = new Set(); renderAvFiltros(); renderAvLista(); }
    if (e.target.closest("[data-av-limpiar]")) { av.f = { ...FILTROS_AV_VACIOS }; av.excluidas = new Set(); renderAvFiltros(); renderAvLista(); }
  });
  $("avLista").addEventListener("change", (e) => {
    const t = e.target;
    if (t.dataset.avFac) { t.checked ? av.excluidas.delete(t.dataset.avFac) : av.excluidas.add(t.dataset.avFac); renderAvLista(); }
    if (t.id === "avTodas") { av.excluidas = t.checked ? new Set() : new Set(avFilas().map(({ f }) => f.id)); renderAvLista(); }
  });
  $("avAccion").addEventListener("click", (e) => { const b = e.target.closest("[data-av-accion]"); if (b) { av.accion = b.dataset.avAccion; renderAvAccion(); } });
  $("avAccion").addEventListener("change", (e) => { if (e.target.name === "conRetencion") actualizarBotonAv(); });
  $("avAplicar").addEventListener("click", () => { if (!av.ocupado) aplicarAvanzada(); });
  $("avLotes").addEventListener("click", (e) => { const b = e.target.closest("[data-av-deshacer]"); if (b && !av.ocupado) deshacerLote(b.dataset.avDeshacer); });
}

// Carpeta de archivos de una factura del histórico sin centro: "Histórico - <cliente>".
const carpetaHistorico = (f) => ({ codigo: "Histórico", nombre: f?.cliente || "" });

// ---------- diálogo de factura ----------
let edit = null;
function abrirFactura(f = null, { emitir = false, ccId = "" } = {}) {
  const d = f ? { ...f } : { centroId: ccId, estadoPago: "", porcentaje: "", netoCentro: "", plazoDias: cfg.plazoPagoDias, ivaPct: cfg.iva };
  edit = { f, d };
  const cc = centroDe(d.centroId);
  const e = f ? est(f) : null;
  const centros = state.centros.map((c) => [c.id, `${c.codigo} · ${c.nombre || ""}`]);
  const emision = d.fechaEmision || (emitir ? state.hoy : "");
  $("dlgFacturaT").textContent = f ? (f.folio ? `Factura N° ${f.folio}` : `Emitir ${nombreEP(f)}`) : "Nueva factura";
  $("btnQuitarFactura").hidden = !f || !!f.folio || state.pagos.some((p) => p.facturaId === f.id);
  $("btnAnular").hidden = !f || !f.folio || !!f.anulada || e?.pagado > 0;
  $("facturaBody").innerHTML = `
    ${f?.anulada ? `<p class="banner error">Anulada${f.motivoAnulacion ? `: ${esc(f.motivoAnulacion)}` : ""}.</p>` : ""}
    ${esHistorica(f) ? `<p class="note">Cargada del Excel histórico (fila ${esc(f.filaExcel || "")}${f.fechaImportacion ? `, ${esc(fechaNum(f.fechaImportacion.slice(0, 10)))}` : ""}) · ${esc(f.cliente)}${f.oc ? ` · OC ${esc(f.oc)}` : ""}${f.cotizacion ? ` · cotización ${esc(f.cotizacion)}` : ""}${f.tipoServicio ? ` · ${esc(f.tipoServicio)}` : ""}.
      ${f.centroId ? "" : "Puedes asignarle el centro de costo del proyecto."}</p>` : ""}
    <div class="g3">
      <label class="span2">Centro de costo<select name="centroId"${f?.centroId ? " disabled" : ""}${esHistorica(f) ? "" : " required"}>${opciones(centros, d.centroId, esHistorica(f) ? "Sin centro (histórico)" : "Elige el centro")}</select></label>
      <label>Plazo de pago (días)<input name="plazoDias" inputmode="numeric" value="${esc(d.plazoDias ?? cfg.plazoPagoDias)}"></label>
      <label class="span2">Estado de pago<input name="estadoPago" value="${esc(d.estadoPago)}" placeholder="Anticipo, EP 2, Proyecto completo…" required></label>
      <label>% de lo adjudicado<input name="porcentaje" inputmode="decimal" value="${esc(d.porcentaje === "" ? "" : fmtNum(d.porcentaje, 2))}"></label>
    </div>
    <p class="note" id="notaCentro"></p>
    <h3 class="sub-title">Factura emitida</h3>
    <p class="note">Déjalo vacío mientras no se emita: queda “Por emitir”.</p>
    <div class="g3">
      <label>Folio (N° SII)<input name="folio" inputmode="numeric" value="${esc(d.folio || "")}" placeholder="1234"></label>
      <label>Fecha de emisión<input type="date" name="fechaEmision" value="${esc(emision)}" max="${esc(state.hoy)}"></label>
      <label>Vence<input name="vence" readonly tabindex="-1" value=""></label>
      <label>Neto en pesos<input name="neto" inputmode="decimal" value="${esc(d.neto ? fmtNum(d.neto) : "")}" placeholder="0"></label>
      <label>IVA %<input name="ivaPct" inputmode="decimal" value="${esc(d.ivaPct ?? cfg.iva)}"></label>
      <label>Total<input name="total" readonly tabindex="-1" value=""></label>
      <label>Retención del mandante (% del neto)<input name="retencionPct" inputmode="decimal" value="${esc(d.retencionPct ? fmtNum(d.retencionPct, 2) : "")}" placeholder="0"></label>
      <label class="span2">Retención<input name="retencionTxt" readonly tabindex="-1" value=""></label>
    </div>
    <p class="note">La retención es el % que el mandante retiene según sus condiciones: no vence con la factura y queda por cobrar aparte hasta que se registre su devolución como pago.</p>
    <p class="equiv" id="equivF" aria-live="polite"></p>
    <label>PDF de la factura (opcional)<input type="file" name="pdf" accept=".pdf,image/*,.xml"></label>
    ${d.pdf?.url ? `<p class="note">Actual: <a href="${esc(d.pdf.url)}" target="_blank" rel="noopener">${esc(d.pdf.nombre || "ver")}</a>. Si eliges otro, se reemplaza.</p>` : ""}
    <div class="g3">
      <label>OC del cliente<input name="oc" value="${esc(d.oc || "")}" placeholder="OCE-000001"></label>
      <label class="span2">Nota<input name="nota" value="${esc(d.nota || "")}" placeholder="HES, observaciones…"></label>
    </div>
    ${esHistorica(f) ? `<label class="check"><input type="checkbox" name="porRevisar"${f.porRevisar ? " checked" : ""}> Por revisar: hay que buscar el pago (mientras tanto no se avisa por correo)</label>` : ""}
    <p class="note err" id="facturaMsg" role="status"></p>`;
  const form = $("formFactura");
  if (d.neto) form.elements.neto.dataset.manual = "1";
  const calc = async (traerValor = false) => {
    const c = centroDe(form.elements.centroId.value);
    const pct = num(form.elements.porcentaje.value);
    $("notaCentro").textContent = c ? `${c.clienteNombre || ""} · adjudicado ${fmt(c.monto, c.moneda, ccCfg)} neto${pct ? ` · ${fmtNum(pct, 2)} % = ${fmt(c.monto * pct / 100, c.moneda, ccCfg)}` : ""}` : "";
    const fe = form.elements.fechaEmision.value;
    form.elements.vence.value = fe ? fechaNum(vencimientoFactura(fe, num(form.elements.plazoDias.value))) : "";
    // Neto en pesos: lo que corresponde al % en la moneda del centro, al valor del día de emisión (se puede corregir).
    if (traerValor && c && fe && pct && !form.elements.neto.dataset.manual) {
      let valor = 1;
      if (c.moneda !== "CLP") { const v = await state.tc.valor(c.moneda, fe).catch(() => null); valor = v?.valor || 0; edit.valor = v; }
      if (valor) form.elements.neto.value = fmtNum(Math.round(c.monto * pct / 100 * valor));
      $("equivF").textContent = c.moneda === "CLP" ? "" : valor ? `${fmt(c.monto * pct / 100, c.moneda, ccCfg)} × $ ${fmtNum(valor, 2)} (${c.moneda} del ${fechaNum(edit.valor?.fecha || fe)}). Corrígelo si la factura dice otra cosa.` : `No pude leer el valor ${c.moneda} del día: escribe el neto en pesos.`;
    }
    const mt = montosFactura(num(form.elements.neto.value), num(form.elements.ivaPct.value));
    form.elements.total.value = mt.neto ? `$ ${fmtNum(mt.total)} (IVA $ ${fmtNum(mt.iva)})` : "";
    const ret = Math.round(mt.neto * num(form.elements.retencionPct.value) / 100);
    form.elements.retencionTxt.value = ret ? `$ ${fmtNum(ret)} · el cliente paga $ ${fmtNum(mt.total - ret)} al vencimiento` : "";
  };
  form.oninput = (ev) => { if (ev.target.name === "neto") ev.target.dataset.manual = "1"; calc(); };
  form.onchange = (ev) => { if (["fechaEmision", "centroId", "porcentaje"].includes(ev.target.name)) calc(true); };
  form.onsubmit = (ev) => { ev.preventDefault(); guardarFactura(); };
  calc(true);
  $("dlgFactura").showModal();
  (emitir ? form.elements.folio : form.elements.estadoPago).focus();
}
async function guardarFactura() {
  const form = $("formFactura"), msg = $("facturaMsg"), btn = form.querySelector("[type=submit]");
  const { f } = edit;
  msg.textContent = "";
  try {
    const cc = centroDe(f?.centroId || form.elements.centroId.value);
    if (!cc && !esHistorica(f)) throw new Error("Elige el centro de costo.");
    const pct = num(form.elements.porcentaje.value), folio = form.elements.folio.value.trim(), fe = form.elements.fechaEmision.value;
    const emitida = !!(folio || fe);
    let mt = montosFactura(num(form.elements.neto.value), num(form.elements.ivaPct.value));
    // El total del histórico viene del Excel: si no cambiaron el neto ni el IVA, se conserva tal cual (sin diferencias de redondeo).
    if (esHistorica(f) && mt.neto === f.neto && num(form.elements.ivaPct.value) === Number(f.ivaPct)) mt = { neto: f.neto, iva: f.iva, total: f.total };
    // Una factura del histórico sin centro conserva su cliente; al asignarle un centro toma sus datos.
    const deCentro = cc ? { centroId: cc.id, centro: cc.codigo, centroNombre: cc.nombre || "", cliente: (esHistorica(f) && f.cliente) || cc.clienteNombre || "", moneda: esHistorica(f) ? "CLP" : cc.moneda, jefe: cc.jefe || "" }
      : { centroId: "", centro: "", centroNombre: "", cliente: f.cliente, moneda: "CLP", jefe: "" };
    let datos = { ...(f || {}), ...deCentro,
      estadoPago: form.elements.estadoPago.value, porcentaje: pct, netoCentro: esHistorica(f) ? f.netoCentro : f?.netoCentro && pct === f.porcentaje ? f.netoCentro : (Number(cc.monto) || 0) * pct / 100,
      plazoDias: num(form.elements.plazoDias.value), ivaPct: num(form.elements.ivaPct.value), nota: form.elements.nota.value.trim(),
      folio: emitida ? folio : "", fechaEmision: emitida ? fe : "", fechaVencimiento: emitida ? vencimientoFactura(fe, num(form.elements.plazoDias.value)) : "",
      ...(emitida ? mt : { neto: 0, iva: 0, total: 0 }), oc: form.elements.oc.value.trim() };
    const retPct = num(form.elements.retencionPct.value);
    datos.retencionPct = retPct || 0;
    datos.retencion = emitida && retPct ? Math.round(mt.neto * retPct / 100) : 0;
    // En el histórico se guarda la retención tal como venía del Excel (total − monto con retención), salvo que cambien el %.
    if (esHistorica(f) && f.retencion && retPct === f.retencionPct && mt.total === f.total) datos.retencion = f.retencion;
    if (form.elements.porRevisar) datos.porRevisar = form.elements.porRevisar.checked;
    if (!f) datos.numeroEP = 0;
    if (emitida && edit.valor) datos.valorMoneda = edit.valor.valor;
    if (emitida && !f?.folio) Object.assign(datos, { emitidaPor: state.me.email, emitidaNombre: state.me.name });
    datos = validarFactura(datos, state.facturas, state.hoy);
    btn.disabled = true;
    const archivo = form.elements.pdf.files[0];
    if (archivo) {
      msg.className = "note"; msg.textContent = "Subiendo el PDF…";
      const sub = await state.cc.subirArchivo(rutaArchivoFin(cc || carpetaHistorico(f), cfg.carpetaFacturas, `${folio ? `Factura ${folio} ` : ""}${archivo.name}`, ccCfg.centrosCosto.carpetaSitio), archivo);
      datos.pdf = { nombre: archivo.name, url: sub.webUrl };
    }
    msg.className = "note"; msg.textContent = "Guardando…";
    const g = await state.fin.guardarFactura(datos, state.pagos, state.hoy);
    state.facturas = state.facturas.filter((x) => x.id !== g.id).concat(g);
    $("dlgFactura").close(); render();
    toast(emitida && !f?.folio ? `Factura N° ${folio} emitida.` : "Factura guardada.");
  } catch (e) { msg.className = "note err"; msg.textContent = e.message; }
  finally { btn.disabled = false; }
}
async function quitarFactura() {
  const { f } = edit;
  if (!f || !confirm(`¿Eliminar “${nombreEP(f)}” de ${f.centro}? Sólo se eliminan facturas sin emitir.`)) return;
  try { await state.fin.quitarFactura(f.id); state.facturas = state.facturas.filter((x) => x.id !== f.id); $("dlgFactura").close(); render(); toast("Eliminada."); }
  catch (e) { $("facturaMsg").textContent = e.message; }
}
async function anular() {
  const { f } = edit;
  const motivo = prompt(`¿Por qué se anula la factura N° ${f.folio}? (por ejemplo: nota de crédito N° …)`);
  if (motivo === null) return;
  try {
    const g = await state.fin.guardarFactura({ ...f, anulada: true, motivoAnulacion: motivo.trim(), anuladaPor: state.me.email, fechaAnulacion: state.hoy }, state.pagos, state.hoy);
    state.facturas = state.facturas.map((x) => (x.id === g.id ? g : x)); $("dlgFactura").close(); render(); toast(`Factura N° ${f.folio} anulada.`);
  } catch (e) { $("facturaMsg").textContent = e.message; }
}

// ---------- diálogo de pago ----------
let pagoEdit = null;
function abrirPago(f) {
  pagoEdit = { f };
  const e = est(f), cc = centroDe(f.centroId);
  const propios = state.pagos.filter((p) => p.facturaId === f.id).sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
  $("dlgPagoT").textContent = `Factura N° ${f.folio} · ${centroTxt(f)}`;
  const falta = e.saldo + e.retencion, puedePagar = falta > 0;
  $("formPago").querySelector("[type=submit]").hidden = !puedePagar;
  $("pagoBody").innerHTML = `
    <div class="wf">
      <div class="row"><span>${esc(nombreEP(f))} · ${esc(f.cliente || cc?.clienteNombre || "")}</span><span>${pill(e)}</span></div>
      <div class="row"><span>Total de la factura <span class="muted">(vence ${esc(fechaNum(e.vence))})</span></span><span>${clp(f.total)}</span></div>
      <div class="row"><span>Pagado</span><span>${clp(e.pagado)}</span></div>
      <div class="row tot"><span>Saldo</span><span>${clp(e.saldo)}</span></div>
      ${e.retencion ? `<div class="row"><span>Retención del mandante por cobrar <span class="muted">(no vence con la factura)</span></span><span>${clp(e.retencion)}</span></div>` : ""}
    </div>
    ${propios.length ? `<table class="items"><thead><tr><th>Fecha</th><th>Medio y referencia</th><th class="num">Monto</th><th><span class="sr">Quitar</span></th></tr></thead><tbody>
      ${propios.map((p) => `<tr><td>${esc(fechaNum(p.fecha))}</td><td>${esc(p.medio)}${p.referencia ? ` · ${esc(p.referencia)}` : ""}${p.comprobante?.url ? ` · <a href="${esc(p.comprobante.url)}" target="_blank" rel="noopener">comprobante</a>` : ""}
        <span class="muted cant">Confirmó ${esc(p.confirmadoNombre || p.confirmadoPor || "")}</span></td><td class="num">${clp(p.monto)}</td>
        <td><button type="button" class="icon-btn" data-quitar-pago="${esc(p.id)}" aria-label="Quitar pago" title="Quitar">${ic("trash")}</button></td></tr>`).join("")}</tbody></table>` : ""}
    ${puedePagar ? `<h3 class="sub-title">Nuevo pago</h3>
    <div class="g3">
      <label>Fecha del abono<input type="date" name="fecha" value="${esc(state.hoy)}" max="${esc(state.hoy)}" required></label>
      <label>Monto recibido ($)<input name="monto" inputmode="decimal" value="${esc(fmtNum(e.saldo || e.retencion))}" required></label>
      <label>Medio<select name="medio">${opciones(cfg.medios, cfg.medios[0])}</select></label>
      <label class="span2">Referencia o N° de operación<input name="referencia" placeholder="004512338"></label>
      <label>Comprobante (opcional)<input type="file" name="comprobante" accept=".pdf,image/*"></label>
    </div>
    <label>Nota<input name="nota" placeholder="Opcional"></label>
    <label class="check"><input type="checkbox" name="verificado"> Verifiqué el abono en la cartola del banco</label>
    <p class="note">Queda registrado quién confirmó el pago y cuándo.</p>` : '<p class="note">La factura no tiene saldo pendiente.</p>'}
    <p class="note err" id="pagoMsg" role="status"></p>`;
  $("formPago").onsubmit = (ev) => { ev.preventDefault(); guardarPago(); };
  $("dlgPago").showModal();
}
async function actualizarColumnasFactura(f) {
  const g = await state.fin.guardarFactura(f, state.pagos, state.hoy);
  state.facturas = state.facturas.map((x) => (x.id === g.id ? g : x));
}
async function guardarPago() {
  const form = $("formPago"), msg = $("pagoMsg"), btn = form.querySelector("[type=submit]"), { f } = pagoEdit;
  msg.textContent = "";
  try {
    let p = { facturaId: f.id, folio: f.folio, centroId: f.centroId || "", centro: f.centro || "", fecha: form.elements.fecha.value, monto: num(form.elements.monto.value),
      medio: form.elements.medio.value, referencia: form.elements.referencia.value, nota: form.elements.nota.value.trim(), verificado: form.elements.verificado.checked,
      confirmadoPor: state.me.email, confirmadoNombre: state.me.name, fechaConfirmacion: new Date().toISOString() };
    p = validarPago(p, f, state.pagos, state.hoy);
    btn.disabled = true;
    const archivo = form.elements.comprobante.files[0];
    if (archivo) {
      msg.className = "note"; msg.textContent = "Subiendo el comprobante…";
      const cc = centroDe(f.centroId) || (f.centro ? { codigo: f.centro, nombre: f.centroNombre } : carpetaHistorico(f));
      const sub = await state.cc.subirArchivo(rutaArchivoFin(cc, cfg.carpetaPagos, `${p.fecha} Factura ${f.folio} ${archivo.name}`, ccCfg.centrosCosto.carpetaSitio), archivo);
      p.comprobante = { nombre: archivo.name, url: sub.webUrl };
    }
    msg.className = "note"; msg.textContent = "Guardando…";
    const g = await state.fin.guardarPago(p);
    state.pagos.push(g);
    await actualizarColumnasFactura(f).catch((e) => console.warn("No se actualizó el saldo de la factura", e));
    $("dlgPago").close(); render();
    const e = est(f);
    toast(e.saldo ? `Pago registrado. Saldo ${fmtCLP(e.saldo)}.` : e.retencion ? `Factura N° ${f.folio} pagada; queda la retención de ${fmtCLP(e.retencion)}.` : `Factura N° ${f.folio} pagada.`);
  } catch (e) { msg.className = "note err"; msg.textContent = e.message; }
  finally { btn.disabled = false; }
}
async function quitarPago(id) {
  const p = state.pagos.find((x) => x.id === id), { f } = pagoEdit;
  if (!p || !confirm(`¿Quitar el pago de ${fmtCLP(p.monto)} del ${fechaNum(p.fecha)}? La factura vuelve a tener ese saldo.`)) return;
  try {
    await state.fin.quitarPago(id); state.pagos = state.pagos.filter((x) => x.id !== id);
    await actualizarColumnasFactura(f).catch((e) => console.warn(e));
    render(); abrirPago(state.facturas.find((x) => x.id === f.id) || f); toast("Pago quitado.");
  } catch (e) { $("pagoMsg").textContent = e.message; }
}

// ---------- importar histórico ----------
// Carga inicial desde la planilla Excel de facturas emitidas (alternativa B, Ignacio 2026-12-10). El archivo se lee
// en el navegador y no se modifica. Sin fecha de corte: se puede volver a importar a diario sin duplicar (folio único);
// agrega las facturas nuevas y los pagos anotados después en el Excel para las del histórico que aún no tienen pagos.
const imp = () => state.imp;
function preparar_() {
  const i = imp();
  if (!i.registros) return null;
  return prepararImportacion(i.registros, { hoy: state.hoy, pagos: state.pagos, centros: state.centros, cots: state.cots, centroElegido: i.centroElegido, plazoDias: i.plazo, iva: cfg.iva, clientes: state.clientes || [], asignar: i.asignar,
    existentes: state.facturas, correcciones: i.correcciones, quien: { email: state.me.email, name: state.me.name } });
}
const ACCION = { cargar: ["Se carga", "emitida"], error: ["Con error", "vencida"], existe: ["Ya está en Finanzas", "por-emitir"], pagar: ["Se agrega el pago", "pagada"] };
function vistaImportar() {
  const i = imp();
  if (i.plazo === null) i.plazo = cfg.plazoPagoDias;
  const r = preparar_();
  const cab = `
    <section class="card">
      <div class="card-head"><h2 class="section-title">Importar histórico de facturas emitidas</h2></div>
      <p class="note">Sube la planilla de facturas emitidas (.xlsx). Se lee en este navegador y <b>no se modifica</b>. Cada factura entra con origen «Histórico» y, si tiene fecha de recepción del pago, con su pago confirmado.
        El estado no se copia: se calcula con las fechas, igual que el resto de Finanzas. Las vencidas quedan «por revisar» hasta conciliarlas a mano.</p>
      <div class="g3 imp-form">
        <label>Planilla (.xlsx)<input type="file" id="impArchivo" accept=".xlsx"></label>
        <label>Plazo de pago (días)<input id="impPlazo" inputmode="numeric" value="${esc(i.plazo)}"></label>
      </div>
      <p class="note">Se carga todo lo que trae la planilla. Mientras la sigan usando, pueden volver a importarla a diario: no duplica (el folio es único), agrega las facturas nuevas y, en las del histórico que aún no tienen pagos en Finanzas, el pago que se haya anotado en el Excel. Los estados (al día, vencida) se recalculan solos cada día.${i.nombre ? ` Archivo: <b>${esc(i.nombre)}</b>.` : ""}</p>
      ${state.clientesError ? `<p class="note err">No pude leer la cartera de clientes (${esc(state.clientesError)}): las facturas quedan con la razón social del Excel.</p>` : ""}
      ${i.hecho ? `<p class="banner">${esc(i.hecho)}</p>` : ""}
    </section>`;
  if (!r) return cab;
  const c = r.conteo, q = r.cuadre;
  const fila = (t, a, b) => `<div class="row"><span>${t}<span class="sub">Excel ${a}</span></span><span>${b}<span class="sub ${a === b ? "pos" : "neg"}">${a === b ? "Cuadra" : "Distinto"}</span></span></div>`;
  const faltan = foliosFaltantes(r.filas);
  const filas = r.filas.filter((x) => i.ver === "todas" || (i.ver === "errores" ? x.accion === "error" : i.ver === "centros" ? x.centroId && x.accion === "cargar" : x.problemas.length || x.accion !== "cargar"));
  const nCentro = r.filas.filter((x) => x.centroId && x.accion === "cargar").length;
  const optsCC = state.centros.map((x) => [x.id, `${x.codigo} · ${x.nombre || ""}`]);
  const optsCli = (state.clientes || []).map((x) => [x.id, x.nombre]);
  return `${cab}
    <div class="kpis kpis-4 mt">
      <div class="kpi"><div class="kpi-n">${c.cargar}</div><div class="kpi-t">Se cargan</div><div class="kpi-s">${c.avisos} con avisos · ${nCentro} con centro de costo</div></div>
      <div class="kpi"><div class="kpi-n ${c.error ? "neg" : ""}">${c.error}</div><div class="kpi-t">Con error</div><div class="kpi-s">corrígelas abajo o quedan fuera</div></div>
      <div class="kpi"><div class="kpi-n">${c.existe}</div><div class="kpi-t">Ya están en Finanzas</div><div class="kpi-s">mismo folio</div></div>
      <div class="kpi"><div class="kpi-n">${c.pagar}</div><div class="kpi-t">Pagos nuevos</div><div class="kpi-s">de facturas ya cargadas</div></div>
    </div>
    <div class="cols cc-cols mt">
      <section class="card">
        <div class="card-head"><h2 class="section-title">Cuadre contra el Excel</h2></div>
        <div class="wf cuadre">
          ${fila("Facturas", String(q.excel.n), String(q.app.n))}
          ${fila("Facturado", clp(q.excel.facturado), clp(q.app.facturado))}
          ${fila("Pagadas", clp(q.excel.pagada), clp(q.app.pagada))}
          ${fila("Pendientes al día", clp(q.excel.pendiente), clp(q.app.pendiente))}
          ${fila("Vencidas", clp(q.excel.vencida), clp(q.app.vencida))}
        </div>
        <p class="note">Excel: lo que dice su columna de estado. Finanzas: lo que se calcula con las fechas a hoy, con todas las filas que tienen fecha y monto válidos.
          ${q.app.retencion ? `Además quedan ${clp(q.app.retencion)} en retenciones del mandante por cobrar.` : ""}
          ${faltan.length ? `Faltan ${faltan.length} folios en la secuencia (${esc(faltan.slice(0, 20).join(", "))}${faltan.length > 20 ? "…" : ""}): revísalos contra el Registro de Ventas del SII; pueden ser notas de crédito o anuladas.` : ""}</p>
      </section>
      <section class="card">
        <div class="card-head"><h2 class="section-title">Clientes</h2></div>
        <div class="table-wrap"><table class="grid imp-cli"><thead><tr><th>Razón social en el Excel</th><th>Cliente de la cartera</th></tr></thead><tbody>
          ${r.clientes.map((x) => `<tr><td data-label="Excel"><b>${esc(x.nombre)}</b><span class="muted">${x.n} factura${x.n === 1 ? "" : "s"} · ${clp(x.total)}</span></td>
            <td data-label="Cartera"><select data-asignar="${esc(x.nombre)}" aria-label="Cliente de ${esc(x.nombre)}">${opciones(optsCli, x.clienteId, "Dejar la razón social del Excel")}</select></td></tr>`).join("")}
        </tbody></table></div>
        <p class="note">El RUT del Excel no se usa (no corresponde a la razón social en muchas filas): el cliente sale de la cartera.</p>
      </section>
    </div>
    <section class="card mt">
      <div class="card-head"><h2 class="section-title">Filas</h2><span class="grow"></span>
        <div class="seg" role="radiogroup" aria-label="Ver filas" id="segImp">${[["problemas", "Con avisos o errores"], ["errores", "Sólo errores"], ["centros", `Con centro (${nCentro})`], ["todas", "Todas"]].map(([v, t]) => `<button type="button" role="radio" data-ver="${v}" aria-checked="${i.ver === v}">${t}</button>`).join("")}</div></div>
      ${filas.length ? `<div class="table-wrap"><table class="grid cots imp-filas"><thead><tr><th>Fila</th><th>Folio</th><th>Cliente</th><th>Emisión</th><th class="num">Total</th><th>Pago</th><th>Centro de costo</th><th>Resultado</th><th>Revisión</th></tr></thead><tbody>
        ${filas.map((x) => { const [txt, cls] = ACCION[x.accion]; const corr = !!i.correcciones[x.fila] || x.problemas.some((p) => /fecha|pago/i.test(p.msg) && !/^Vencida/.test(p.msg));
          return `<tr><td data-label="Fila">${x.fila}</td><td data-label="Folio"><b>${esc(x.folio || "—")}</b></td><td data-label="Cliente">${esc(x.cliente)}</td>
          <td data-label="Emisión">${corr ? `<input type="date" data-corr="emision" data-fila="${x.fila}" value="${esc(x.emision)}" aria-label="Emisión fila ${x.fila}">` : esc(fechaCorta(x.emision) || x.emisionTexto)}</td>
          <td class="num" data-label="Total">${clp(x.total)}</td>
          <td data-label="Pago">${corr ? `<input type="date" data-corr="fechaPago" data-fila="${x.fila}" value="${esc(x.fechaPago)}" aria-label="Pago fila ${x.fila}">` : esc(fechaCorta(x.fechaPago) || "—")}</td>
          <td data-label="Centro">${x.accion === "cargar" ? `<select data-centro-fila="${x.fila}" aria-label="Centro fila ${x.fila}">${opciones(optsCC, x.centroId, "Sin centro")}</select>${x.sugerido && x.sugerido.id === x.centroId ? `<span class="sub">sugerido por ${esc(x.sugerido.por)}</span>` : ""}` : '<span class="muted">—</span>'}</td>
          <td data-label="Resultado"><span class="fpill ${cls}">${esc(txt)}</span>${x.estado ? `<span class="sub">${esc(x.estado)}${x.diasVencida ? ` hace ${x.diasVencida} días` : ""}</span>` : ""}</td>
          <td data-label="Revisión">${x.problemas.length ? `<ul class="imp-prob">${x.problemas.map((p) => `<li class="${p.nivel}">${esc(p.msg)}</li>`).join("")}</ul>` : '<span class="muted">—</span>'}</td></tr>`; }).join("")}
      </tbody></table></div>` : '<p class="empty">No hay filas con avisos ni errores.</p>'}
      <div class="bar-fin mt"><span class="note" id="impMsg" role="status">${esc(i.progreso)}</span><span class="grow"></span>
        <button type="button" class="btn primary" id="btnImportar"${c.cargar + c.pagar && !i.cargando ? "" : " disabled"}>Cargar ${c.cargar} factura${c.cargar === 1 ? "" : "s"}${c.pagar ? ` y ${c.pagar} pago${c.pagar === 1 ? "" : "s"}` : ""}</button></div>
    </section>`;
}
async function cargarClientes() {
  if (state.clientes) return;
  state.clientes = [];
  try {
    const { ClientesStore, MockClientesStore } = await import("/clientes/datos.js");
    const store = DEMO ? new MockClientesStore(datosDemo(state.hoy).clientes || []) : new ClientesStore(state.api);
    state.clientes = await store.clientes();
  } catch (e) { console.warn(e); state.clientesError = e.message; }
}
async function leerArchivo(input) {
  const archivo = input.files[0]; if (!archivo) return;
  const i = imp();
  Object.assign(i, { nombre: archivo.name, registros: null, asignar: {}, correcciones: {}, hecho: null, progreso: "" });
  try {
    const [JSZip] = await Promise.all([cargarJSZip(), cargarClientes()]);
    const libro = await leerLibro(await archivo.arrayBuffer(), JSZip);
    i.registros = registrosHistorico(libro.filas).registros;
    if (!i.registros.length) throw new Error(`La hoja «${libro.hoja}» no tiene facturas bajo los encabezados.`);
    toast(`${i.registros.length} filas leídas de la hoja «${libro.hoja}».`);
  } catch (e) { banner("No se pudo leer la planilla: " + e.message, true); }
  render();
}
async function importar(btn) {
  const i = imp(), r = preparar_();
  const lista = r.filas.filter((x) => x.accion === "cargar" || x.accion === "pagar");
  const nF = r.conteo.cargar, nP = r.conteo.pagar;
  if (!lista.length || !confirm(`¿${[nF && `Cargar ${nF} factura${nF === 1 ? "" : "s"} del histórico`, nP && `agregar ${nP} pago${nP === 1 ? "" : "s"} a facturas ya cargadas`].filter(Boolean).join(" y ")} en Finanzas? Se puede repetir sin duplicar.`)) return;
  i.cargando = true; btn.disabled = true;
  let ok = 0, pagos = 0, malas = [];
  const paso = async (x) => {
    try {
      if (x.accion === "pagar") {
        const f = state.facturas.find((y) => y.id === x.factura.id);
        state.pagos.push(await state.fin.guardarPago({ ...x.pago, fechaConfirmacion: new Date().toISOString() }));
        if (f) await actualizarColumnasFactura({ ...f, porRevisar: false });
        pagos++; return;
      }
      const f = validarFactura({ ...x.factura, fechaImportacion: new Date().toISOString() }, state.facturas, state.hoy);
      // Las columnas Pagado, Saldo y Estado se guardan ya con el pago (la factura aún no tiene id: el pago provisorio tampoco).
      const g = await state.fin.guardarFactura(f, x.pago ? [{ facturaId: undefined, monto: x.pago.monto, fecha: x.pago.fecha }] : [], state.hoy);
      state.facturas.push(g);
      if (x.pago) state.pagos.push(await state.fin.guardarPago({ ...x.pago, facturaId: g.id, fechaConfirmacion: new Date().toISOString() }));
      ok++;
    } catch (e) { malas.push(`fila ${x.fila} (folio ${x.folio}): ${e.message}`); }
    finally {
      i.progreso = `Cargando… ${ok + pagos + malas.length} de ${lista.length}`;
      const m = $("impMsg"); if (m) m.textContent = i.progreso;
    }
  };
  // De a 4 a la vez, para no esperar una por una sin saturar SharePoint.
  const cola = [...lista];
  await Promise.all(Array.from({ length: 4 }, async () => { while (cola.length) await paso(cola.shift()); }));
  i.cargando = false; i.progreso = "";
  const rs = resumenCobranza(state.facturas, state.pagos, state.hoy);
  $("sub").textContent = `${fmtCLP(rs.porCobrar)} por cobrar · ${rs.nVencidas} vencida${rs.nVencidas === 1 ? "" : "s"}`;
  i.hecho = `Se cargaron ${ok} facturas del histórico${pagos ? ` y ${pagos} pagos nuevos` : ""}${malas.length ? `; ${malas.length} no se pudieron cargar: ${malas.slice(0, 5).join("; ")}${malas.length > 5 ? "…" : ""}` : ""}.`;
  render();
  toast(`${ok} facturas y ${pagos} pagos cargados.`);
}

// ---------- avisos y acceso ----------
function vistaAvisos() {
  const c = state.conf, admin = puedeConfigurarAcceso(state.me, state.conf);
  const av = avisosDelDia(state.facturas, state.pagos, state.cots, c, state.hoy);
  const correo = correoResumen(av, { hoy: state.hoy, fmt: (n, mo) => fmt(n, mo, ccCfg) });
  return `
    <div class="cols cc-cols">
      <section class="card">
        <div class="card-head"><h2 class="section-title">Avisos por correo</h2></div>
        <form id="formAvisos" class="avisos-form" autocomplete="off">
          <label>Destinatarios<textarea name="destinatarios" rows="2" placeholder="correo@abscontrol.cl; otro@abscontrol.cl">${esc((c.destinatarios || []).join("; "))}</textarea></label>
          <div class="g2">
            <label>Avisar antes de vencer (días)<input name="diasAntes" inputmode="numeric" value="${esc(c.diasAntes)}"></label>
            <label>Repetir lo vencido cada (días)<input name="repetirCadaDias" inputmode="numeric" value="${esc(c.repetirCadaDias)}"></label>
          </div>
          <label class="check"><input type="checkbox" name="avisarFacturas"${c.avisarFacturas !== false ? " checked" : ""}> Facturas vencidas y por vencer</label>
          <label class="check"><input type="checkbox" name="avisarCotizaciones"${c.avisarCotizaciones !== false ? " checked" : ""}> Ofertas enviadas o en negociación con la validez vencida</label>
          <label class="check"><input type="checkbox" name="copiarJefe"${c.copiarJefe ? " checked" : ""}> Copiar al jefe de proyecto del centro</label>
          <h3 class="sub-title">Quién entra a Finanzas</h3>
          <p class="note">Sólo entran los correos de esta lista: los demás administradores de la plataforma no ven Finanzas ni la facturación de los centros de costo. Si la lista queda vacía, entran todos los administradores para poder configurarla.${admin ? " Incluye tu propio correo para no perder el acceso." : " Sólo un administrador puede cambiarla."}</p>
          <label>Correos con acceso<textarea name="acceso" rows="2"${admin ? "" : " readonly"} placeholder="correo@abscontrol.cl">${esc((c.acceso || []).join("; "))}</textarea></label>
          <p class="note">Además, cada una necesita permiso de edición en las listas ${esc(Object.values(cfg.listas).join(", "))} del sitio ${esc(state.fin.location)}.</p>
          <div class="bar-fin"><span class="note err" id="avisosMsg" role="status"></span><span class="grow"></span><button type="submit" class="btn primary">Guardar</button></div>
        </form>
      </section>
      <section class="card">
        <div class="card-head"><h2 class="section-title">Correo de hoy</h2><span class="grow"></span>
          <button type="button" class="btn sm" id="btnEnviar"${av.length && c.destinatarios?.length ? "" : " disabled"}>Enviar ahora desde mi correo</button></div>
        <div class="mail">
          <div class="mail-h"><span><b>Para:</b> ${esc((c.destinatarios || []).join("; ") || "(sin destinatarios)")}</span><span><b>Asunto:</b> ${esc(correo.asunto)}</span></div>
          <div class="mail-b">${av.length ? correo.html : '<p class="muted">Hoy no hay nada que avisar: el flujo no envía correo.</p>'}</div>
        </div>
        <p class="note">El correo lo envía todos los días un flujo de Power Automate desde la cuenta de finanzas, con estas mismas reglas: lo vencido se avisa el día siguiente al vencimiento y luego cada ${esc(c.repetirCadaDias)} días; lo que vence, ${esc(c.diasAntes)} días antes. Usa el botón sólo si un día el correo de las 8:00 no llegó: si no, llega dos veces. Ver <a href="/finanzas/avisos-power-automate.html" target="_blank" rel="noopener">cómo se configura el flujo</a>.</p>
      </section>
    </div>`;
}
async function guardarAvisos(form) {
  const msg = $("avisosMsg"), btn = form.querySelector("[type=submit]");
  msg.textContent = "";
  try {
    const entero = (v, def) => { const n = Math.round(num(v)); return n >= 0 ? n : def; };
    const c = { ...state.conf, destinatarios: normalizarCorreos(form.elements.destinatarios.value),
      diasAntes: entero(form.elements.diasAntes.value, 3), repetirCadaDias: entero(form.elements.repetirCadaDias.value, 7),
      avisarFacturas: form.elements.avisarFacturas.checked, avisarCotizaciones: form.elements.avisarCotizaciones.checked, copiarJefe: form.elements.copiarJefe.checked,
      modificadoPor: state.me.email, modificado: new Date().toISOString() };
    if (puedeConfigurarAcceso(state.me, state.conf)) {
      c.acceso = normalizarCorreos(form.elements.acceso.value);
      if (c.acceso.length && !c.acceso.includes(normEmail(state.me.email))) throw new Error("Incluye tu propio correo en el acceso: si no, pierdes la entrada a Finanzas.");
    }
    btn.disabled = true;
    const antes = (state.conf.acceso || []).join(";");
    state.conf = await state.fin.guardarConfig(c);
    render(); toast("Avisos guardados.");
    // Si Finanzas ya está protegida en SharePoint, su grupo pasa a tener exactamente el nuevo acceso.
    if (state.sp && puedeConfigurarAcceso(state.me, state.conf) && antes !== (c.acceso || []).join(";")) {
      state.sp.sincronizar({ users: state.users || [], accesoFin: c.acceso || [] }, ["finanzas"])
        .then((r) => { const f = r.find((x) => x.error); if (f) toast("No se pudo actualizar el acceso a Finanzas en SharePoint: " + f.error); else if (r.length) toast("Acceso a Finanzas actualizado también en SharePoint."); });
    }
  } catch (e) { msg.textContent = e.message; }
  finally { btn.disabled = false; }
}
// Envía el resumen de hoy desde el correo de quien está conectado (Microsoft Graph, permiso Mail.Send).
async function enviarAhora(btn) {
  const c = state.conf, av = avisosDelDia(state.facturas, state.pagos, state.cots, c, state.hoy);
  if (!av.length) return;
  const correo = correoResumen(av, { hoy: state.hoy, fmt: (n, mo) => fmt(n, mo, ccCfg) });
  if (!confirm(`¿Enviar “${correo.asunto}” a ${c.destinatarios.join(", ")} desde ${state.me.email}?\n\nEl flujo diario ya envía este correo a las 8:00. Úsalo sólo si hoy no llegó.`)) return;
  if (DEMO) { toast("Modo demostración: no se envía ningún correo."); return; }
  btn.disabled = true;
  try {
    const cc = c.copiarJefe ? [...new Set(av.map((a) => a.ref?.jefe).filter(Boolean).map(normEmail))].filter((x) => !c.destinatarios.includes(x)) : [];
    const token = await state.auth.getToken(["Mail.Send"]);
    const r = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", { method: "POST", headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ message: { subject: correo.asunto, body: { contentType: "HTML", content: correo.html },
        toRecipients: c.destinatarios.map((address) => ({ emailAddress: { address } })), ccRecipients: cc.map((address) => ({ emailAddress: { address } })) }, saveToSentItems: true }) });
    if (!r.ok) throw new Error(r.status === 403 ? "falta el permiso Mail.Send en la app de Entra ID (ver finanzas/AVISOS-POWER-AUTOMATE.md)" : `Graph ${r.status}`);
    toast("Correo enviado.");
  } catch (e) { banner("No se pudo enviar el correo: " + e.message, true); }
  finally { btn.disabled = false; }
}

// ---------- inicio ----------
function renderSetup(estado) {
  const partes = [];
  const faltan = Object.entries(estado).filter(([, s]) => s === "missing").map(([k]) => cfg.listas[k]);
  if (faltan.length) partes.push(state.me.role === "Administrador"
    ? `<div class="setup-row"><div><b>Primera vez: faltan las listas de finanzas</b> (${esc(faltan.join(", "))}) en ${esc(state.fin.location)}. Hace falta ser propietario del sitio.</div>
       <button class="btn primary" type="button" data-setup="crear">Crear listas</button></div>`
    : `<div class="setup-row">Aún no están las listas de finanzas. Un administrador debe entrar aquí para crearlas.</div>`);
  for (const x of state.fin.columnasFaltan()) partes.push(`<div class="setup-row err">A la lista <b>${esc(x.lista)}</b> le faltan columnas (${x.columnas.map(esc).join(", ")}). Un propietario del sitio debe entrar a esta página.</div>`);
  for (const k of Object.keys(estado)) if (estado[k] === "error") partes.push(`<div class="setup-row err">No se pudo leer la lista ${esc(cfg.listas[k])}: ${esc(state.fin.error(k))}</div>`);
  $("setup").innerHTML = partes.join(""); $("setup").hidden = !partes.length;
}
// Guarda en SharePoint el estado calculado de las facturas que cambiaron solas (por ejemplo, las que vencieron),
// para que la lista y el flujo de avisos lo vean igual que la app.
async function sincronizarEstados() {
  for (const f of state.facturas) {
    if (!f.estadoGuardado || est(f).estado === f.estadoGuardado) continue;
    try { await actualizarColumnasFactura(f); } catch (e) { console.warn("No se pudo actualizar el estado de", f.folio, e); return; }
  }
}

function wire() {
  document.querySelectorAll("dialog").forEach((dl) => dl.addEventListener("click", (e) => { if (e.target.closest("[data-close]")) dl.close(); }));
  const v = $("view");
  v.addEventListener("input", (e) => {
    if (e.target.id !== "fQ") return;
    state.filtro.q = e.target.value; const pos = e.target.selectionStart;
    render(); const q = $("fQ"); q.focus(); q.setSelectionRange(pos, pos);
  });
  v.addEventListener("change", (e) => {
    const t = e.target;
    if (t.id === "fCentro") { state.filtro.centro = t.value; render(); return; }
    if (t.id === "impArchivo") { leerArchivo(t); return; }
    if (t.id === "impPlazo") { imp().plazo = Math.max(0, Math.round(num(t.value))); render(); return; }
    if (t.dataset.asignar !== undefined) { imp().asignar[t.dataset.asignar] = t.value; render(); return; }
    if (t.dataset.centroFila) { imp().centroElegido[t.dataset.centroFila] = t.value; render(); return; }
    if (t.dataset.corr) { const c = (imp().correcciones[t.dataset.fila] ||= {}); c[t.dataset.corr] = t.value; render(); }
  });
  v.addEventListener("submit", (e) => { if (e.target.id === "formAvisos") { e.preventDefault(); guardarAvisos(e.target); } });
  v.addEventListener("click", (e) => {
    const t = e.target;
    const s = t.closest("#segEstado [data-estado]"); if (s) { state.filtro.estado = s.dataset.estado; render(); return; }
    const sv = t.closest("#segImp [data-ver]"); if (sv) { imp().ver = sv.dataset.ver; render(); return; }
    const bi = t.closest("#btnImportar"); if (bi) { importar(bi); return; }
    if (t.closest("[data-ir-revisar]")) { state.filtro.estado = "revisar"; }
    const pr = t.closest("[data-preparar]"); if (pr) { preparar(pr.dataset.preparar, pr); return; }
    const em = t.closest("[data-emitir]"); if (em) { abrirFactura(state.facturas.find((f) => f.id === em.dataset.emitir), { emitir: true }); return; }
    const pg = t.closest("[data-pagar]"); if (pg) { abrirPago(state.facturas.find((f) => f.id === pg.dataset.pagar)); return; }
    const nc = t.closest("[data-nueva-cc]"); if (nc) { abrirFactura(null, { ccId: nc.dataset.nuevaCc }); return; }
    if (t.closest("#btnNueva")) { abrirFactura(null, { ccId: state.filtro.centro }); return; }
    if (t.closest("#btnExcel")) { exportar(); return; }
    if (t.closest("#btnAsignar")) { abrirAsignar(); return; }
    if (t.closest("#btnAvanzadas")) { abrirAvanzadas(); return; }
    const be = t.closest("#btnEnviar"); if (be) { enviarAhora(be); return; }
    const tr = t.closest("tr[data-factura]"); if (tr && !t.closest("a, button")) abrirFactura(state.facturas.find((f) => f.id === tr.dataset.factura));
  });
  $("btnQuitarFactura").addEventListener("click", quitarFactura);
  $("btnAnular").addEventListener("click", anular);
  const ab = $("asignarBody");
  ab.addEventListener("input", (e) => { if (e.target.id === "asigQ") { asig.q = e.target.value; const pos = e.target.selectionStart; renderAsignar(); const q = $("asigQ"); q.focus(); q.setSelectionRange(pos, pos); } });
  ab.addEventListener("change", (e) => {
    const t = e.target;
    if (t.dataset.asig) { t.checked ? asig.marcadas.add(t.dataset.asig) : asig.marcadas.delete(t.dataset.asig); renderAsignar(); }
    if (t.id === "asigTodas") { ab.querySelectorAll("[data-asig]").forEach((c) => (t.checked ? asig.marcadas.add(c.dataset.asig) : asig.marcadas.delete(c.dataset.asig))); renderAsignar(); }
  });
  ab.addEventListener("click", (e) => {
    if (e.target.closest("#asigOk")) {
      const cc = centroDe($("asigCC").value);
      if (!cc) { $("asignarMsg").textContent = "Elige el centro de costo."; return; }
      if (!asig.marcadas.size) { $("asignarMsg").textContent = "Marca las facturas que van a ese centro."; return; }
      asignarCentros(state.facturas.filter((f) => asig.marcadas.has(f.id)).map((f) => [f, cc]));
    }
    if (e.target.closest("#asigSug")) {
      const pares = state.facturas.filter((f) => esHistorica(f) && !f.centroId && !f.anulada).map((f) => [f, sugDe(f)?.centro]).filter(([, c]) => c);
      if (pares.length && confirm(`¿Asignar ${pares.length} facturas al centro sugerido (por OC o número de cotización)?`)) asignarCentros(pares);
    }
  });
  wireAvanzadas();
  $("pagoBody").addEventListener("click", (e) => { const b = e.target.closest("[data-quitar-pago]"); if (b) quitarPago(b.dataset.quitarPago); });
  $("setup").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-setup]"); if (!b) return;
    b.disabled = true;
    try { await state.fin.crearListas(); toast("Listas creadas."); await cargar(); }
    catch (err) { b.disabled = false; banner("No se pudieron crear las listas: " + err.message, true); }
  });
}

async function cargar() {
  const estado = await state.fin.estado();
  if (estado.config === "ok") state.conf = await state.fin.config().catch(() => state.conf);
  state.acceso = puedeFinanzas(state.me, state.conf);
  if (!state.acceso) {
    $("setup").hidden = true; $("tabs").hidden = true;
    $("sub").textContent = "Sin acceso";
    $("view").innerHTML = `<p class="empty">Finanzas es sólo para las personas con acceso a finanzas.${estado.config === "error" ? ` (No pude leer ${esc(cfg.listas.config)}: ${esc(state.fin.error("config"))}.)` : ""} Si lo necesitas, pídeselo a quien administra Finanzas.</p>`;
    return;
  }
  renderSetup(estado);
  const ccEstado = await state.cc.estado();
  try {
    const [facturas, pagos, centros, cots, gastos] = await Promise.all([
      estado.facturas === "ok" ? state.fin.facturas() : [], estado.pagos === "ok" ? state.fin.pagos() : [],
      ccEstado.centros === "ok" ? state.cc.centros() : [], ccEstado.cotizaciones === "ok" ? state.cc.cotizaciones().catch(() => []) : [],
      ccEstado.gastos === "ok" ? state.cc.gastos().catch(() => []) : [],
    ]);
    Object.assign(state, { facturas, pagos, centros, cots, gastos });
  } catch (e) { banner("No se pudieron leer los datos de finanzas: " + e.message, true); }
  const r = resumenCobranza(state.facturas, state.pagos, state.hoy);
  $("sub").textContent = `${fmtCLP(r.porCobrar)} por cobrar · ${r.nVencidas} vencida${r.nVencidas === 1 ? "" : "s"}`;
  render();
  sincronizarEstados();
}

async function main() {
  wire();
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  if (!acc) { $("sub").textContent = "Inicia sesión"; await auth.login(); return; }
  state.auth = auth;
  let account;
  if (DEMO) {
    const como = P.get("como");
    const u = DEMO_USERS.find((x) => como && x.correo.startsWith(como)) || DEMO_USERS[0];
    account = { email: u.correo, name: u.nombre };
    state.roles = new MockRoleRegistry(DEMO_USERS);
    const D = datosDemo(state.hoy);
    state.cc = new MockCentrosStore(D);
    state.fin = new MockFinanzasStore(D);
    state.tc = new TipoCambioDemo(VALORES_DEMO);
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint ni se envía.");
  } else {
    const g = new GraphLibrary(auth), api = (u, o) => g.api(u, o);
    state.api = api;
    account = { email: acc.username, name: acc.name };
    state.roles = new RoleRegistry(api);
    state.cc = new CentrosStore(api, ccCfg);
    state.fin = new FinanzasStore(api, cfg);
    state.sp = new AccesoSharePoint(api, auth);
    state.tc = new TipoCambio({ fuente: ccCfg.centrosCosto.tipoCambio.fuente });
  }
  $("userName").textContent = account.name || account.email;
  $("sub").textContent = "Cargando…";
  const who = await state.roles.whoAmI(account).catch(() => null);
  state.me = { email: normEmail(account.email), name: who?.user?.name || account.name || account.email, role: who?.user?.role };
  state.users = who?.users || [];
  await cargar();
}

main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
