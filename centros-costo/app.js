// Centros de costo: proyectos ganados, sus gastos y la utilidad contra lo cotizado y lo adjudicado.
//
// Los centros nacen en Cotizaciones al marcar una oferta como Ganada. Las listas CentrosCosto y GastosCC y las
// facturas viven en el sitio de ADMINISTRACIÓN (datos de dinero, ver CLAUDE.md); hasta el 2026-12-01 estaban en el
// sitio Cotizaciones y un administrador las copia desde aquí (botón "Copiar a Administración").
// Aquí se registran sus gastos (lista GastosCC) con su respaldo, y se enlaza
// la carpeta, la cotización, el Word enviado y la gestión documental del proyecto.
// Modo demo: ?demo=1 (datos simulados, nada se guarda).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS, normEmail, puedeCentrosCosto } from "/sharepoint/roles.js";
import { libroExcel, descargar } from "/compartido/excel.js";
import {
  centrosConfig, CentrosStore, MockCentrosStore, ESTADOS_CC, CATEGORIAS_GASTO, convertirGasto, validarGasto, resumenCentro, tablero,
  nivelMargen, rutaRespaldo, carpetaProyecto, fmt, fmtCLP, fmtPct, hoyISO, redondear,
} from "./datos.js";
import { TipoCambio, TipoCambioDemo } from "./tipo-cambio.js";
import { adivinarCategoria, montoGasto, etiquetaMonto, textoDocumento, documentoRepetido, gastosDeDocumento, normalizarRut } from "./lector.js?v=1";
import { datosDemo, VALORES_DEMO } from "./demo.js";
import { finConfig, FinanzasStore, MockFinanzasStore, puedeFinanzas, resumenCentroFin } from "/finanzas/datos.js";
import { datosDemo as finDemo } from "/finanzas/demo.js";
import { normNombre } from "/clientes/datos.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = centrosConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const fechaNum = (iso) => { const [y, m, d] = String(iso || "").slice(0, 10).split("-"); return y ? `${d}-${m}-${y}` : "—"; };
const num = (v) => { const s = String(v ?? "").trim(); if (!s) return 0;
  // Acepta 1.250.000 / 1250000 / 31,5 / 31.5
  const limpio = /,/.test(s) ? s.replace(/\./g, "").replace(",", ".") : /^\d{1,3}(\.\d{3})+$/.test(s) ? s.replace(/\./g, "") : s;
  const n = Number(limpio); return Number.isFinite(n) ? n : 0; };
const MONEDAS_GASTO = ["CLP", "UF", "USD", "EUR"].filter((m) => cfg.monedas.some((x) => x.codigo === m));
const nombreMoneda = (m) => ({ CLP: "pesos", UF: "UF", USD: "dólar", EUR: "euro" }[m] || m);

const state = {
  store: null, roles: null, account: null, me: null, tc: null,
  centros: [], cots: [], gastos: [], usuarios: [], proveedores: [],
  hoy: hoyISO(), hoyTC: {}, filtro: { estado: ESTADOS_CC.ACTIVO, cliente: "", jefe: "", q: "" },
};

function toast(msg) {
  const t = $("toast"); t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500);
}
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const opciones = (list, sel, vacio) => (vacio !== undefined ? `<option value="">${esc(vacio)}</option>` : "") + list.map((o) => {
  const [v, t] = Array.isArray(o) ? o : [o, o];
  return `<option value="${esc(v)}"${String(v) === String(sel ?? "") ? " selected" : ""}>${esc(t)}</option>`;
}).join("");
const cotDe = (cc) => state.cots.find((c) => c.id === cc.cotId) || null;
const nombreDe = (correo) => state.usuarios.find((u) => normEmail(u.correo) === normEmail(correo))?.nombre || correo || "";
const jefeDe = (cc) => cc.jefeNombre || nombreDe(cc.jefe) || "—";
const m = (n, moneda) => esc(fmt(n, moneda, cfg));
// El cliente abre su ficha en la Cartera de clientes (datos, contactos y sus otros proyectos).
const clienteLink = (cc) => (cc.clienteId ? `<a href="/clientes/#/cliente/${encodeURIComponent(cc.clienteId)}" title="Ver en la Cartera de clientes">${esc(cc.clienteNombre || "Cliente")}</a>` : esc(cc.clienteNombre || ""));
// Equivalencia en pesos de un monto en la moneda del centro, al valor de hoy.
function enPesosHoy(n, moneda) {
  if (moneda === "CLP") return null;
  const v = state.hoyTC[moneda]?.valor;
  return v ? Math.round(n * v) : null;
}
const pesosHoy = (n, moneda) => { const p = enPesosHoy(n, moneda); return p === null ? "" : `<span class="clp">≈ ${p < 0 ? "−" : ""}${esc(fmtCLP(Math.abs(p), cfg))}</span>`; };
const semMargen = (r) => `<span class="sem ${r.nivel}">${esc(fmtPct(r.margen))}</span>`;
const medidor = (uso, nivel = "") => `<div class="meter"><div class="t"><div class="f ${nivel}" style="width:${Math.max(0, Math.min(100, (uso || 0) * 100)).toFixed(1)}%"></div></div></div>`;

// ---------- navegación ----------
function ruta() {
  const h = location.hash.replace(/^#\/?/, "");
  const [vista, id] = h.split("/");
  return { vista: vista || "lista", id: id ? decodeURIComponent(id) : "" };
}
window.addEventListener("hashchange", render);

function render() {
  const { vista, id } = ruta();
  const v = $("view");
  $("head").hidden = vista === "cc";
  window.scrollTo(0, 0);
  try {
    if (vista === "cc") v.innerHTML = vistaFicha(id);
    else v.innerHTML = vistaLista();
  } catch (e) { console.error(e); v.innerHTML = `<p class="empty err">${esc(e.message)}</p>`; }
}

// ---------- lista ----------
function datosLista() { return tablero(state.centros, state.gastos, state.cots, { filtro: state.filtro, cfg }); }
function vistaLista() {
  const f = state.filtro, t = datosLista();
  const clientes = [...new Set(state.centros.map((c) => c.clienteNombre).filter(Boolean))].sort((a, b) => a.localeCompare(b, "es"));
  const jefes = [...new Map(state.centros.filter((c) => c.jefe).map((c) => [c.jefe, jefeDe(c)]))].sort((a, b) => a[1].localeCompare(b[1], "es"));
  const monedas = Object.keys(t.totales);
  const porMoneda = (k) => monedas.length ? monedas.map((mo) => `<div>${m(t.totales[mo][k], mo)}</div>`).join("") : "—";
  const pesosTotal = (k) => {
    let s = 0, ok = monedas.length > 0;
    for (const mo of monedas) { const p = mo === "CLP" ? t.totales[mo][k] : enPesosHoy(t.totales[mo][k], mo); if (p === null) ok = false; else s += p; }
    return ok && monedas.some((mo) => mo !== "CLP") ? `<div class="kpi-s">≈ ${esc(fmtCLP(s, cfg))} en total</div>` : "";
  };
  const n = t.filas.length;
  const margenes = monedas.map((mo) => `<div><span class="sem ${nivelMargen(t.totales[mo].margen, cfg)}">${esc(fmtPct(t.totales[mo].margen))}</span>${monedas.length > 1 ? ` <span class="muted">${esc(mo)}</span>` : ""}</div>`).join("") || "—";
  const kpi = (val, tit, sub = "") => `<div class="kpi"><div class="kpi-n kpi-m">${val}</div><div class="kpi-t">${esc(tit)}</div>${sub}</div>`;
  const seg = [[ESTADOS_CC.ACTIVO, "En curso"], [ESTADOS_CC.CERRADO, "Cerrados"], ["", "Todos"]]
    .map(([v, txt]) => `<button type="button" role="radio" data-estado="${esc(v)}" aria-checked="${f.estado === v}">${txt} <span class="muted">${state.centros.filter((c) => !v || (c.estado || ESTADOS_CC.ACTIVO) === v).length}</span></button>`).join("");
  const filas = t.filas.map(({ cc, r }) => `<tr data-href="#/cc/${esc(cc.id)}">
      <td class="c-tit"><a href="#/cc/${esc(cc.id)}"><b>${esc(cc.codigo)}</b></a><span class="muted">${esc(cc.nombre || "")}</span></td>
      <td data-label="Cliente">${esc(cc.clienteNombre || "—")}</td>
      <td data-label="Jefe">${esc(jefeDe(cc))}</td>
      <td class="num" data-label="Cotizado">${m(r.cotizado, cc.moneda)}</td>
      <td class="num" data-label="Adjudicado">${m(r.adjudicado, cc.moneda)}</td>
      <td class="c-gasto" data-label="Gastado"><span class="num-l">${m(r.gastado, cc.moneda)} <span class="muted">· ${esc(r.consumo === null ? "—" : Math.round(r.consumo * 100) + " %")}</span></span>${medidor(r.consumo, r.consumo > 1 ? "bad" : r.consumo > 1 - (cfg.centrosCosto.margenAviso / 100) ? "warn" : "")}</td>
      <td class="num" data-label="Utilidad"><span class="${r.utilidad < 0 ? "neg" : ""}">${m(r.utilidad, cc.moneda)}</span>${pesosHoy(r.utilidad, cc.moneda)}</td>
      <td data-label="Margen">${semMargen(r)}</td>
    </tr>`).join("");
  return `
    <div class="kpis kpis-4">
      ${kpi(porMoneda("adjudicado"), `Adjudicado, ${n} proyecto${n === 1 ? "" : "s"}`, pesosTotal("adjudicado"))}
      ${kpi(porMoneda("gastado"), "Gastado a la fecha", pesosTotal("gastado"))}
      ${kpi(porMoneda("utilidad"), "Utilidad actual", pesosTotal("utilidad"))}
      ${kpi(margenes, "Margen actual")}
    </div>
    <div class="filters">
      <div class="seg" role="radiogroup" aria-label="Estado" id="segEstado">${seg}</div>
      <label class="search">${ic("search")}<input id="fQ" type="search" placeholder="Buscar código, proyecto, cliente u OC" value="${esc(f.q)}" aria-label="Buscar"></label>
      <select id="fCliente" aria-label="Cliente">${opciones(clientes, f.cliente, "Todos los clientes")}</select>
      <select id="fJefe" aria-label="Jefe de proyecto">${opciones(jefes, f.jefe, "Todos los jefes")}</select>
      <button type="button" class="btn" id="btnExcel">${ic("download")} Exportar a Excel</button>
    </div>
    <div class="table-wrap">
      <table class="grid cots centros">
        <thead><tr><th>Centro de costo</th><th>Cliente</th><th>Jefe</th><th class="num">Cotizado</th><th class="num">Adjudicado</th><th>Gastado</th><th class="num">Utilidad</th><th>Margen</th></tr></thead>
        <tbody>${filas}</tbody>
      </table>
      ${n ? "" : `<div class="empty">${state.centros.length ? "No hay centros de costo con ese filtro." : "Aún no hay centros de costo. Se crean en Cotizaciones al marcar una oferta como Ganada."}</div>`}
    </div>
    <p class="note">Utilidad = adjudicado − gastado, en la moneda en que se cotizó. Margen: verde ${cfg.centrosCosto.margenAviso} % o más, amarillo bajo ${cfg.centrosCosto.margenAviso} %, rojo con pérdida. ${notaPesosHoy()}</p>`;
}
function notaPesosHoy() {
  const ms = [...new Set(state.centros.map((c) => c.moneda))].filter((x) => x && x !== "CLP");
  if (!ms.length) return "";
  const partes = ms.map((mo) => { const v = state.hoyTC[mo]; return v ? `${nombreMoneda(mo)} $ ${new Intl.NumberFormat("es-CL", { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(v.valor)} (${fechaNum(v.fecha)})` : `${nombreMoneda(mo)} ${state.tcCargando ? "cargando…" : "sin dato"}`; });
  return `Equivalencia en pesos al valor de hoy según el Banco Central de Chile: ${esc(partes.join(", "))}.`;
}
async function exportarLista() {
  const t = datosLista();
  const filas = [["Centro de costo", "Proyecto", "Cliente", "Jefe de proyecto", "Estado", "Moneda", "Cotizado", "Adjudicado", "Gastado", "Utilidad", "Margen %", "Utilidad en pesos (valor de hoy)", "Inicio", "OC"],
    ...t.filas.map(({ cc, r }) => [cc.codigo, cc.nombre, cc.clienteNombre, jefeDe(cc), cc.estado || ESTADOS_CC.ACTIVO, cc.moneda, r.cotizado, r.adjudicado, r.gastado, r.utilidad,
      r.margen === null ? "" : redondear(r.margen * 100, 1), cc.moneda === "CLP" ? r.utilidad : (enPesosHoy(r.utilidad, cc.moneda) ?? ""), fechaNum(cc.fechaInicio), cc.oc || ""])];
  try { descargar(await libroExcel(filas, "Centros de costo"), `Centros_de_costo_${state.hoy}.xlsx`); }
  catch (e) { banner("No se pudo exportar: " + e.message, true); }
}

// ---------- ficha ----------
function vistaFicha(id) {
  const cc = state.centros.find((c) => c.id === id);
  if (!cc) return `<p class="empty">No encontré ese centro de costo. <a href="#/">Volver a la lista</a></p>`;
  const cot = cotDe(cc), r = resumenCentro(cc, state.gastos, cot, cfg);
  const cerrado = cc.estado === ESTADOS_CC.CERRADO;
  const gastos = state.gastos.filter((g) => g.centroId === cc.id).sort((a, b) => String(b.fecha).localeCompare(String(a.fecha)) || String(b.creado).localeCompare(String(a.creado)));
  const carpetaUrl = cc.proyecto?.carpetaUrl || "";
  const enlace = (href, icono, titulo, sub, externo = true) => `<a class="lnk" href="${esc(href)}"${externo ? ' target="_blank" rel="noopener"' : ""}>${ic(icono)}<span><b>${esc(titulo)}</b><span class="muted">${esc(sub)}</span></span></a>`;
  const links = [
    carpetaUrl ? enlace(carpetaUrl, "folder-open", "Carpeta del proyecto", carpetaProyecto(cc, cfg).replace(/\//g, " › "))
      : `<button type="button" class="lnk falta" id="btnCarpeta">${ic("folder")}<span><b>Crear carpeta del proyecto</b><span class="muted">${esc(carpetaProyecto(cc, cfg).replace(/\//g, " › "))}</span></span></button>`,
    cc.cotId ? enlace(`/cotizaciones/#/cotizacion/${encodeURIComponent(cc.cotId)}`, "file-text", `Cotización N°${cc.numero} Rev.${cc.revision ?? 0}`, cot ? cot.titulo || "Abre la oferta en Cotizaciones" : "Abre la oferta en Cotizaciones", false)
      : `<span class="lnk off">${ic("file-text")}<span><b>Cotización N°${esc(cc.numero || "—")}</b><span class="muted">No está en la lista de cotizaciones</span></span></span>`,
    cot?.archivoWord?.url ? enlace(cot.archivoWord.url, "file", "Oferta enviada (Word)", String(cot.archivoWord.ruta || "").split("/").slice(0, -1).join(" › ") || "Biblioteca del sitio Cotizaciones") : "",
    cc.proyecto?.codigo ? enlace(`/sharepoint/explorador.html?proyecto=${encodeURIComponent(cc.proyecto.codigo)}`, "folders", "Documentos del proyecto", `Gestión documental · proyecto ${cc.proyecto.codigo}`, false) : "",
    // Sólo administradores y finanzas (Finanzas, /finanzas/): facturas por estado de pago y lo cobrado.
    state.fin ? enlace(`/finanzas/#/cc/${encodeURIComponent(cc.id)}`, "file-sheet", "Facturación y cobro", textoFin(cc, r), false) : "",
  ].join("");
  const fila = (txt, val, extra = "", cls = "") => `<div class="row ${cls}"><span>${txt}</span><span>${val}${extra}</span></div>`;
  const grupos = r.porGrupo.map((g) => `<div class="cat"><span>${esc(g.grupo)}</span>${g.presupuesto ? medidor(g.uso, g.uso > 1 ? "bad" : g.uso > 0.85 ? "warn" : "") : medidor(1, "bad")}
      <span class="v">${m(g.gastado, cc.moneda)} ${g.presupuesto ? `de ${m(g.presupuesto, cc.moneda)}` : "sin presupuesto"}</span></div>`).join("") || '<p class="note">Sin presupuesto por categoría.</p>';
  const cats = r.porCategoria.map((x) => `<li><span>${esc(x.categoria)}</span><b>${m(x.gastado, cc.moneda)}</b></li>`).join("");
  const filasG = gastos.map((g) => `<tr${cerrado ? "" : ` data-gasto="${esc(g.id)}"`}>
      <td class="c-fecha" data-label="Fecha">${esc(fechaNum(g.fecha))}</td>
      <td data-label="Categoría">${esc(g.categoria)}</td>
      <td class="c-tit" data-label="Descripción">${esc(g.descripcion)}${g.registradoNombre ? `<span class="muted">${esc(g.registradoNombre)}</span>` : ""}</td>
      <td data-label="Proveedor">${g.proveedorId ? `<a href="/proveedores/#/proveedor/${encodeURIComponent(g.proveedorId)}" title="Ver en la Cartera de proveedores">${esc(g.proveedor)}</a>` : esc(g.proveedor || "—")}</td>
      <td data-label="Documento">${esc(g.documento || "—")}</td>
      <td class="num" data-label="Monto">${m(g.monto, g.moneda)}${g.moneda !== "CLP" ? `<span class="clp">${esc(fmtCLP(g.montoCLP, cfg))}</span>` : ""}</td>
      ${cc.moneda !== "CLP" ? `<td class="num" data-label="En ${esc(cc.moneda)}">${m(g.montoCentro, cc.moneda)}</td>` : ""}
      <td data-label="Respaldo">${g.respaldo?.url ? `<a href="${esc(g.respaldo.url)}" target="_blank" rel="noopener" class="adj">${ic("link")} Ver</a>` : '<span class="muted">—</span>'}</td>
    </tr>`).join("");
  return `
    <div class="ed-head cc-head">
      <a class="btn ghost sm" href="#/">${ic("arrow-left")} Centros de costo</a>
      <div class="ed-title"><h1>${esc(cc.codigo)} <span class="muted">· ${esc(cc.nombre || "")}</span></h1>
        <p class="muted">${clienteLink(cc)} · Jefe: ${esc(jefeDe(cc))}${cc.oc ? ` · ${esc(cc.oc)}` : ""} · Inicio ${esc(fechaNum(cc.fechaInicio))}${cerrado ? ` · Cerrado ${esc(fechaNum(cc.fechaCierre))}` : ""}
          <span class="estado" data-estado="${cerrado ? "Desistida" : "Ganada"}">${cerrado ? "Cerrado" : "En curso"}</span></p></div>
      <div class="cc-acts">
        <button type="button" class="btn" id="btnEditarCentro">${ic("pencil")}<span class="lbl"> Editar datos</span></button>
        <button type="button" class="btn" id="btnCerrar">${cerrado ? `${ic("refresh")}<span class="lbl"> Reabrir</span>` : `${ic("lock")}<span class="lbl"> Cerrar proyecto</span>`}</button>
        ${cerrado ? "" : `<button type="button" class="btn primary" id="btnGasto">${ic("plus")} Agregar gasto</button>`}
      </div>
    </div>
    <div class="links">${links}</div>
    <div class="cols cc-cols">
      <section class="card">
        <div class="card-head"><h2 class="section-title">Utilidad</h2></div>
        <div class="wf">
          ${fila(`<span class="muted">Cotizado${cot ? ` (Rev.${esc(cot.revision ?? 0)})` : ""}</span>`, `<span class="muted">${m(r.cotizado, cc.moneda)}</span>`, pesosHoy(r.cotizado, cc.moneda))}
          ${fila(`Adjudicado${cc.oc ? ` <span class="muted">(${esc(cc.oc)})</span>` : ""}`, m(r.adjudicado, cc.moneda), pesosHoy(r.adjudicado, cc.moneda))}
          ${fila(`Gastado <span class="muted">(${r.nGastos} gasto${r.nGastos === 1 ? "" : "s"})</span>`, `− ${m(r.gastado, cc.moneda)}`, pesosHoy(r.gastado, cc.moneda))}
          ${fila("Utilidad actual", `<span class="${r.utilidad < 0 ? "neg" : "pos"}">${m(r.utilidad, cc.moneda)}</span> ${semMargen(r)}`, pesosHoy(r.utilidad, cc.moneda), "tot")}
          ${r.descuento ? fila('<span class="muted">Diferencia cotizado − adjudicado</span>', `<span class="muted">${m(r.descuento, cc.moneda)} · ${esc(fmtPct(r.descuentoPct))}</span>`) : ""}
        </div>
        ${cc.moneda !== "CLP" ? `<p class="note">Los gastos en pesos quedaron en ${esc(cc.moneda)} con el valor del día de cada gasto. Pagado en pesos: ${esc(fmtCLP(r.gastadoCLP, cfg))}. ${notaPesosHoy()}</p>` : ""}
      </section>
      <section class="card">
        <div class="card-head"><h2 class="section-title">Gasto contra presupuesto de la oferta</h2></div>
        ${grupos}
        ${cats ? `<ul class="por-cat">${cats}</ul>` : ""}
        <p class="note">El presupuesto son los ítems de la oferta por categoría. Mano de obra, subcontratos, viáticos y otros se comparan con Servicios.</p>
      </section>
    </div>
    <section class="card">
      <div class="card-head"><h2 class="section-title">Gastos</h2><span class="grow"></span>
        ${gastos.length ? `<button type="button" class="btn sm" id="btnExcelGastos">${ic("download")}<span class="lbl"> Exportar</span></button>` : ""}</div>
      ${gastos.length ? `<div class="table-wrap plano"><table class="grid cots gastos">
        <thead><tr><th>Fecha</th><th>Categoría</th><th>Descripción</th><th>Proveedor</th><th>Documento</th><th class="num">Monto</th>${cc.moneda !== "CLP" ? `<th class="num">En ${esc(cc.moneda)}</th>` : ""}<th>Respaldo</th></tr></thead>
        <tbody>${filasG}</tbody>
        <tfoot><tr><td colspan="5">Total gastado</td><td class="num">${esc(fmtCLP(r.gastadoCLP, cfg))}</td>${cc.moneda !== "CLP" ? `<td class="num">${m(r.gastado, cc.moneda)}</td>` : ""}<td></td></tr></tfoot>
      </table></div>${cerrado ? "" : '<p class="note">Haz clic en un gasto para corregirlo o eliminarlo.</p>'}`
      : `<p class="empty">Aún no hay gastos.${cerrado ? "" : " Usa “Agregar gasto” para registrar facturas, boletas, horas o viáticos."}</p>`}
    </section>`;
}
function textoFin(cc, r) {
  const fs = state.fin.facturas.filter((f) => f.centroId === cc.id);
  if (!fs.length) return "Aún sin facturas: prepáralas desde los estados de pago";
  const x = resumenCentroFin(cc, state.fin.facturas, state.fin.pagos, { hoy: state.hoy, gastadoCLP: r.gastadoCLP });
  return `Facturado ${fmtCLP(x.facturado, cfg)} (${Math.round(x.pctFacturado)} %) · cobrado ${fmtCLP(x.cobrado, cfg)}${x.vencido ? ` · vencido ${fmtCLP(x.vencido, cfg)}` : ""}`;
}
// Finanzas: si quien entra es administrador o tiene acceso a finanzas, trae las facturas para el enlace de la ficha.
// No detiene la pantalla y, sin acceso o sin listas, no muestra nada.
// Cartera de proveedores (/proveedores/, sitio de administración): sólo para sugerir el proveedor y su RUT al
// registrar un gasto. Sin la lista o sin acceso, el campo queda como texto libre.
const proveedorPorNombre = (n) => { const k = normNombre(n); return k ? state.proveedores.find((p) => normNombre(p.nombre) === k) || null : null; };
async function cargarProveedores() {
  try {
    const m = await import("/proveedores/datos.js");
    let store;
    if (DEMO) { const { datosDemo: provDemo } = await import("/proveedores/demo.js"); store = new m.MockProveedoresStore(provDemo(state.hoy)); }
    else store = new m.ProveedoresStore((u, o) => state.api(u, o), m.proveedoresConfig());
    if ((await store.estado()).proveedores === "ok") state.proveedores = await store.proveedores();
  } catch (e) { console.info("Cartera de proveedores no disponible", e); }
}
async function cargarFinanzas() {
  try {
    const fin = DEMO ? new MockFinanzasStore(finDemo(state.hoy)) : new FinanzasStore((u, o) => state.api(u, o), finConfig());
    const estado = await fin.estado();
    if (estado.config !== "ok") return;
    const conf = await fin.config();
    if (!puedeFinanzas(state.me, conf)) return;
    const [facturas, pagos] = await Promise.all([estado.facturas === "ok" ? fin.facturas() : [], estado.pagos === "ok" ? fin.pagos() : []]);
    state.fin = { facturas, pagos };
    refrescarSinSalto();
  } catch (e) { console.info("Finanzas no disponible", e); }
}
async function exportarGastos(cc) {
  const gastos = state.gastos.filter((g) => g.centroId === cc.id).sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
  const filas = [["Fecha", "Categoría", "Descripción", "Proveedor", "RUT proveedor", "Documento", "Moneda", "Monto", "Valor de la moneda ($)", "Pesos", `Monto en ${cc.moneda}`, "Registrado por", "Respaldo"],
    ...gastos.map((g) => [fechaNum(g.fecha), g.categoria, g.descripcion, g.proveedor || "", g.rutProveedor || g.documentoTributario?.rut || "", g.documento || "", g.moneda, g.monto, g.valorMoneda, g.montoCLP, g.montoCentro,
      g.registradoNombre || g.registradoPor || "", g.respaldo?.url || ""])];
  try { descargar(await libroExcel(filas, "Gastos"), `Gastos_${cc.codigo}.xlsx`); }
  catch (e) { banner("No se pudo exportar: " + e.message, true); }
}

// ---------- gasto ----------
// Al agregar un gasto se puede sacar una foto o subir el PDF/XML de la boleta o factura: se leen sus datos
// (lector.js) y sus ítems, que se pueden guardar como un gasto por ítem. Todo se revisa antes de guardar.
let gastoEditando = null;
const fmtNum = (n, dec = 0) => new Intl.NumberFormat("es-CL", { maximumFractionDigits: dec }).format(Number(n) || 0);
function abrirGasto(cc, g = null) {
  gastoEditando = { cc, g, doc: null, archivo: null, items: [], respaldoSubido: null };
  const d = g || { fecha: state.hoy, categoria: "Materiales", moneda: "CLP", monto: "", descripcion: "", proveedor: "", documento: "", rutProveedor: "" };
  $("dlgGastoT").textContent = g ? "Corregir gasto" : `Agregar gasto a ${cc.codigo}`;
  $("btnQuitarGasto").hidden = !g;
  const montoTxt = d.monto === "" ? "" : new Intl.NumberFormat("es-CL", { maximumFractionDigits: 4 }).format(d.monto);
  $("gastoBody").innerHTML = `
    ${g ? (g.itemDocumento ? `<p class="note">Ítem ${esc(g.itemDocumento)} de ${esc(g.documento || "un documento")}. Los demás ítems se corrigen por separado.</p>` : "") : `
    <div class="lector" id="lector">
      <div class="lector-acts">
        <label class="btn primary"><input type="file" accept="image/*" capture="environment" data-leer hidden>${ic("camera")} Sacar foto</label>
        <label class="btn"><input type="file" accept=".pdf,application/pdf,image/*,.xml,text/xml,application/xml" data-leer hidden>${ic("upload")} Subir PDF, foto o XML</label>
      </div>
      <p class="note" id="lectorMsg">¿Tienes la boleta o factura? Se leen sus datos y sus ítems para que sólo los revises. El XML de la factura electrónica es lo más exacto; una foto puede tener errores.</p>
      <div id="lectorRes" hidden></div>
    </div>`}
    <div class="g3">
      <label>Fecha del gasto<input type="date" name="fecha" value="${esc(d.fecha)}" max="${esc(state.hoy)}" required></label>
      <label id="lblCategoria">Categoría<select name="categoria">${opciones(CATEGORIAS_GASTO, d.categoria)}</select></label>
      <label>Documento<input name="documento" value="${esc(d.documento)}" placeholder="Factura 18233, boleta, OC…"></label>
      <label class="span2" id="lblDescripcion">Descripción<input name="descripcion" value="${esc(d.descripcion)}" placeholder="Qué se compró o pagó" required></label>
      <label>Proveedor<input name="proveedor" value="${esc(d.proveedor)}" placeholder="Interno, si es mano de obra propia" list="dlProveedores"></label>
      <label>RUT del proveedor<input name="rutProveedor" value="${esc(d.rutProveedor || "")}" placeholder="76.123.456-7" autocomplete="off"></label>
      <label>Moneda<select name="moneda">${opciones(MONEDAS_GASTO.map((x) => [x, cfg.monedas.find((y) => y.codigo === x)?.nombre || x]), d.moneda)}</select></label>
      <label id="lblMonto">Monto neto<input name="monto" value="${esc(montoTxt)}" inputmode="decimal" placeholder="0" required></label>
      <label id="lblValor">Valor del día ($)<input name="valorMoneda" inputmode="decimal" value="${esc(d.moneda !== "CLP" && d.valorMoneda ? d.valorMoneda : "")}"></label>
      <label id="lblValorCentro" hidden>Valor ${esc(nombreMoneda(cc.moneda))} del día ($)<input name="valorCentro" inputmode="decimal" value="${esc(d.valorCentro && cc.moneda !== "CLP" ? d.valorCentro : "")}"></label>
    </div>
    <datalist id="dlProveedores">${state.proveedores.map((p) => `<option value="${esc(p.nombre)}">${esc(p.rut)}</option>`).join("")}</datalist>
    <div id="itemsDoc" class="items-doc" hidden></div>
    <p class="equiv" id="equiv" aria-live="polite"></p>
    <label id="lblRespaldo">Respaldo (factura, boleta o foto, opcional)<input type="file" name="respaldo" accept=".pdf,image/*,.xlsx,.docx,.xml"></label>
    <p class="note" id="notaRespaldo" hidden></p>
    ${g?.respaldo?.url ? `<p class="note">Respaldo actual: <a href="${esc(g.respaldo.url)}" target="_blank" rel="noopener">${esc(g.respaldo.nombre || "ver")}</a>. Si eliges otro archivo, se reemplaza.</p>` : ""}
    <p class="note">Se sube a ${esc(carpetaProyecto(cc, cfg))}/${esc(cfg.centrosCosto.carpetaRespaldos)}/ del sitio de administración.</p>
    <p class="note err" id="gastoMsg" role="status"></p>`;
  const f = $("formGasto");
  const separando = () => gastoEditando.items.length > 0 && gastoEditando.separar;
  const actualizar = () => {
    const mon = f.elements.moneda.value;
    if (separando()) f.elements.monto.value = fmtNum(sumaItems(), 4);
    $("lblValor").hidden = mon === "CLP";
    $("lblValor").firstChild.textContent = `Valor ${nombreMoneda(mon)} del ${fechaNum(f.elements.fecha.value)} ($)`;
    $("lblValorCentro").hidden = cc.moneda === "CLP" || cc.moneda === mon;
    $("lblValorCentro").firstChild.textContent = `Valor ${nombreMoneda(cc.moneda)} del ${fechaNum(f.elements.fecha.value)} ($)`;
    const x = convertirGasto({ moneda: mon, monto: num(f.elements.monto.value), valorMoneda: num(f.elements.valorMoneda.value) }, cc, num(f.elements.valorCentro.value), cfg);
    const partes = [];
    if (mon !== "CLP") partes.push(x.valorMoneda ? `= ${fmtCLP(x.montoCLP, cfg)}` : "falta el valor del día");
    if (cc.moneda !== "CLP" && cc.moneda !== mon) partes.push(x.valorCentro ? `= ${fmt(x.montoCentro, cc.moneda, cfg)} para ${cc.codigo}` : `falta el valor ${nombreMoneda(cc.moneda)}`);
    $("equiv").textContent = x.monto ? partes.join(" · ") : "";
    if (gastoEditando.items.length) pintarSuma();
  };
  gastoEditando.actualizar = actualizar;
  // Trae el valor del Banco Central del día del gasto (se puede corregir a mano).
  const traerValores = async () => {
    const fecha = f.elements.fecha.value || state.hoy, mon = f.elements.moneda.value, msg = $("gastoMsg");
    const pedir = async (moneda, input) => {
      if (moneda === "CLP") return;
      input.placeholder = "Buscando…";
      const v = await state.tc.valor(moneda, fecha);
      input.placeholder = v ? "" : "Escríbelo";
      if (v) { input.value = new Intl.NumberFormat("es-CL", { minimumFractionDigits: 2, maximumFractionDigits: 2 }).format(v.valor); input.dataset.fuente = `${v.fuente} ${fechaNum(v.fecha)}`; }
      else { input.value = ""; input.dataset.fuente = "manual"; msg.className = "note err"; msg.textContent = `No pude leer el valor ${nombreMoneda(moneda)} del ${fechaNum(fecha)}. Escríbelo a mano.`; }
    };
    msg.textContent = "";
    await Promise.all([pedir(mon, f.elements.valorMoneda), cc.moneda !== mon ? pedir(cc.moneda, f.elements.valorCentro) : null]);
    actualizar();
  };
  gastoEditando.traerValores = traerValores;
  f.oninput = (e) => {
    if (e.target.name === "valorMoneda" || e.target.name === "valorCentro") e.target.dataset.fuente = "manual";
    // Proveedor de la Cartera de proveedores: completa su RUT (así el gasto aparece en su historial de compras).
    if (e.target.name === "proveedor") { const p = proveedorPorNombre(e.target.value); if (p?.rut && !f.elements.rutProveedor.value.trim()) f.elements.rutProveedor.value = p.rut; }
    const fila = e.target.closest("tr[data-item]");
    if (fila) { const it = gastoEditando.items[Number(fila.dataset.item)]; if (it) it[e.target.dataset.campo] = e.target.dataset.campo === "monto" ? num(e.target.value) : e.target.value; }
    actualizar();
  };
  f.onchange = (e) => {
    if (e.target.matches("[data-leer]")) { const file = e.target.files[0]; e.target.value = ""; if (file) leerDocumento(file); return; }
    if (e.target.name === "fecha" || e.target.name === "moneda") traerValores();
    if (e.target.id === "separar") { gastoEditando.separar = e.target.checked; pintarItems(); }
    if (e.target.name === "respaldo" && e.target.files[0] && gastoEditando.archivo) { gastoEditando.archivo = null; $("notaRespaldo").hidden = true; }
  };
  f.onclick = (e) => {
    const t = e.target;
    const quitar = t.closest("[data-quitar-item]");
    if (quitar) { gastoEditando.items.splice(Number(quitar.dataset.quitarItem), 1); pintarItems(); return; }
    if (t.closest("#btnAddItem")) { gastoEditando.separar = true; gastoEditando.items.push({ descripcion: "", categoria: f.elements.categoria.value, monto: 0 }); pintarItems(); $("itemsDoc").querySelector("tbody tr:last-child input")?.focus(); return; }
    if (t.closest("#btnAjuste")) { const dif = Number(t.closest("#btnAjuste").dataset.dif); gastoEditando.items.push({ descripcion: dif < 0 ? "Descuento" : "Ajuste (diferencia con el documento)", categoria: f.elements.categoria.value, monto: dif }); pintarItems(); }
  };
  f.onsubmit = (ev) => { ev.preventDefault(); guardarGasto(); };
  if (!g) traerValores(); else actualizar();
  $("dlgGasto").showModal();
  if (g) f.elements.descripcion.focus();
}

const sumaItems = () => gastoEditando.items.reduce((s, it) => s + (Number(it.monto) || 0), 0);

// Lee la foto, PDF o XML y prellena el formulario con lo encontrado.
async function leerDocumento(file) {
  const f = $("formGasto"), msg = $("lectorMsg"), res = $("lectorRes"), cc = gastoEditando.cc;
  const botones = f.querySelectorAll("[data-leer]");
  botones.forEach((b) => { b.disabled = true; b.parentElement.classList.add("disabled"); });
  msg.className = "note"; res.hidden = true;
  const progreso = (t) => { msg.innerHTML = `<span class="girando">${ic("spinner")}</span> ${esc(t)}`; };
  progreso("Leyendo…");
  try {
    const { leerArchivo } = await import("./lector-archivos.js?v=1");
    const doc = await leerArchivo(file, { rutPropio: cfg.empresa?.rut || "", progreso });
    gastoEditando.doc = doc;
    gastoEditando.archivo = file;
    // Formulario
    if (doc.fecha && doc.fecha <= state.hoy) f.elements.fecha.value = doc.fecha;
    const documento = textoDocumento(doc); if (documento) f.elements.documento.value = documento;
    if (doc.proveedor) f.elements.proveedor.value = doc.proveedor;
    if (doc.rut) f.elements.rutProveedor.value = doc.rut;
    f.elements.moneda.value = "CLP";
    const porDefecto = f.elements.categoria.value;
    gastoEditando.items = doc.items.map((it) => ({ descripcion: it.descripcion, categoria: adivinarCategoria(it.descripcion, porDefecto), monto: Math.round(it.monto * 100) / 100, cantidad: it.cantidad, precio: it.precio }));
    // Categoría general: la más repetida entre los ítems.
    const cuenta = {}; gastoEditando.items.forEach((it) => { cuenta[it.categoria] = (cuenta[it.categoria] || 0) + Math.abs(it.monto); });
    const masUsada = Object.entries(cuenta).sort((a, b) => b[1] - a[1])[0]?.[0]; if (masUsada) f.elements.categoria.value = masUsada;
    gastoEditando.separar = gastoEditando.items.length > 1;
    const monto = montoGasto(doc);
    f.elements.monto.value = monto ? fmtNum(monto, 2) : "";
    f.elements.descripcion.value = gastoEditando.items.map((it) => it.descripcion).join(", ").slice(0, 250) || [documento, doc.proveedor].filter(Boolean).join(" · ");
    // Resumen de lo leído
    const repetido = documentoRepetido(doc, state.gastos);
    const ccRep = repetido ? state.centros.find((c) => c.id === repetido.centroId) : null;
    const fuente = { xml: "del XML (datos exactos)", pdf: "del texto del PDF", ocr: "de la foto (revisa los números)" }[doc.fuente] || "";
    const dato = (t, v) => (v ? `<span><span class="muted">${esc(t)}</span> ${esc(v)}</span>` : "");
    res.innerHTML = `
      <div class="leido">
        <b>${esc(documento || "Documento")} ${doc.proveedor ? `· ${esc(doc.proveedor)}` : ""}</b>
        <div class="leido-datos">${dato("RUT", doc.rut + (doc.rut && !doc.rutValido ? " (revisar)" : ""))}${dato("Fecha", doc.fecha ? fechaNum(doc.fecha) : "")}${dato("Neto", doc.neto ? fmtCLP(doc.neto, cfg) : "")}${dato("Exento", doc.exento ? fmtCLP(doc.exento, cfg) : "")}${dato("IVA", doc.iva ? fmtCLP(doc.iva, cfg) : "")}${dato("Total", doc.total ? fmtCLP(doc.total, cfg) : "")}</div>
        <p class="note">Leído ${esc(fuente)}. Se registra el monto ${esc(etiquetaMonto(doc))}. El archivo queda como respaldo.</p>
        ${repetido ? `<p class="note err">Ojo: ${esc(documento)} de este proveedor ya está registrado${ccRep ? ` en ${esc(ccRep.codigo)}` : ""} (${esc(fechaNum(repetido.fecha))}, “${esc(repetido.descripcion)}”).</p>` : ""}
        ${doc.avisos.length ? `<ul class="avisos">${doc.avisos.map((a) => `<li>${esc(a)}</li>`).join("")}</ul>` : ""}
      </div>`;
    res.hidden = false;
    msg.innerHTML = `${ic("check")} Listo. Revisa los datos${gastoEditando.items.length ? " y los ítems" : ""} y guarda.`;
    $("notaRespaldo").hidden = false; $("notaRespaldo").textContent = `Respaldo: ${file.name} (se sube al guardar).`;
    pintarItems();
    if (doc.fecha && doc.fecha <= state.hoy) await gastoEditando.traerValores(); else gastoEditando.actualizar();
    if (doc.fecha > state.hoy) { $("gastoMsg").className = "note err"; $("gastoMsg").textContent = `La fecha leída (${fechaNum(doc.fecha)}) es futura; revisa la fecha.`; }
  } catch (e) {
    console.error(e);
    msg.className = "note err";
    msg.textContent = `No pude leer el documento: ${e.message}. Puedes llenar los datos a mano; el archivo igual se puede adjuntar abajo.`;
  } finally { botones.forEach((b) => { b.disabled = false; b.parentElement.classList.remove("disabled"); }); }
}

// Tabla de ítems: cada fila será un gasto (descripción, categoría y monto editables).
function pintarItems() {
  const box = $("itemsDoc"), f = $("formGasto"), items = gastoEditando.items;
  const sep = items.length > 0 && gastoEditando.separar;
  if (!items.length && !gastoEditando.doc) { box.hidden = true; return; }
  box.hidden = false;
  box.innerHTML = `
    <div class="items-head"><h3>Ítems del documento <span class="muted">(${items.length})</span></h3><span class="grow"></span>
      <label class="check"><input type="checkbox" id="separar"${sep ? " checked" : ""}> Un gasto por ítem</label></div>
    ${sep ? `<div class="items-tabla">
      <table class="items"><thead><tr><th>Descripción</th><th>Categoría</th><th class="num">Monto</th><th><span class="sr">Quitar</span></th></tr></thead>
      <tbody>${items.map((it, i) => `<tr data-item="${i}">
        <td data-label="Descripción"><input data-campo="descripcion" value="${esc(it.descripcion)}" aria-label="Descripción del ítem ${i + 1}">${it.cantidad && it.cantidad !== 1 ? `<span class="muted cant">${esc(fmtNum(it.cantidad, 3))} × ${esc(fmtNum(it.precio, 2))}</span>` : ""}</td>
        <td data-label="Categoría"><select data-campo="categoria" aria-label="Categoría del ítem ${i + 1}">${opciones(CATEGORIAS_GASTO, it.categoria)}</select></td>
        <td data-label="Monto" class="num"><input data-campo="monto" inputmode="decimal" value="${esc(fmtNum(it.monto, 2))}" aria-label="Monto del ítem ${i + 1}"></td>
        <td><button type="button" class="icon-btn" data-quitar-item="${i}" aria-label="Quitar ítem ${i + 1}" title="Quitar">${ic("trash")}</button></td></tr>`).join("")}</tbody>
      </table></div>
      <div class="items-pie"><button type="button" class="btn sm" id="btnAddItem">${ic("plus")} Agregar ítem</button><span id="itemsSuma" class="items-suma"></span></div>`
    : `<p class="note">${items.length ? "Se guarda un solo gasto por el monto del documento." : "No encontré ítems en el documento: se guarda un solo gasto."} ${items.length ? "" : '<button type="button" class="btn sm" id="btnAddItem">Separar a mano</button>'}</p>`}`;
  // Con ítems separados, la descripción y la categoría las pone cada ítem y el monto es su suma.
  $("lblDescripcion").hidden = sep; f.elements.descripcion.required = !sep;
  $("lblCategoria").hidden = sep;
  f.elements.monto.readOnly = sep;
  $("lblMonto").firstChild.textContent = sep ? "Monto total (suma de ítems)" : "Monto neto";
  f.querySelector("[type=submit]").textContent = sep && items.length > 1 ? `Guardar ${items.length} gastos` : "Guardar gasto";
  if (!sep && gastoEditando.doc) { const m0 = montoGasto(gastoEditando.doc); if (m0 && !f.elements.monto.value) f.elements.monto.value = fmtNum(m0, 2); }
  gastoEditando.actualizar();
}
function pintarSuma() {
  const el = $("itemsSuma"); if (!el) return;
  const doc = gastoEditando.doc, suma = sumaItems(), esperado = doc ? montoGasto(doc) : 0;
  const dif = Math.round((esperado - suma) * 100) / 100;
  el.innerHTML = `Suma ${esc(fmtCLP(suma, cfg))}` + (esperado ? (Math.abs(dif) < 1 ? ` · ${ic("check")} cuadra con el documento`
    : ` · <span class="err">diferencia ${esc(fmtCLP(dif, cfg))} con el documento (${esc(fmtCLP(esperado, cfg))})</span> <button type="button" class="btn sm" id="btnAjuste" data-dif="${dif}">Agregar la diferencia</button>`) : "");
}

async function guardarGasto() {
  const { cc, g } = gastoEditando, f = $("formGasto"), msg = $("gastoMsg"), btn = f.querySelector("[type=submit]");
  msg.textContent = "";
  try {
    const mon = f.elements.moneda.value;
    const fuente = [mon !== "CLP" ? f.elements.valorMoneda.dataset.fuente : "", cc.moneda !== "CLP" && cc.moneda !== mon ? f.elements.valorCentro.dataset.fuente : ""].filter(Boolean)[0] || g?.fuenteCambio || "";
    const doc = gastoEditando.doc;
    const comun = { centroId: cc.id, centro: cc.codigo, fecha: f.elements.fecha.value, proveedor: f.elements.proveedor.value.trim(), documento: f.elements.documento.value.trim(),
      proveedorId: proveedorPorNombre(f.elements.proveedor.value)?.id || "",
      rutProveedor: normalizarRut(f.elements.rutProveedor.value) || f.elements.rutProveedor.value.trim(), moneda: mon, valorMoneda: num(f.elements.valorMoneda.value), fuenteCambio: fuente };
    if (doc) comun.documentoTributario = { tipo: doc.tipo, codigoTipo: doc.codigoTipo, folio: doc.folio, rut: comun.rutProveedor || doc.rut, fecha: doc.fecha,
      neto: doc.neto, exento: doc.exento, iva: doc.iva, total: doc.total, leidoDe: doc.fuente };
    const separar = !g && gastoEditando.items.length > 0 && gastoEditando.separar;
    const grupo = separar ? `doc-${Date.now().toString(36)}` : "";
    const brutos = separar
      ? gastosDeDocumento(comun, gastoEditando.items, { separar: true, grupo })
      : [{ ...(g || {}), ...comun, descripcion: f.elements.descripcion.value, categoria: f.elements.categoria.value, monto: num(f.elements.monto.value) }];
    if (!brutos.length) throw new Error("No hay ítems con descripción y monto.");
    const lista = brutos.map((x) => validarGasto(convertirGasto(x, cc, num(f.elements.valorCentro.value), cfg)));
    const marca = !g ? { registradoPor: state.me.email, registradoNombre: state.me.name } : { modificadoPor: state.me.email, modificado: new Date().toISOString() };
    btn.disabled = true;
    // Respaldo: se sube una vez y lo comparten todos los ítems.
    const archivo = f.elements.respaldo.files[0] || gastoEditando.archivo;
    if (archivo && !gastoEditando.respaldoSubido) {
      if (archivo.size > 50 * 1024 * 1024) throw new Error("El respaldo pesa más de 50 MB.");
      msg.className = "note"; msg.textContent = "Subiendo el respaldo…";
      const sub = await state.store.subirArchivo(rutaRespaldo(cc, lista[0].fecha, archivo.name, cfg), archivo);
      gastoEditando.respaldoSubido = { nombre: archivo.name, url: sub.webUrl };
    }
    let n = 0;
    for (const datos of lista) {
      if (gastoEditando.respaldoSubido) datos.respaldo = gastoEditando.respaldoSubido;
      Object.assign(datos, marca);
      msg.className = "note"; msg.textContent = lista.length > 1 ? `Guardando ${n + 1} de ${lista.length}…` : "Guardando…";
      try {
        const guardado = await state.store.guardarGasto(datos);
        state.gastos = state.gastos.filter((x) => x.id !== guardado.id).concat(guardado);
        n++;
        // Si algo falla a mitad, los ítems ya guardados no se repiten al reintentar.
        if (separar) { const i = gastoEditando.items.findIndex((it) => String(it.descripcion).trim() === datos.descripcion && Number(it.monto) === datos.monto); if (i >= 0) gastoEditando.items.splice(i, 1); }
      } catch (e) {
        if (n) { pintarItems(); render(); throw new Error(`Se guardaron ${n} de ${lista.length} gastos; los que quedan en la lista no: ${e.message}`); }
        throw e;
      }
    }
    $("dlgGasto").close(); render();
    toast(g ? "Gasto corregido." : n > 1 ? `${n} gastos agregados a ${cc.codigo}.` : `Gasto agregado a ${cc.codigo}.`);
  } catch (e) { msg.className = "note err"; msg.textContent = e.message; }
  finally { btn.disabled = false; }
}
async function quitarGasto() {
  const { cc, g } = gastoEditando;
  if (!g || !confirm(`¿Eliminar el gasto "${g.descripcion}" de ${cc.codigo}? El respaldo se conserva en la carpeta.`)) return;
  try { await state.store.quitarGasto(g.id); state.gastos = state.gastos.filter((x) => x.id !== g.id); $("dlgGasto").close(); render(); toast("Gasto eliminado."); }
  catch (e) { $("gastoMsg").className = "note err"; $("gastoMsg").textContent = e.message; }
}

// ---------- datos del centro ----------
function abrirCentro(cc) {
  const usuarios = [...new Map([...state.usuarios.map((u) => [u.correo, u.nombre]), ...(cc.jefe ? [[cc.jefe, jefeDe(cc)]] : [])])].sort((a, b) => String(a[1]).localeCompare(String(b[1]), "es"));
  $("centroBody").innerHTML = `
    <p class="note">${esc(cc.codigo)} · ${esc(cc.nombre)} · ${esc(cc.clienteNombre)}. El código y la moneda (${esc(cc.moneda)}) vienen de la oferta y no se cambian aquí.</p>
    <div class="g2">
      <label>Jefe de proyecto<select name="jefe">${opciones(usuarios, cc.jefe, "—")}</select></label>
      <label>N° orden de compra del cliente<input name="oc" value="${esc(cc.oc || "")}" placeholder="OC 4500…"></label>
      <label>Monto adjudicado neto (${esc(cc.moneda)})<input name="monto" value="${esc(cc.monto)}" inputmode="decimal" required></label>
      <label>Fecha de inicio<input type="date" name="inicio" value="${esc(cc.fechaInicio || "")}"></label>
    </div>
    <p class="note err" id="centroMsg" role="status"></p>`;
  const f = $("formCentro");
  f.onsubmit = async (ev) => {
    ev.preventDefault();
    const msg = $("centroMsg"), btn = f.querySelector("[type=submit]");
    try {
      const monto = num(f.elements.monto.value);
      if (!(monto > 0)) throw new Error("El monto adjudicado debe ser mayor que cero.");
      btn.disabled = true;
      await guardarCentro({ ...cc, jefe: f.elements.jefe.value, jefeNombre: f.elements.jefe.value ? nombreDe(f.elements.jefe.value) : "", oc: f.elements.oc.value.trim(), monto, fechaInicio: f.elements.inicio.value });
      $("dlgCentro").close(); render(); toast("Datos guardados.");
    } catch (e) { msg.textContent = e.message; }
    finally { btn.disabled = false; }
  };
  $("dlgCentro").showModal();
}
async function guardarCentro(cc) {
  const g = await state.store.guardarCentro(cc);
  state.centros = state.centros.map((x) => (x.id === g.id ? g : x));
  return g;
}
async function cerrarReabrir(cc) {
  const cerrar = cc.estado !== ESTADOS_CC.CERRADO;
  if (cerrar && !confirm(`¿Cerrar ${cc.codigo}? Queda con su utilidad final y no se le pueden agregar gastos (se puede reabrir).`)) return;
  try {
    await guardarCentro({ ...cc, estado: cerrar ? ESTADOS_CC.CERRADO : ESTADOS_CC.ACTIVO, fechaCierre: cerrar ? state.hoy : "" });
    render(); toast(cerrar ? `${cc.codigo} cerrado.` : `${cc.codigo} reabierto.`);
  } catch (e) { banner("No se pudo guardar: " + e.message, true); }
}
async function crearCarpeta(cc, btn) {
  btn.disabled = true;
  try {
    const c = await state.store.crearCarpeta(carpetaProyecto(cc, cfg));
    await guardarCentro({ ...cc, proyecto: { ...(cc.proyecto || {}), carpetaUrl: c.webUrl } });
    render(); toast("Carpeta creada.");
  } catch (e) { btn.disabled = false; banner("No se pudo crear la carpeta: " + e.message, true); }
}

// ---------- inicio ----------
function renderSetup(estado) {
  const partes = [];
  const migrando = !!state.migracion; // mientras falte copiar, el aviso de copia reemplaza a los de "falta la lista"
  if (estado.centros === "missing" && !migrando) partes.push(`<div class="setup-row">Aún no existe la lista de centros de costo. Se crea en <a href="/cotizaciones/">Cotizaciones</a> (botón "Crear listas") y se llena al marcar ofertas como Ganadas.</div>`);
  if (estado.gastos === "missing" && !migrando) partes.push(`<div class="setup-row"><div><b>Primera vez: falta la lista de gastos.</b> Se crea <b>${esc(cfg.listas.gastos)}</b> en ${esc(state.store.location)} (hace falta ser propietario del sitio).</div>
      <button class="btn primary" type="button" data-setup="gastos">Crear lista</button></div>`);
  for (const x of state.store.columnasFaltan()) partes.push(`<div class="setup-row err">A la lista <b>${esc(x.lista)}</b> le faltan columnas (${x.columnas.map(esc).join(", ")}) y no pude crearlas. Un propietario del sitio debe entrar a esta página para que se creen solas.</div>`);
  // Cotizaciones sólo da el enlace a la oferta: quien no tiene acceso a Cotizaciones (lista protegida) no ve un error.
  for (const k of ["centros", "gastos", "cotizaciones"]) if (estado[k] === "error" && !(migrando && k !== "cotizaciones") && !(k === "cotizaciones" && state.me?.role !== "Administrador")) partes.push(`<div class="setup-row err">No se pudo leer la lista ${esc(cfg.listas[k])}: ${esc(state.store.error(k))}</div>`);
  if (state.migracion) {
    const m = state.migracion;
    partes.push(`<div class="setup-row"><div><b>Los centros de costo ahora se guardan en el sitio de administración</b> (${esc(state.store.location)}), que es más privado.
      En el sitio anterior (${esc(m.sitioAnterior)}) quedan ${m.centros} centro${m.centros === 1 ? "" : "s"} y ${m.gastos} gasto${m.gastos === 1 ? "" : "s"} sin copiar.
      Se copian con sus facturas y no se borra nada allá.<span id="migProg" class="muted"></span></div>
      <button class="btn primary" type="button" data-setup="migrar">Copiar a Administración</button></div>`);
  }
  $("setup").innerHTML = partes.join(""); $("setup").hidden = !partes.length;
}
async function migrar(b) {
  if (!confirm("¿Copiar los centros de costo, gastos y facturas del sitio Cotizaciones al sitio de administración? No se borra nada en el sitio anterior.")) { b.disabled = false; return; }
  const prog = (t) => { const x = $("migProg"); if (x) x.textContent = " " + t; };
  try {
    const r = await state.store.migrar(prog);
    state.migracion = await state.store.pendientesMigracion();
    const estado = await state.store.estado();
    renderSetup(estado);
    const [centros, gastos] = await Promise.all([state.store.centros(), state.store.gastos()]);
    Object.assign(state, { centros, gastos, cots: await state.store.cotizaciones().catch(() => state.cots) });
    render();
    toast(`Copiados ${r.centros} centros, ${r.gastos} gastos y ${r.archivos} facturas.`);
    if (r.errores.length) banner("Copiado con avisos: " + r.errores.join(" · "), true);
  } catch (e) { b.disabled = false; prog(""); banner("No se pudo copiar: " + e.message, true); }
}
async function cargarValoresHoy() {
  const monedas = [...new Set(state.centros.map((c) => c.moneda))].filter((x) => x && x !== "CLP");
  await Promise.all(monedas.map(async (mo) => { const v = await state.tc.valor(mo, state.hoy); if (v) state.hoyTC[mo] = v; }));
}

function wire() {
  document.querySelectorAll("dialog").forEach((dl) => dl.addEventListener("click", (e) => { if (e.target.closest("[data-close]")) dl.close(); }));
  const v = $("view");
  v.addEventListener("input", (e) => {
    if (e.target.id !== "fQ") return;
    state.filtro.q = e.target.value; const pos = e.target.selectionStart;
    v.innerHTML = vistaLista(); const q = $("fQ"); q.focus(); q.setSelectionRange(pos, pos);
  });
  v.addEventListener("change", (e) => {
    const k = { fCliente: "cliente", fJefe: "jefe" }[e.target.id];
    if (k) { state.filtro[k] = e.target.value; v.innerHTML = vistaLista(); }
  });
  v.addEventListener("click", (e) => {
    const t = e.target, { id } = ruta(), cc = state.centros.find((c) => c.id === id);
    const s = t.closest("#segEstado [data-estado]"); if (s) { state.filtro.estado = s.dataset.estado; v.innerHTML = vistaLista(); return; }
    const tr = t.closest("tr[data-href]"); if (tr && !t.closest("a")) { location.hash = tr.dataset.href; return; }
    if (t.closest("#btnExcel")) exportarLista();
    if (!cc) return;
    const fg = t.closest("tr[data-gasto]"); if (fg && !t.closest("a")) abrirGasto(cc, state.gastos.find((g) => g.id === fg.dataset.gasto));
    if (t.closest("#btnGasto")) abrirGasto(cc);
    if (t.closest("#btnEditarCentro")) abrirCentro(cc);
    if (t.closest("#btnCerrar")) cerrarReabrir(cc);
    if (t.closest("#btnExcelGastos")) exportarGastos(cc);
    const bc = t.closest("#btnCarpeta"); if (bc) crearCarpeta(cc, bc);
  });
  $("btnQuitarGasto").addEventListener("click", quitarGasto);
  $("setup").addEventListener("click", async (e) => {
    const b = e.target.closest("[data-setup]"); if (!b) return;
    b.disabled = true;
    if (b.dataset.setup === "migrar") return migrar(b);
    try { await state.store.crearListaGastos(); renderSetup(await state.store.estado()); toast("Lista creada."); }
    catch (err) { b.disabled = false; banner("No se pudo crear la lista: " + err.message, true); }
  });
}

async function main() {
  wire();
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  if (!acc) { $("sub").textContent = "Inicia sesión"; await auth.login(); return; }
  if (DEMO) {
    const como = P.get("como");
    const u = DEMO_USERS.find((x) => como && x.correo.startsWith(como)) || DEMO_USERS[0];
    state.account = { email: u.correo, name: u.nombre };
    state.roles = new MockRoleRegistry(DEMO_USERS);
    state.store = new MockCentrosStore(datosDemo(state.hoy));
    state.tc = new TipoCambioDemo(VALORES_DEMO);
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint.");
  } else {
    const g = new GraphLibrary(auth), api = (u, o) => g.api(u, o);
    state.api = api;
    state.account = { email: acc.username, name: acc.name };
    state.roles = new RoleRegistry(api);
    state.store = new CentrosStore(api, cfg);
    state.tc = new TipoCambio({ fuente: cfg.centrosCosto.tipoCambio.fuente });
  }
  $("userName").textContent = state.account.name || state.account.email;
  $("sub").textContent = "Cargando…";
  const [who, estado] = await Promise.all([state.roles.whoAmI(state.account).catch(() => null), state.store.estado()]);
  state.me = { email: state.account.email, name: who?.user?.name || state.account.name || state.account.email, role: who?.user?.role };
  state.usuarios = (who?.users || []).map((u) => ({ correo: normEmail(u.correo), nombre: u.nombre || u.correo }));
  // Sólo jefes de proyecto y administradores (pedido de Fabian, 2026-12-03). Sin rol leído, no se muestra nada.
  if (!puedeCentrosCosto(state.me)) {
    $("sub").textContent = "Sin acceso";
    $("view").innerHTML = `<div class="empty">Centros de costo es sólo para jefes de proyecto y administradores.
      ${who ? "" : "No se pudo leer tu rol; revisa la conexión y vuelve a intentar. "}<a href="/plataforma/">Volver al portal</a></div>`;
    return;
  }
  // Sólo un administrador ve (y puede usar) el aviso para copiar los datos del sitio anterior.
  if (state.me.role === "Administrador") state.migracion = await state.store.pendientesMigracion();
  renderSetup(estado);
  // Jefes de proyecto y administradores ven la utilidad y registran gastos.
  try {
    const [centros, cots, gastos] = await Promise.all([
      estado.centros === "ok" ? state.store.centros() : [],
      estado.cotizaciones === "ok" ? state.store.cotizaciones().catch(() => []) : [],
      estado.gastos === "ok" ? state.store.gastos() : [],
    ]);
    Object.assign(state, { centros, cots, gastos });
  } catch (e) { banner("No se pudieron leer los centros de costo: " + e.message, true); }
  $("sub").textContent = `${state.centros.filter((c) => (c.estado || ESTADOS_CC.ACTIVO) === ESTADOS_CC.ACTIVO).length} proyectos en curso`;
  // El tipo de cambio (mindicador.cl, otro servidor) ya no detiene la pantalla: se muestra todo y luego se
  // completan las equivalencias en pesos.
  state.tcCargando = true;
  render();
  cargarFinanzas();
  cargarProveedores();
  await cargarValoresHoy();
  state.tcCargando = false;
  refrescarSinSalto();
}
// Vuelve a dibujar la vista actual sin mover la página ni quitar el cursor del buscador.
function refrescarSinSalto() {
  if (document.querySelector("dialog[open]") || $("view").contains(document.activeElement)) return;
  const y = window.scrollY;
  render();
  window.scrollTo(0, y);
}

main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
