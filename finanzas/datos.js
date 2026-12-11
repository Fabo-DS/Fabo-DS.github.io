// Finanzas: facturas emitidas a clientes por cada centro de costo, pagos confirmados a mano y avisos de vencimiento.
//
// Parte pura (se prueba con `node --test finanzas/tests/*.test.mjs`):
//   ESTADOS_FACT, finConfig, vencimientoFactura, montosFactura, estadoFactura, facturasDesdeEstadosPago, validarFactura,
//   validarPago, resumenCobranza, resumenCentroFin, deudaPorCliente, facturadoPorMes, diasCobro, tocaAviso, avisosDelDia, pendientes, correoResumen, puedeFinanzas,
//   normalizarCorreos, facturaACampos, pagoACampos, configACampos.
// Parte SharePoint:
//   FinanzasStore: FacturasCC, PagosCC y ConfigFinanzas en el sitio de ADMINISTRACIÓN (regla de CLAUDE.md: datos de
//   dinero en el sitio más privado; la ruta sale de window.ABSOLUTE_SITIO_ADMIN, sin respaldo en otro sitio).
//   Los centros de costo, gastos y cotizaciones se leen con CentrosStore (/centros-costo/datos.js).
//   MockFinanzasStore (modo ?demo=1)
//
// Reglas acordadas con Ignacio (2026-12-02):
//   - Las facturas salen de los Estados de Pago de la oferta ganada (columna Pago % de sus hitos). Si la oferta no
//     tiene estados de pago, se factura el proyecto completo en una sola factura.
//   - Un pago lo confirma a mano el administrador (o finanzas) al verlo en el banco. El estado de la factura se
//     calcula: saldo cero = Pagada; con saldo y fecha pasada = Vencida (automático) y se avisa por correo.
//   - Los avisos salen desde el correo de finanzas con un flujo diario de Power Automate (AVISOS-POWER-AUTOMATE.md),
//     que sigue las mismas reglas que tocaAviso/avisosDelDia.
//   - Sólo los administradores y las personas con acceso a finanzas (lista en ConfigFinanzas) ven el módulo.

import { Lista, sitioAdmin, sumarDias, diasEntre, hoyISO, vencimiento, calcular, ESTADOS as ESTADOS_COT, fmtMonto } from "../cotizaciones/datos.js";

export const ESTADOS_FACT = {
  POR_EMITIR: "Por emitir", EMITIDA: "Emitida", PARCIAL: "Pago parcial", VENCIDA: "Vencida", PAGADA: "Pagada", ANULADA: "Anulada",
};
export const ESTADO_FACT_LIST = Object.values(ESTADOS_FACT);

export const FIN_DEFAULTS = {
  listas: { facturas: "FacturasCC", pagos: "PagosCC", config: "ConfigFinanzas" },
  plazoPagoDias: 30,
  avisos: { diasAntes: 3, repetirCadaDias: 7 },
  medios: ["Transferencia", "Cheque", "Vale vista", "Depósito", "Factoring", "Otro"],
  carpetaFacturas: "Facturas emitidas",
  carpetaPagos: "Pagos",
  iva: 19,
};
export function finConfig() {
  const w = (typeof window !== "undefined" && window.ABSOLUTE_FINANZAS) || {};
  const iva = (typeof window !== "undefined" && window.ABSOLUTE_COTIZACIONES?.iva) ?? FIN_DEFAULTS.iva;
  return { ...FIN_DEFAULTS, iva, ...w, sitio: sitioAdmin(), hostname: (typeof window !== "undefined" && window.ABSOLUTE_SITIO_ADMIN?.hostname) || "abscontrolcl.sharepoint.com",
    listas: { ...FIN_DEFAULTS.listas, ...(w.listas || {}) }, avisos: { ...FIN_DEFAULTS.avisos, ...(w.avisos || {}) } };
}

const r0 = (n) => Math.round(Number(n) || 0);
const redondear = (n, dec = 2) => Number(`${Math.round(Number(`${Number(n) || 0}e${dec}`))}e-${dec}`);
export const fmtCLP = (n) => fmtMonto(r0(n), "CLP");
export const normEmail = (s) => String(s || "").trim().toLowerCase();
// "a@x.cl; b@y.cl, c@z.cl" o lista → ["a@x.cl", "b@y.cl", "c@z.cl"], sin repetir. Lanza si alguno no es un correo.
export function normalizarCorreos(v) {
  const lista = (Array.isArray(v) ? v : String(v || "").split(/[;,\s]+/)).map(normEmail).filter(Boolean);
  for (const c of lista) if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(c)) throw new Error(`Correo no válido: ${c}`);
  return [...new Set(lista)];
}

// ---------- acceso ----------
// Sólo quienes estén en ConfigFinanzas.acceso (Ignacio, 2026-12-11: sólo Ignacio y Fabián; los demás administradores
// no entran). Mientras la lista esté vacía entran los administradores, para poder configurarla la primera vez.
export function puedeFinanzas(me, conf) {
  if (!me) return false;
  const acceso = (conf?.acceso || []).map(normEmail).filter(Boolean);
  if (!acceso.length) return me.role === "Administrador";
  return acceso.includes(normEmail(me.email));
}
// Cambiar quién tiene acceso: un administrador que tenga acceso a Finanzas.
export const puedeConfigurarAcceso = (me, conf) => me?.role === "Administrador" && puedeFinanzas(me, conf);

// ---------- montos y fechas ----------
export const vencimientoFactura = (fechaEmision, plazoDias = FIN_DEFAULTS.plazoPagoDias) => (fechaEmision ? sumarDias(fechaEmision, Number(plazoDias) || 0) : "");
// Factura del SII: siempre en pesos. neto en pesos → { neto, iva, total }.
export function montosFactura(neto, ivaPct = FIN_DEFAULTS.iva) {
  const n = r0(neto), iva = r0(n * (Number(ivaPct) || 0) / 100);
  return { neto: n, iva, total: n + iva };
}

const emitida = (f) => !!(f.folio && f.fechaEmision);
export const pagadoDe = (f, pagos = []) => r0(pagos.filter((p) => p.facturaId === f.id).reduce((s, p) => s + (Number(p.monto) || 0), 0));

// Estado de una factura a la fecha, con sus pagos.
//   { estado, pagado, saldo, vence, diasVencida (> 0 si venció), venceEn (días que faltan, 0 = hoy) }
//   retencion: lo que el mandante retiene según sus condiciones (f.retencion, en pesos). No es exigible al vencimiento:
//   el saldo es total − pagado − retención, y la retención queda "por cobrar" hasta que se registre su devolución
//   como un pago más (entonces baja sola a cero).
export const retencionDe = (f) => Math.max(0, r0(f.retencion));
export function estadoFactura(f, pagos = [], hoy = hoyISO()) {
  const pagado = pagadoDe(f, pagos);
  if (f.anulada) return { estado: ESTADOS_FACT.ANULADA, pagado, saldo: 0, retencion: 0, vence: f.fechaVencimiento || "", diasVencida: 0, venceEn: null };
  if (!emitida(f)) return { estado: ESTADOS_FACT.POR_EMITIR, pagado: 0, saldo: 0, retencion: 0, vence: "", diasVencida: 0, venceEn: null };
  const total = r0(f.total), pendiente = Math.max(0, total - pagado);
  const retencion = Math.min(retencionDe(f), pendiente), saldo = pendiente - retencion;
  const vence = f.fechaVencimiento || vencimientoFactura(f.fechaEmision, f.plazoDias);
  if (saldo <= 0) return { estado: ESTADOS_FACT.PAGADA, pagado, saldo: 0, retencion, vence, diasVencida: 0, venceEn: null };
  const d = diasEntre(vence, hoy);
  if (d > 0) return { estado: ESTADOS_FACT.VENCIDA, pagado, saldo, retencion, vence, diasVencida: d, venceEn: null, parcial: pagado > 0 };
  return { estado: pagado > 0 ? ESTADOS_FACT.PARCIAL : ESTADOS_FACT.EMITIDA, pagado, saldo, retencion, vence, diasVencida: 0, venceEn: -d };
}
export const textoEstado = (e) => e.estado === ESTADOS_FACT.VENCIDA ? `Vencida hace ${e.diasVencida} día${e.diasVencida === 1 ? "" : "s"}${e.parcial ? " (con abono)" : ""}`
  : e.venceEn === 0 ? `${e.estado} · vence hoy` : e.venceEn !== null && e.venceEn !== undefined && e.venceEn <= 7 ? `${e.estado} · vence en ${e.venceEn} día${e.venceEn === 1 ? "" : "s"}` : e.estado;

// ---------- estados de pago → facturas ----------
// Facturas "Por emitir" de un centro, una por cada estado de pago de la oferta ganada (hitos con Pago % > 0).
// Sin estados de pago: una sola por el proyecto completo. Montos netos en la moneda del centro, sobre lo adjudicado.
export function facturasDesdeEstadosPago(cc, cot = null) {
  const adj = Number(cc.monto) || 0, dec = cc.moneda === "CLP" ? 0 : 2;
  const eps = (cot?.hitos || []).filter((h) => Number(h.pago) > 0);
  const base = { centroId: cc.id, centro: cc.codigo, centroNombre: cc.nombre || "", cliente: cc.clienteNombre || "", moneda: cc.moneda, jefe: cc.jefe || "" };
  if (!eps.length) return [{ ...base, numeroEP: 0, estadoPago: "Proyecto completo", porcentaje: 100, netoCentro: redondear(adj, dec) }];
  return eps.map((h, i) => ({ ...base, numeroEP: i + 1, estadoPago: String(h.nombre || `Estado de pago ${i + 1}`).trim(), porcentaje: Number(h.pago),
    netoCentro: redondear(adj * Number(h.pago) / 100, dec) }));
}
export const nombreEP = (f) => (f.numeroEP ? `EP ${f.numeroEP} · ${f.estadoPago}` : f.estadoPago || "Factura");

// Facturas del histórico (origen "Histórico", cargadas desde el Excel): el centro de costo es opcional y se puede
// asignar después; la identifica el cliente.
export const esHistorica = (f) => f?.origen === "Histórico";
export const centroTxt = (f) => f.centro || "Sin centro";
export function validarFactura(f, todas = [], hoy = hoyISO()) {
  if (!f.centroId && !(esHistorica(f) && String(f.cliente || "").trim())) throw new Error("Elige el centro de costo.");
  if (f.retencion !== undefined && f.retencion !== "" && !(Number(f.retencion) >= 0 && Number(f.retencion) <= Number(f.total || 0))) throw new Error("La retención debe estar entre cero y el total de la factura.");
  if (!String(f.estadoPago || "").trim()) throw new Error("Falta el nombre del estado de pago.");
  if (f.folio || f.fechaEmision) {
    if (!/^\d+$/.test(String(f.folio || "").trim())) throw new Error("El folio de la factura es un número.");
    if (!/^\d{4}-\d{2}-\d{2}$/.test(f.fechaEmision || "")) throw new Error("Falta la fecha de emisión.");
    if (f.fechaEmision > hoy) throw new Error("La fecha de emisión no puede ser futura.");
    if (!(Number(f.neto) > 0)) throw new Error("El monto neto en pesos debe ser mayor que cero.");
    if (!(Number(f.plazoDias) >= 0)) throw new Error("El plazo de pago es un número de días.");
    const otra = todas.find((x) => x.id !== f.id && !x.anulada && String(x.folio || "") === String(f.folio).trim());
    if (otra) throw new Error(`La factura N° ${f.folio} ya está registrada (${centroTxt(otra)}, ${nombreEP(otra)}).`);
  }
  return { ...f, folio: String(f.folio || "").trim(), estadoPago: String(f.estadoPago).trim() };
}

export function validarPago(p, f, pagos = [], hoy = hoyISO()) {
  if (!f || !emitida(f)) throw new Error("Sólo se registran pagos de facturas emitidas.");
  if (f.anulada) throw new Error("La factura está anulada.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.fecha || "")) throw new Error("Falta la fecha del pago.");
  if (p.fecha > hoy) throw new Error("La fecha del pago no puede ser futura.");
  const monto = r0(p.monto);
  if (!(monto > 0)) throw new Error("El monto debe ser mayor que cero.");
  const e = estadoFactura(f, pagos.filter((x) => x.id !== p.id), hoy), saldo = e.saldo + e.retencion;
  if (monto > saldo) throw new Error(`El pago (${fmtCLP(monto)}) es mayor que el saldo de la factura (${fmtCLP(saldo)}${e.retencion ? `, contando la retención del mandante` : ""}).`);
  if (!p.verificado) throw new Error("Marca que verificaste el abono en el banco.");
  return { ...p, monto, referencia: String(p.referencia || "").trim(), medio: p.medio || "Transferencia" };
}

// ---------- resúmenes ----------
// Cobranza general: lo que falta cobrar, lo vencido por antigüedad y lo cobrado en los últimos 30 días.
export function resumenCobranza(facturas = [], pagos = [], hoy = hoyISO()) {
  const out = { porCobrar: 0, vencido: 0, nVencidas: 0, nPorCobrar: 0, cobrado30: 0, nPorEmitir: 0, porEmitir: {}, retenciones: 0, nRetenciones: 0, porRevisar: 0,
    aging: { alDia: 0, d30: 0, d60: 0, d90: 0, mas90: 0 } };
  for (const f of facturas) {
    const e = estadoFactura(f, pagos, hoy);
    if (e.estado === ESTADOS_FACT.POR_EMITIR) { out.nPorEmitir++; out.porEmitir[f.moneda] = redondear((out.porEmitir[f.moneda] || 0) + (Number(f.netoCentro) || 0)); continue; }
    if (e.retencion) { out.retenciones += e.retencion; out.nRetenciones++; }
    if (f.porRevisar && e.saldo) out.porRevisar++;
    if (!e.saldo) continue;
    out.porCobrar += e.saldo; out.nPorCobrar++;
    if (e.estado === ESTADOS_FACT.VENCIDA) {
      out.vencido += e.saldo; out.nVencidas++;
      const d = e.diasVencida;
      out.aging[d <= 30 ? "d30" : d <= 60 ? "d60" : d <= 90 ? "d90" : "mas90"] += e.saldo;
    } else out.aging.alDia += e.saldo;
  }
  const desde = sumarDias(hoy, -30);
  out.cobrado30 = r0(pagos.filter((p) => p.fecha > desde && p.fecha <= hoy).reduce((s, p) => s + (Number(p.monto) || 0), 0));
  return out;
}

// Facturación y cobro de un centro. Montos en pesos (las facturas van en pesos); el avance facturado en %.
//   gastadoCLP: lo gastado en pesos (resumenCentro de /centros-costo/), para la caja del proyecto.
export function resumenCentroFin(cc, facturas = [], pagos = [], { hoy = hoyISO(), gastadoCLP = 0 } = {}) {
  const propias = facturas.filter((f) => f.centroId === cc.id && !f.anulada);
  let facturado = 0, cobrado = 0, saldo = 0, vencido = 0, pctFacturado = 0, porEmitir = 0, retencion = 0;
  for (const f of propias) {
    const e = estadoFactura(f, pagos, hoy);
    if (e.estado === ESTADOS_FACT.POR_EMITIR) { porEmitir++; continue; }
    facturado += r0(f.total); cobrado += e.pagado; saldo += e.saldo + e.retencion; retencion += e.retencion; pctFacturado += Number(f.porcentaje) || 0;
    if (e.estado === ESTADOS_FACT.VENCIDA) vencido += e.saldo;
  }
  return { n: propias.length, porEmitir, facturado, cobrado, saldo, vencido, retencion, pctFacturado: Math.min(100, pctFacturado),
    pctPorFacturar: Math.max(0, 100 - pctFacturado), caja: cobrado - r0(gastadoCLP) };
}

// Deuda por cliente (como la tabla del dashboard del Excel): facturado, cobrado, por cobrar al día, vencido y
// retenciones de las facturas emitidas, ordenado por deuda.
export function deudaPorCliente(facturas = [], pagos = [], hoy = hoyISO()) {
  const m = {};
  for (const f of facturas) {
    const e = estadoFactura(f, pagos, hoy);
    if ([ESTADOS_FACT.POR_EMITIR, ESTADOS_FACT.ANULADA].includes(e.estado)) continue;
    const k = String(f.cliente || "Sin cliente").trim();
    const c = (m[k] ||= { cliente: k, n: 0, facturado: 0, cobrado: 0, alDia: 0, vencido: 0, retencion: 0, nVencidas: 0 });
    c.n++; c.facturado += r0(f.total); c.cobrado += e.pagado; c.retencion += e.retencion;
    if (e.estado === ESTADOS_FACT.VENCIDA) { c.vencido += e.saldo; c.nVencidas++; } else c.alDia += e.saldo;
  }
  return Object.values(m).map((c) => ({ ...c, deuda: c.alDia + c.vencido })).sort((a, b) => b.deuda - a.deuda || b.facturado - a.facturado);
}
// Facturado (total con IVA, por fecha de emisión) en los últimos `meses` meses, hasta el mes de hoy.
//   → [{ mes: "2026-12", total, n }]
export function facturadoPorMes(facturas = [], hoy = hoyISO(), meses = 12) {
  const [y, mo] = hoy.split("-").map(Number), out = [];
  for (let i = meses - 1; i >= 0; i--) { const d = new Date(y, mo - 1 - i, 1); out.push({ mes: `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`, total: 0, n: 0 }); }
  const idx = Object.fromEntries(out.map((x, i) => [x.mes, i]));
  for (const f of facturas) {
    if (f.anulada || !emitida(f)) continue;
    const i = idx[String(f.fechaEmision).slice(0, 7)]; if (i === undefined) continue;
    out[i].total += r0(f.total); out[i].n++;
  }
  return out;
}
// Días promedio de cobro: desde la emisión hasta el pago que dejó la factura sin saldo exigible, de las facturas
// pagadas en los últimos `dias` días. → { promedio, n } (promedio null sin datos)
export function diasCobro(facturas = [], pagos = [], hoy = hoyISO(), dias = 365) {
  const desde = sumarDias(hoy, -dias), lista = [];
  for (const f of facturas) {
    if (f.anulada || !emitida(f)) continue;
    const ps = pagos.filter((p) => p.facturaId === f.id).sort((a, b) => String(a.fecha).localeCompare(String(b.fecha)));
    let acum = 0, fecha = "";
    const meta = r0(f.total) - retencionDe(f);
    for (const p of ps) { acum += Number(p.monto) || 0; if (acum >= meta) { fecha = p.fecha; break; } }
    if (fecha && fecha > desde && fecha <= hoy && fecha >= f.fechaEmision) lista.push(diasEntre(f.fechaEmision, fecha));
  }
  return { n: lista.length, promedio: lista.length ? Math.round(lista.reduce((s, x) => s + x, 0) / lista.length) : null };
}

// ---------- avisos ----------
// ¿Toca avisar hoy algo que venció hace `dias` días? El día siguiente al vencimiento y luego cada `repetir` días
// (1, 8, 15… con repetir = 7). El flujo de Power Automate usa la misma regla, así no hace falta guardar qué se avisó.
export const tocaAviso = (dias, repetir = 7) => dias >= 1 && (Number(repetir) > 0 ? (dias - 1) % Number(repetir) === 0 : dias === 1);

const COT_ABIERTAS = [ESTADOS_COT.ENVIADA, ESTADOS_COT.NEGOCIACION];

// Lo que vence o está vencido, para la pantalla (todo lo pendiente, no sólo lo que toca avisar hoy).
//   [{ tipo: "factura" | "oferta", nivel: "vencida" | "proxima", dias, fecha, monto, moneda, ref, titulo, detalle }]
// Las facturas "por revisar" (vencidas antiguas del histórico cuyo pago se está buscando) no se avisan.
export const avisar = (f) => !f.porRevisar;
export function pendientes(facturas = [], pagos = [], cots = [], conf = {}, hoy = hoyISO()) {
  const antes = Number(conf.diasAntes ?? FIN_DEFAULTS.avisos.diasAntes);
  const out = [];
  for (const f of facturas) {
    if (!avisar(f)) continue;
    const e = estadoFactura(f, pagos, hoy);
    if (e.estado === ESTADOS_FACT.VENCIDA) out.push({ tipo: "factura", nivel: "vencida", dias: e.diasVencida, fecha: e.vence, monto: e.saldo, moneda: "CLP", ref: f,
      titulo: `Factura ${f.folio} vencida hace ${e.diasVencida} día${e.diasVencida === 1 ? "" : "s"}`, detalle: `${centroTxt(f)} · ${f.cliente} · ${nombreEP(f)}` });
    else if (e.venceEn !== null && e.venceEn !== undefined && e.venceEn <= antes) out.push({ tipo: "factura", nivel: "proxima", dias: e.venceEn, fecha: e.vence, monto: e.saldo, moneda: "CLP", ref: f,
      titulo: e.venceEn === 0 ? `Factura ${f.folio} vence hoy` : `Factura ${f.folio} vence en ${e.venceEn} día${e.venceEn === 1 ? "" : "s"}`, detalle: `${centroTxt(f)} · ${f.cliente} · ${nombreEP(f)}` });
  }
  for (const c of cots) {
    if (!COT_ABIERTAS.includes(c.estado) || !c.fechaEmision) continue;
    const v = vencimiento(c), d = diasEntre(v, hoy);
    if (d > 0) out.push({ tipo: "oferta", nivel: "vencida", dias: d, fecha: v, monto: calcular(c).neto || null, moneda: c.moneda, ref: c,
      titulo: `Oferta ${c.numero}: venció la validez hace ${d} día${d === 1 ? "" : "s"}`, detalle: `${c.clienteNombre || ""} · ${c.titulo || ""} · sigue “${c.estado}”` });
  }
  const peso = { vencida: 0, proxima: 1 };
  return out.sort((a, b) => peso[a.nivel] - peso[b.nivel] || (a.nivel === "vencida" ? b.dias - a.dias : a.dias - b.dias));
}

// Lo que el correo diario de hoy debe incluir: lo vencido el día que toca avisar y lo que vence en diasAntes días.
export function avisosDelDia(facturas = [], pagos = [], cots = [], conf = {}, hoy = hoyISO()) {
  const antes = Number(conf.diasAntes ?? FIN_DEFAULTS.avisos.diasAntes), rep = Number(conf.repetirCadaDias ?? FIN_DEFAULTS.avisos.repetirCadaDias);
  return pendientes(facturas, pagos, cots, conf, hoy).filter((a) => {
    if (a.tipo === "factura" && conf.avisarFacturas === false) return false;
    if (a.tipo === "oferta" && conf.avisarCotizaciones === false) return false;
    return a.nivel === "vencida" ? tocaAviso(a.dias, rep) : a.dias === antes;
  });
}

const escH = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const fechaLarga = (iso) => new Intl.DateTimeFormat("es-CL", { weekday: "long", day: "numeric", month: "long", year: "numeric" }).format(new Date(`${iso}T12:00:00`));
// Correo resumen (asunto y HTML) con una lista de avisos. url: dirección de la app.
export function correoResumen(avisos, { hoy = hoyISO(), url = "https://documentos.abscontrol.cl/finanzas/", fmt = (n, m) => fmtMonto(n, m) } = {}) {
  const fv = avisos.filter((a) => a.tipo === "factura" && a.nivel === "vencida").length;
  const fp = avisos.filter((a) => a.tipo === "factura" && a.nivel === "proxima").length;
  const ov = avisos.filter((a) => a.tipo === "oferta").length;
  const partes = [fv && `${fv} factura${fv === 1 ? "" : "s"} vencida${fv === 1 ? "" : "s"}`, fp && `${fp} por vencer`, ov && `${ov} oferta${ov === 1 ? "" : "s"} vencida${ov === 1 ? "" : "s"}`].filter(Boolean);
  const asunto = `Absolute · ${partes.join(", ") || "sin vencimientos"}`;
  const filas = avisos.map((a) => `<tr><td style="padding:6px 10px;border-bottom:1px solid #e1e5ea;color:${a.nivel === "vencida" ? "#9b1c16" : "#7a5600"};font-weight:600">${escH(a.nivel === "vencida" ? "Vencida" : "Por vencer")}</td>
    <td style="padding:6px 10px;border-bottom:1px solid #e1e5ea">${escH(a.titulo)}<br><span style="color:#5d6875">${escH(a.detalle)}</span></td>
    <td style="padding:6px 10px;border-bottom:1px solid #e1e5ea;text-align:right;white-space:nowrap">${a.monto ? escH(fmt(a.monto, a.moneda)) : ""}</td></tr>`).join("");
  const html = `<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#18202a">
    <p>Resumen del ${escH(fechaLarga(hoy))}.</p>
    <table style="border-collapse:collapse;font-size:13px">${filas}</table>
    <p style="color:#5d6875">Abrir en la plataforma: <a href="${escH(url)}">${escH(url)}</a></p></div>`;
  return { asunto, html };
}

// ---------- SharePoint ----------
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };
const S = (v) => (v === null || v === undefined ? "" : String(v));
export const COLS_FACTURAS = ["CentroId", "Centro", "Cliente", "EstadoPago", "Porcentaje", "Folio", "FechaEmision", "PlazoDias", "FechaVencimiento", "Moneda",
  "NetoCentro", "Neto", "IVA", "Total", "Pagado", "Saldo", "Estado", "PDF", "JefeProyecto", "Origen", "OC", "Retencion", "Avisar", { name: "Datos", multi: true }];
export const COLS_PAGOS = ["FacturaId", "Factura", "CentroId", "Centro", "Fecha", "Monto", "Medio", "Referencia", "Comprobante", "ConfirmadoPor", { name: "Datos", multi: true }];
export const COLS_CONFIG = ["Destinatarios", "Acceso", "DiasAntes", "RepetirCadaDias", "AvisarFacturas", "AvisarCotizaciones", "CopiarJefe", { name: "Datos", multi: true }];

// Pagado, Saldo y Estado se guardan también en columnas para que el flujo de Power Automate los lea sin calcular.
export function facturaACampos(f, pagos = [], hoy = hoyISO()) {
  const { id, creado, estadoGuardado, ...datos } = f;
  const e = estadoFactura(f, pagos, hoy);
  return { Title: `${f.centro || f.cliente || "Factura"} · ${nombreEP(f)}`, CentroId: S(f.centroId), Centro: S(f.centro), Cliente: S(f.cliente), EstadoPago: nombreEP(f), Porcentaje: S(f.porcentaje),
    Folio: S(f.folio), FechaEmision: S(f.fechaEmision), PlazoDias: S(f.plazoDias), FechaVencimiento: emitida(f) ? e.vence : "", Moneda: S(f.moneda),
    NetoCentro: S(f.netoCentro), Neto: S(f.neto), IVA: S(f.iva), Total: S(f.total), Pagado: S(e.pagado), Saldo: S(e.saldo), Estado: e.estado,
    PDF: f.pdf?.url || "", JefeProyecto: S(f.jefe), Origen: S(f.origen || "App"), OC: S(f.oc), Retencion: S(e.retencion), Avisar: avisar(f) ? "Sí" : "No", Datos: JSON.stringify(datos) };
}
const facturaDeItem = (it) => { const f = it.fields || {};
  return { ...parse(f.Datos, {}), id: it.id, estadoGuardado: f.Estado || "", creado: it.createdDateTime || "" }; };
export function pagoACampos(p) {
  const { id, creado, ...datos } = p;
  return { Title: `${p.centro || "Sin centro"} · factura ${p.folio} · ${p.fecha}`, FacturaId: S(p.facturaId), Factura: S(p.folio), CentroId: S(p.centroId), Centro: S(p.centro), Fecha: S(p.fecha),
    Monto: S(p.monto), Medio: S(p.medio), Referencia: S(p.referencia), Comprobante: p.comprobante?.url || "", ConfirmadoPor: S(p.confirmadoPor), Datos: JSON.stringify(datos) };
}
const pagoDeItem = (it) => { const f = it.fields || {}; return { ...parse(f.Datos, {}), id: it.id, creado: it.createdDateTime || "" }; };
export const CONFIG_VACIA = { destinatarios: [], acceso: [], diasAntes: FIN_DEFAULTS.avisos.diasAntes, repetirCadaDias: FIN_DEFAULTS.avisos.repetirCadaDias,
  avisarFacturas: true, avisarCotizaciones: true, copiarJefe: false };
export function configACampos(c) {
  const { id, ...datos } = c;
  return { Title: "Configuración", Destinatarios: (c.destinatarios || []).join("; "), Acceso: (c.acceso || []).join("; "), DiasAntes: S(c.diasAntes), RepetirCadaDias: S(c.repetirCadaDias),
    AvisarFacturas: c.avisarFacturas === false ? "No" : "Sí", AvisarCotizaciones: c.avisarCotizaciones === false ? "No" : "Sí", CopiarJefe: c.copiarJefe ? "Sí" : "No", Datos: JSON.stringify(datos) };
}
const configDeItem = (it) => { const f = it.fields || {}; return { ...CONFIG_VACIA, ...parse(f.Datos, {}), id: it.id }; };

export class FinanzasStore {
  // graph(url, opts) → JSON. cfg: finConfig(). La biblioteca para subir archivos la da subirArchivo de CentrosStore.
  constructor(graph, cfg = finConfig()) {
    this.cfg = cfg; this.graph = graph;
    const base = { hostname: cfg.hostname, sitio: cfg.sitio };
    this.l = {
      facturas: new Lista(graph, base, cfg.listas.facturas, COLS_FACTURAS, cfg.sitio),
      pagos: new Lista(graph, base, cfg.listas.pagos, COLS_PAGOS, cfg.sitio),
      config: new Lista(graph, base, cfg.listas.config, COLS_CONFIG, cfg.sitio),
    };
    this.location = this.l.facturas.location;
  }
  // { facturas, pagos, config: "ok" | "missing" | "error" }
  async estado() {
    const out = {};
    await Promise.all(Object.entries(this.l).map(async ([k, l]) => {
      try { await l.list(); out[k] = l.status; if (l.status === "ok") await l.asegurarColumnas().catch((e) => console.warn(e)); }
      catch (e) { out[k] = "error"; l.error = e.status === 403 ? `sin permiso en el sitio ${this.location}` : e.status === 404 ? `no encontré el sitio ${this.location}` : e.message; }
    }));
    return out;
  }
  error(k) { return this.l[k]?.error || ""; }
  columnasFaltan() { return Object.values(this.l).filter((l) => l.colsFaltan?.length).map((l) => ({ lista: l.name, columnas: l.colsFaltan })); }
  async crearListas() { for (const l of Object.values(this.l)) { await l.create(); await l.asegurarColumnas(); } }

  async config() { const filas = await this.l.config.items(configDeItem); return filas[0] || { ...CONFIG_VACIA }; }
  async guardarConfig(c) {
    const f = configACampos(c);
    if (c.id) { await this.l.config.patch(c.id, f); return c; }
    const r = await this.l.config.add(f); return { ...c, id: r.id };
  }
  facturas() { return this.l.facturas.items(facturaDeItem); }
  pagos() { return this.l.pagos.items(pagoDeItem); }
  async guardarFactura(f, pagos = [], hoy = hoyISO()) {
    const campos = facturaACampos(f, pagos, hoy);
    if (f.id) { await this.l.facturas.patch(f.id, campos); return { ...f, estadoGuardado: campos.Estado }; }
    const r = await this.l.facturas.add(campos); return { ...f, id: r.id, estadoGuardado: campos.Estado, creado: r.createdDateTime || new Date().toISOString() };
  }
  async quitarFactura(id) { await this.l.facturas.remove(id); }
  async guardarPago(p) {
    const campos = pagoACampos(p);
    if (p.id) { await this.l.pagos.patch(p.id, campos); return p; }
    const r = await this.l.pagos.add(campos); return { ...p, id: r.id, creado: r.createdDateTime || new Date().toISOString() };
  }
  async quitarPago(id) { await this.l.pagos.remove(id); }
}

export class MockFinanzasStore {
  constructor({ facturas = [], pagos = [], config = CONFIG_VACIA } = {}) {
    this.location = "demo"; this.d = structuredClone({ facturas, pagos, config });
    let n = 900; this._id = () => String(++n);
  }
  async estado() { return { facturas: "ok", pagos: "ok", config: "ok" }; }
  error() { return ""; }
  columnasFaltan() { return []; }
  async crearListas() {}
  async config() { return structuredClone(this.d.config); }
  async guardarConfig(c) { this.d.config = { ...structuredClone(c), id: c.id || "cfg" }; return structuredClone(this.d.config); }
  _put(k, x) { const v = { ...structuredClone(x), id: x.id || this._id() }; this.d[k] = this.d[k].filter((y) => y.id !== v.id).concat(v); return structuredClone(v); }
  async facturas() { return structuredClone(this.d.facturas); }
  async pagos() { return structuredClone(this.d.pagos); }
  async guardarFactura(f, pagos = [], hoy = hoyISO()) { return this._put("facturas", { creado: new Date().toISOString(), ...f, estadoGuardado: estadoFactura(f, pagos, hoy).estado }); }
  async quitarFactura(id) { this.d.facturas = this.d.facturas.filter((f) => f.id !== id); }
  async guardarPago(p) { return this._put("pagos", { creado: new Date().toISOString(), ...p }); }
  async quitarPago(id) { this.d.pagos = this.d.pagos.filter((p) => p.id !== id); }
}

// Ruta de un archivo de finanzas en la biblioteca del sitio de administración:
//   Centros de costo/<CC-código - nombre>/<Facturas emitidas | Pagos>/<archivo>.
const limpiar = (x) => String(x || "").replace(/["*:<>?/\\|#%~&{}]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+/, "").slice(0, 100);
export function rutaArchivoFin(cc, carpeta, nombre, carpetaSitio = "Centros de costo") {
  return [carpetaSitio, `${cc.codigo} - ${cc.nombre || ""}`, carpeta, nombre].map(limpiar).filter(Boolean).join("/");
}

export { hoyISO, sumarDias, diasEntre };
