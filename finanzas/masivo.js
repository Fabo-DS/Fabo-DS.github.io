// Acciones avanzadas de Finanzas (pedido de Ignacio, 2026-12-12): filtros combinados sobre las facturas y acciones
// en bloque sobre las que calzan. Parte pura (se prueba con `node --test finanzas/tests/*.test.mjs`).
//
//   FILTROS_AV_VACIOS, filtrarAvanzado(facturas, pagos, filtros, hoy) → [{ f, e }]
//   totalesSeleccion(filas) → { n, saldo, retencion, total }
//   pagosEnLote(filas, datos, pagos, hoy) → { pagos: [...], omitidas: [{ f, motivo }] }
//   lotesDePagos(pagos) → [{ lote, n, total, fecha, medio, referencia, confirmadoNombre, fechaConfirmacion, folios }]
//
// Un pago en lote es un pago normal (PagosCC) por el saldo completo de cada factura, con el mismo `lote` en todos
// para poder deshacerlo junto. El lote se guarda dentro de Datos (JSON), sin columnas nuevas.
import { estadoFactura, validarPago, esHistorica, ESTADOS_FACT } from "./datos.js";

export const FILTROS_AV_VACIOS = {
  estado: "pendientes",   // pendientes | vencidas | revisar | retenciones | pagadas | "" (todas, salvo anuladas)
  vencidaMasDe: "",       // días: sólo vencidas hace más de N días
  emisionDesde: "", emisionHasta: "",
  cliente: "", centro: "", // centro: id, "__sin" (sin centro) o ""
  origen: "",             // "" | "Histórico" | "App"
  saldoMin: "", saldoMax: "",
};
export const SIN_CENTRO = "__sin";
const n = (v) => (v === "" || v === null || v === undefined ? null : Number(v));

export function filtrarAvanzado(facturas = [], pagos = [], fl = FILTROS_AV_VACIOS, hoy) {
  const f0 = { ...FILTROS_AV_VACIOS, ...fl };
  const dias = n(f0.vencidaMasDe), min = n(f0.saldoMin), max = n(f0.saldoMax);
  const cli = String(f0.cliente || "").trim().toLowerCase();
  return facturas.map((f) => ({ f, e: estadoFactura(f, pagos, hoy) })).filter(({ f, e }) => {
    if (e.estado === ESTADOS_FACT.ANULADA || e.estado === ESTADOS_FACT.POR_EMITIR) return false;
    if (f0.estado === "pendientes" && !(e.saldo > 0)) return false;
    if (f0.estado === "vencidas" && e.estado !== ESTADOS_FACT.VENCIDA) return false;
    if (f0.estado === "revisar" && !(f.porRevisar && e.saldo > 0)) return false;
    if (f0.estado === "retenciones" && !(e.retencion > 0)) return false;
    if (f0.estado === "pagadas" && e.estado !== ESTADOS_FACT.PAGADA) return false;
    if (dias !== null && !(e.estado === ESTADOS_FACT.VENCIDA && e.diasVencida > dias)) return false;
    if (f0.emisionDesde && !(String(f.fechaEmision || "") >= f0.emisionDesde)) return false;
    if (f0.emisionHasta && !(String(f.fechaEmision || "") <= f0.emisionHasta)) return false;
    if (cli && String(f.cliente || "").trim().toLowerCase() !== cli) return false;
    if (f0.centro && (f0.centro === SIN_CENTRO ? !!f.centroId : f.centroId !== f0.centro)) return false;
    if (f0.origen === "Histórico" && !esHistorica(f)) return false;
    if (f0.origen === "App" && esHistorica(f)) return false;
    if (min !== null && !(e.saldo >= min)) return false;
    if (max !== null && !(e.saldo <= max)) return false;
    return true;
  }).sort((a, b) => String(a.f.fechaEmision || "").localeCompare(String(b.f.fechaEmision || "")) || Number(a.f.folio) - Number(b.f.folio));
}

export function totalesSeleccion(filas = []) {
  return filas.reduce((t, { f, e }) => ({ n: t.n + 1, saldo: t.saldo + e.saldo, retencion: t.retencion + e.retencion, total: t.total + (Number(f.total) || 0) }),
    { n: 0, saldo: 0, retencion: 0, total: 0 });
}

// Un pago por factura, por su saldo (más la retención si conRetencion). Las que no se pueden pagar quedan en omitidas
// con el motivo (sin saldo, fecha de pago anterior a la emisión, etc.); el resto se valida igual que un pago a mano.
//   datos: { fecha, medio, referencia, nota, verificado, conRetencion, lote, confirmadoPor, confirmadoNombre, fechaConfirmacion }
export function pagosEnLote(filas = [], datos = {}, pagos = [], hoy) {
  if (!datos.lote) throw new Error("Falta el identificador del lote.");
  if (!datos.verificado) throw new Error("Marca que verificaste los abonos en el banco.");
  const out = { pagos: [], omitidas: [] };
  for (const { f } of filas) {
    const e = estadoFactura(f, pagos, hoy);
    const monto = e.saldo + (datos.conRetencion ? e.retencion : 0);
    if (!(monto > 0)) { out.omitidas.push({ f, motivo: "No tiene saldo pendiente." }); continue; }
    if (datos.fecha && f.fechaEmision && datos.fecha < f.fechaEmision) { out.omitidas.push({ f, motivo: "La fecha del pago es anterior a la emisión." }); continue; }
    const p = { facturaId: f.id, folio: f.folio, centroId: f.centroId || "", centro: f.centro || "", fecha: datos.fecha, monto, medio: datos.medio,
      referencia: datos.referencia, nota: String(datos.nota || "").trim(), verificado: true, lote: datos.lote,
      confirmadoPor: datos.confirmadoPor, confirmadoNombre: datos.confirmadoNombre, fechaConfirmacion: datos.fechaConfirmacion };
    try { out.pagos.push(validarPago(p, f, pagos, hoy)); } catch (err) { out.omitidas.push({ f, motivo: err.message }); }
  }
  return out;
}

// Lotes registrados, del más reciente al más antiguo.
export function lotesDePagos(pagos = []) {
  const m = new Map();
  for (const p of pagos) {
    if (!p.lote) continue;
    const l = m.get(p.lote) || { lote: p.lote, n: 0, total: 0, fecha: p.fecha, medio: p.medio, referencia: p.referencia || "", nota: p.nota || "",
      confirmadoNombre: p.confirmadoNombre || p.confirmadoPor || "", fechaConfirmacion: p.fechaConfirmacion || "", folios: [], ids: [] };
    l.n++; l.total += Number(p.monto) || 0; l.folios.push(p.folio); l.ids.push(p.id);
    m.set(p.lote, l);
  }
  return [...m.values()].sort((a, b) => String(b.fechaConfirmacion).localeCompare(String(a.fechaConfirmacion)));
}
