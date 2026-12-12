import { test } from "node:test";
import assert from "node:assert/strict";
import { filtrarAvanzado, totalesSeleccion, pagosEnLote, lotesDePagos, FILTROS_AV_VACIOS } from "../masivo.js";
import { estadoFactura, ESTADOS_FACT } from "../datos.js";
import { datosDemo } from "../demo.js";

const hoy = "2026-12-12";
const fac = (id, fechaEmision, total, extra = {}) => ({ id, folio: id.replace(/\D/g, ""), cliente: "Minera Demo", estadoPago: "EDP", fechaEmision, plazoDias: 30,
  neto: Math.round(total / 1.19), total, origen: "Histórico", ...extra });
const F = [fac("f1", "2024-06-01", 1000000), fac("f2", "2025-10-01", 2000000), fac("f3", "2026-12-01", 3000000, { origen: "App", centroId: "cc1", cliente: "Otro" }),
  fac("f4", "2024-01-10", 500000, { anulada: true }), fac("f5", "2024-02-01", 700000, { retencion: 100000 })];

test("filtrarAvanzado: vencidas hace más de un año, por cliente, origen, centro, fechas y saldo", () => {
  const ids = (fl, pagos = []) => filtrarAvanzado(F, pagos, { ...FILTROS_AV_VACIOS, ...fl }, hoy).map((x) => x.f.id);
  assert.deepEqual(ids({ vencidaMasDe: 365 }), ["f5", "f1", "f2"]); // la anulada nunca entra; f2 venció hace 407 días
  assert.deepEqual(ids({ vencidaMasDe: 500 }), ["f5", "f1"]);
  assert.deepEqual(ids({ estado: "vencidas" }), ["f5", "f1", "f2"]);
  assert.deepEqual(ids({ origen: "App" }), ["f3"]);
  assert.deepEqual(ids({ centro: "__sin" }), ["f5", "f1", "f2"]);
  assert.deepEqual(ids({ cliente: "otro" }), ["f3"]);
  assert.deepEqual(ids({ emisionDesde: "2025-01-01", emisionHasta: "2025-12-31" }), ["f2"]);
  assert.deepEqual(ids({ saldoMin: 900000, saldoMax: 2500000 }), ["f1", "f2"]);
  assert.deepEqual(ids({ estado: "retenciones" }), ["f5"]);
  assert.deepEqual(ids({ estado: "pagadas" }, [{ facturaId: "f1", monto: 1000000, fecha: "2024-07-01" }]), ["f1"]);
  const t = totalesSeleccion(filtrarAvanzado(F, [], { ...FILTROS_AV_VACIOS, vencidaMasDe: 365 }, hoy));
  assert.deepEqual(t, { n: 3, saldo: 3600000, retencion: 100000, total: 3700000 });
});

test("pagosEnLote: un pago por el saldo de cada factura, con lote; omite las que no corresponden", () => {
  const filas = filtrarAvanzado(F, [], { ...FILTROS_AV_VACIOS, estado: "" }, hoy);
  const datos = { fecha: "2025-01-15", medio: "Transferencia", referencia: " 123 ", nota: "conciliado", verificado: true, lote: "L1", confirmadoPor: "a@x.cl" };
  const { pagos, omitidas } = pagosEnLote(filas, datos, [], hoy);
  assert.deepEqual(pagos.map((p) => [p.facturaId, p.monto, p.lote, p.referencia]), [["f5", 600000, "L1", "123"], ["f1", 1000000, "L1", "123"]]);
  // f2 y f3 se emitieron después de la fecha del pago.
  assert.deepEqual(omitidas.map((o) => o.f.id).sort(), ["f2", "f3"]);
  const conRet = pagosEnLote(filas, { ...datos, conRetencion: true }, [], hoy).pagos.find((p) => p.facturaId === "f5");
  assert.equal(conRet.monto, 700000);
  for (const p of pagos) assert.equal(estadoFactura(F.find((f) => f.id === p.facturaId), pagos, hoy).estado, ESTADOS_FACT.PAGADA);
  assert.throws(() => pagosEnLote(filas, { ...datos, verificado: false }, [], hoy), /verificaste/);
  assert.throws(() => pagosEnLote(filas, { ...datos, lote: "" }, [], hoy), /lote/);
  const fut = pagosEnLote(filas, { ...datos, fecha: "2027-01-01" }, [], hoy);
  assert.equal(fut.pagos.length, 0); assert.ok(fut.omitidas.every((o) => /futura|saldo/.test(o.motivo)));
});

test("lotesDePagos agrupa por lote para deshacer", () => {
  const P = [{ id: "a", lote: "L1", monto: 10, folio: "1", fecha: "2025-01-01", fechaConfirmacion: "2026-12-01" }, { id: "b", lote: "L1", monto: 5, folio: "2", fecha: "2025-01-01", fechaConfirmacion: "2026-12-01" },
    { id: "c", monto: 7, folio: "3" }, { id: "d", lote: "L2", monto: 1, folio: "4", fechaConfirmacion: "2026-12-10" }];
  const l = lotesDePagos(P);
  assert.deepEqual(l.map((x) => [x.lote, x.n, x.total, x.ids]), [["L2", 1, 1, ["d"]], ["L1", 2, 15, ["a", "b"]]]);
});

test("demo: hay vencidas del histórico de más de un año", () => {
  const D = datosDemo(hoy);
  assert.ok(filtrarAvanzado(D.facturas, D.pagos, { ...FILTROS_AV_VACIOS, vencidaMasDe: 365 }, hoy).length >= 3);
});
