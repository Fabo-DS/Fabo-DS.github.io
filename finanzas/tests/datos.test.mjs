import { test } from "node:test";
import assert from "node:assert/strict";
import {
  ESTADOS_FACT, vencimientoFactura, montosFactura, estadoFactura, facturasDesdeEstadosPago, validarFactura, validarPago, resumenCobranza,
  resumenCentroFin, tocaAviso, avisosDelDia, pendientes, correoResumen, puedeFinanzas, puedeConfigurarAcceso, normalizarCorreos, facturaACampos, configACampos,
  CONFIG_VACIA, nombreEP, rutaArchivoFin,
} from "../datos.js";
import { datosDemo } from "../demo.js";

const hoy = "2026-12-02";
const cc = { id: "cc1", codigo: "CC-7026VP", nombre: "Variadores", clienteNombre: "Aguas del Valle", moneda: "UF", monto: 1000, jefe: "jefe@x.cl" };
const emit = (extra = {}) => ({ id: "f1", centroId: "cc1", centro: "CC-7026VP", cliente: "Aguas del Valle", numeroEP: 1, estadoPago: "Anticipo", porcentaje: 30,
  folio: "1201", fechaEmision: "2026-10-20", plazoDias: 30, fechaVencimiento: "2026-11-19", neto: 10000000, iva: 1900000, total: 11900000, ...extra });
const pago = (monto, fecha = "2026-11-28", facturaId = "f1") => ({ id: `p${monto}`, facturaId, fecha, monto });

test("vencimiento y montos: 30 días desde la emisión, IVA 19 % sobre el neto en pesos", () => {
  assert.equal(vencimientoFactura("2026-10-20", 30), "2026-11-19");
  assert.equal(vencimientoFactura("", 30), "");
  assert.deepEqual(montosFactura(10000000), { neto: 10000000, iva: 1900000, total: 11900000 });
  assert.deepEqual(montosFactura(1000, 0), { neto: 1000, iva: 0, total: 1000 });
});

test("estadoFactura: por emitir, emitida, parcial, vencida automática, pagada y anulada", () => {
  assert.equal(estadoFactura({ id: "x", estadoPago: "EP 1" }, [], hoy).estado, ESTADOS_FACT.POR_EMITIR);
  const alDia = estadoFactura(emit({ fechaVencimiento: "2026-12-05" }), [], hoy);
  assert.equal(alDia.estado, ESTADOS_FACT.EMITIDA); assert.equal(alDia.venceEn, 3); assert.equal(alDia.saldo, 11900000);
  assert.equal(estadoFactura(emit({ fechaVencimiento: "2026-12-05" }), [pago(1000000)], hoy).estado, ESTADOS_FACT.PARCIAL);
  const venc = estadoFactura(emit(), [pago(1900000)], hoy);
  assert.equal(venc.estado, ESTADOS_FACT.VENCIDA); assert.equal(venc.diasVencida, 13); assert.equal(venc.saldo, 10000000); assert.equal(venc.parcial, true);
  // El día del vencimiento todavía no está vencida.
  assert.equal(estadoFactura(emit({ fechaVencimiento: hoy }), [], hoy).estado, ESTADOS_FACT.EMITIDA);
  const pag = estadoFactura(emit(), [pago(11900000)], hoy);
  assert.equal(pag.estado, ESTADOS_FACT.PAGADA); assert.equal(pag.saldo, 0);
  assert.equal(estadoFactura(emit({ anulada: true }), [], hoy).estado, ESTADOS_FACT.ANULADA);
  // Los pagos de otra factura no cuentan.
  assert.equal(estadoFactura(emit(), [pago(11900000, hoy, "otra")], hoy).estado, ESTADOS_FACT.VENCIDA);
});

test("facturasDesdeEstadosPago: una por estado de pago, o una sola por el proyecto completo", () => {
  const cot = { hitos: [{ nombre: "Anticipo", pago: 30 }, { nombre: "Ingeniería", pago: 0 }, { nombre: "Entrega", pago: 70 }] };
  const fs = facturasDesdeEstadosPago(cc, cot);
  assert.equal(fs.length, 2);
  assert.deepEqual(fs.map((f) => [f.numeroEP, f.estadoPago, f.porcentaje, f.netoCentro]), [[1, "Anticipo", 30, 300], [2, "Entrega", 70, 700]]);
  assert.equal(fs[0].centro, "CC-7026VP"); assert.equal(fs[0].moneda, "UF"); assert.equal(fs[0].jefe, "jefe@x.cl");
  assert.equal(nombreEP(fs[0]), "EP 1 · Anticipo");
  const una = facturasDesdeEstadosPago(cc, { hitos: [] });
  assert.equal(una.length, 1); assert.equal(una[0].estadoPago, "Proyecto completo"); assert.equal(una[0].porcentaje, 100); assert.equal(una[0].netoCentro, 1000);
  assert.equal(facturasDesdeEstadosPago(cc, null).length, 1);
});

test("validarFactura: folio numérico sin repetir, fecha no futura, neto en pesos", () => {
  const base = { centroId: "cc1", estadoPago: "Anticipo" };
  assert.ok(validarFactura(base, [], hoy)); // por emitir: basta con el centro y el nombre
  assert.throws(() => validarFactura({ ...base, folio: "12A", fechaEmision: hoy, neto: 1, plazoDias: 30 }, [], hoy), /folio/);
  assert.throws(() => validarFactura({ ...base, folio: "12", fechaEmision: "2026-12-03", neto: 1, plazoDias: 30 }, [], hoy), /futura/);
  assert.throws(() => validarFactura({ ...base, folio: "12", fechaEmision: hoy, neto: 0, plazoDias: 30 }, [], hoy), /neto/);
  assert.throws(() => validarFactura({ ...base, id: "b", folio: "1201", fechaEmision: hoy, neto: 5, plazoDias: 30 }, [emit()], hoy), /ya está registrada/);
  // Una anulada libera el folio.
  assert.ok(validarFactura({ ...base, id: "b", folio: "1201", fechaEmision: hoy, neto: 5, plazoDias: 30 }, [emit({ anulada: true })], hoy));
  assert.equal(validarFactura({ ...base, folio: " 77 ", fechaEmision: hoy, neto: 5, plazoDias: 30 }, [], hoy).folio, "77");
});

test("validarPago: no más que el saldo, no futuro y verificado en el banco", () => {
  const f = emit();
  assert.throws(() => validarPago({ fecha: hoy, monto: 1, verificado: true }, { id: "x", estadoPago: "EP" }, [], hoy), /emitidas/);
  assert.throws(() => validarPago({ fecha: "2026-12-10", monto: 1, verificado: true }, f, [], hoy), /futura/);
  assert.throws(() => validarPago({ fecha: hoy, monto: 0, verificado: true }, f, [], hoy), /mayor que cero/);
  assert.throws(() => validarPago({ fecha: hoy, monto: 11900000, verificado: true }, f, [pago(1)], hoy), /mayor que el saldo/);
  assert.throws(() => validarPago({ fecha: hoy, monto: 100 }, f, [], hoy), /verificaste/);
  assert.equal(validarPago({ fecha: hoy, monto: "11900000", verificado: true }, f, [], hoy).monto, 11900000);
  // Al corregir un pago, su propio monto no cuenta contra el saldo.
  assert.ok(validarPago({ id: "p5", fecha: hoy, monto: 11900000, verificado: true }, f, [{ id: "p5", facturaId: "f1", monto: 5 }], hoy));
});

test("resumenCobranza: por cobrar, vencido por antigüedad, cobrado 30 días y por emitir", () => {
  const fs = [emit(), emit({ id: "f2", folio: "1202", fechaVencimiento: "2026-09-01", total: 500 }), emit({ id: "f3", folio: "1203", fechaVencimiento: "2026-12-20", total: 300 }),
    { id: "f4", centroId: "cc1", estadoPago: "EP 2", moneda: "UF", netoCentro: 400 }];
  const r = resumenCobranza(fs, [pago(1900000), pago(10, "2026-10-01", "f2")], hoy);
  assert.equal(r.porCobrar, 10000000 + 490 + 300);
  assert.equal(r.vencido, 10000490); assert.equal(r.nVencidas, 2);
  assert.equal(r.aging.d30, 10000000); assert.equal(r.aging.mas90, 490); assert.equal(r.aging.alDia, 300);
  assert.equal(r.cobrado30, 1900000); // el pago de octubre queda fuera de los 30 días
  assert.equal(r.nPorEmitir, 1); assert.deepEqual(r.porEmitir, { UF: 400 });
});

test("resumenCentroFin: facturado, cobrado, % facturado y caja (cobrado − gastado)", () => {
  const fs = [emit(), { id: "f4", centroId: "cc1", estadoPago: "EP 2", porcentaje: 70, netoCentro: 700 }, emit({ id: "fx", centroId: "otro" }), emit({ id: "fa", anulada: true })];
  const r = resumenCentroFin(cc, fs, [pago(1900000)], { hoy, gastadoCLP: 5000000 });
  assert.equal(r.facturado, 11900000); assert.equal(r.cobrado, 1900000); assert.equal(r.saldo, 10000000); assert.equal(r.vencido, 10000000);
  assert.equal(r.pctFacturado, 30); assert.equal(r.pctPorFacturar, 70); assert.equal(r.porEmitir, 1); assert.equal(r.caja, -3100000); assert.equal(r.n, 2);
});

test("tocaAviso: el día siguiente al vencimiento y luego cada N días", () => {
  assert.deepEqual([0, 1, 2, 7, 8, 9, 15, 22].map((d) => tocaAviso(d, 7)), [false, true, false, false, true, false, true, true]);
  assert.deepEqual([1, 2, 8].map((d) => tocaAviso(d, 0)), [true, false, false]);
});

test("avisosDelDia y pendientes: facturas vencidas, por vencer y ofertas con la validez vencida", () => {
  const cots = [
    { id: "q1", numero: "7326P", estado: "Enviada", fechaEmision: "2026-11-01", validezDias: 30, moneda: "UF", items: [] }, // venció el 01-12: 1 día
    { id: "q2", numero: "7426P", estado: "Ganada", fechaEmision: "2026-10-01", validezDias: 30, moneda: "UF", items: [] },  // cerrada: no avisa
    { id: "q3", numero: "7526P", estado: "En negociación", fechaEmision: "2026-10-15", validezDias: 30, moneda: "UF", items: [] }, // 18 días: pendiente, no toca hoy
  ];
  const fs = [emit({ fechaVencimiento: "2026-11-24" }), emit({ id: "f2", folio: "1300", fechaVencimiento: "2026-12-05" }), emit({ id: "f3", folio: "1301", fechaVencimiento: "2026-12-04" })];
  const conf = { ...CONFIG_VACIA, diasAntes: 3, repetirCadaDias: 7 };
  const hoyA = avisosDelDia(fs, [], cots, conf, hoy);
  assert.deepEqual(hoyA.map((a) => [a.tipo, a.nivel, a.ref.id]), [["factura", "vencida", "f1"], ["oferta", "vencida", "q1"], ["factura", "proxima", "f2"]]);
  const pend = pendientes(fs, [], cots, conf, hoy);
  assert.deepEqual(pend.map((a) => a.ref.id), ["q3", "f1", "q1", "f3", "f2"]);
  assert.equal(avisosDelDia(fs, [], cots, { ...conf, avisarCotizaciones: false }, hoy).some((a) => a.tipo === "oferta"), false);
  assert.equal(avisosDelDia(fs, [], cots, { ...conf, avisarFacturas: false }, hoy).some((a) => a.tipo === "factura"), false);
  // Pagada: ya no avisa.
  assert.equal(avisosDelDia(fs, [pago(11900000)], cots, conf, hoy).some((a) => a.ref.id === "f1"), false);
  const c = correoResumen(hoyA, { hoy });
  assert.equal(c.asunto, "Absolute · 1 factura vencida, 1 por vencer, 1 oferta vencida");
  assert.match(c.html, /Factura 1201 vencida hace 8 días/);
  assert.match(c.html, /miércoles, 2 de diciembre de 2026|miércoles 2 de diciembre de 2026/);
});

test("puedeFinanzas: sólo quienes estén en el acceso; sin lista, los administradores (para configurarla)", () => {
  const conf = { acceso: ["Finanzas@Absolute.cl"] };
  assert.equal(puedeFinanzas({ email: "x@y.cl", role: "Administrador" }, {}), true);
  assert.equal(puedeFinanzas({ email: "x@y.cl", role: "Administrador" }, conf), false);
  assert.equal(puedeConfigurarAcceso({ email: "finanzas@absolute.cl", role: "Administrador" }, conf), true);
  assert.equal(puedeConfigurarAcceso({ email: "finanzas@absolute.cl", role: "Visita" }, conf), false);
  assert.equal(puedeFinanzas({ email: "finanzas@absolute.cl", role: "Visita" }, conf), true);
  assert.equal(puedeFinanzas({ email: "otro@absolute.cl", role: "Jefe de proyecto" }, conf), false);
  assert.equal(puedeFinanzas(null, conf), false);
});

test("normalizarCorreos: separa por ; , o espacios, sin repetir, y rechaza lo que no es correo", () => {
  assert.deepEqual(normalizarCorreos("A@x.cl; b@y.cl, a@x.cl"), ["a@x.cl", "b@y.cl"]);
  assert.deepEqual(normalizarCorreos(["c@z.cl"]), ["c@z.cl"]);
  assert.throws(() => normalizarCorreos("valeria"), /no válido/);
});

test("campos para SharePoint: el flujo lee Estado, Saldo, Vencimiento y Destinatarios sin calcular", () => {
  const c = facturaACampos(emit(), [pago(1900000)], hoy);
  assert.equal(c.Estado, "Vencida"); assert.equal(c.Saldo, "10000000"); assert.equal(c.Pagado, "1900000"); assert.equal(c.FechaVencimiento, "2026-11-19");
  assert.equal(c.EstadoPago, "EP 1 · Anticipo");
  assert.ok(!("id" in JSON.parse(c.Datos)));
  const p = facturaACampos({ id: "z", centroId: "cc1", centro: "CC-1", estadoPago: "EP", netoCentro: 5 }, [], hoy);
  assert.equal(p.Estado, "Por emitir"); assert.equal(p.FechaVencimiento, "");
  const k = configACampos({ ...CONFIG_VACIA, destinatarios: ["a@x.cl", "b@x.cl"], avisarCotizaciones: false });
  assert.equal(k.Destinatarios, "a@x.cl; b@x.cl"); assert.equal(k.DiasAntes, "3"); assert.equal(k.AvisarCotizaciones, "No"); assert.equal(k.AvisarFacturas, "Sí");
  assert.equal(rutaArchivoFin(cc, "Pagos", "comp:1.pdf"), "Centros de costo/CC-7026VP - Variadores/Pagos/comp 1.pdf");
});

test("demo: facturas de todos los estados y algo que avisar hoy", () => {
  const D = datosDemo(hoy);
  const estados = new Set(D.facturas.map((f) => estadoFactura(f, D.pagos, hoy).estado));
  for (const e of [ESTADOS_FACT.PAGADA, ESTADOS_FACT.VENCIDA, ESTADOS_FACT.EMITIDA, ESTADOS_FACT.POR_EMITIR]) assert.ok(estados.has(e), e);
  assert.ok(avisosDelDia(D.facturas, D.pagos, D.cotizaciones, D.config, hoy).length >= 2);
});

test("retención del mandante: no vence con la factura, queda por cobrar y se cobra como un pago más", async () => {
  const { deudaPorCliente, validarPago: vp } = await import("../datos.js");
  const f = emit({ retencion: 500000 });
  const e = estadoFactura(f, [pago(11400000)], hoy);
  assert.equal(e.estado, ESTADOS_FACT.PAGADA); assert.equal(e.saldo, 0); assert.equal(e.retencion, 500000);
  // Sin pagos: vencida por lo exigible (total − retención); la retención aparte.
  const v = estadoFactura(f, [], hoy);
  assert.equal(v.estado, ESTADOS_FACT.VENCIDA); assert.equal(v.saldo, 11400000); assert.equal(v.retencion, 500000);
  // La devolución de la retención se registra como pago y la deja en cero.
  assert.equal(vp({ fecha: hoy, monto: 500000, verificado: true }, f, [pago(11400000)], hoy).monto, 500000);
  assert.equal(estadoFactura(f, [pago(11400000), pago(500000, hoy)], hoy).retencion, 0);
  assert.throws(() => vp({ fecha: hoy, monto: 500001, verificado: true }, f, [pago(11400000)], hoy), /mayor que el saldo/);
  const r = resumenCobranza([f], [pago(11400000)], hoy);
  assert.equal(r.retenciones, 500000); assert.equal(r.porCobrar, 0);
  assert.deepEqual(deudaPorCliente([f], [pago(11400000)], hoy).map((c) => [c.cliente, c.deuda, c.retencion]), [["Aguas del Valle", 0, 500000]]);
  assert.throws(() => validarFactura({ ...f, retencion: 99999999 }, [], hoy), /retención/);
});

test("deuda por cliente, facturado por mes y días de cobro (lo que mostraba el dashboard del Excel)", async () => {
  const { deudaPorCliente, facturadoPorMes, diasCobro } = await import("../datos.js");
  const fs = [emit(), emit({ id: "f2", folio: "1202", cliente: "Minera Sur", fechaEmision: "2026-11-25", fechaVencimiento: "2026-12-25", total: 1190000 }),
    emit({ id: "f3", folio: "1203", cliente: "Minera Sur", fechaEmision: "2026-09-01", fechaVencimiento: "2026-10-01", total: 2380000 }), { id: "f4", estadoPago: "EP 9" }];
  const ps = [pago(2380000, "2026-10-11", "f3")];
  const d = deudaPorCliente(fs, ps, hoy);
  assert.deepEqual(d.map((c) => [c.cliente, c.alDia, c.vencido, c.facturado]), [["Aguas del Valle", 0, 11900000, 11900000], ["Minera Sur", 1190000, 0, 3570000]]);
  const m = facturadoPorMes(fs, hoy, 4);
  assert.deepEqual(m.map((x) => [x.mes, x.total]), [["2026-09", 2380000], ["2026-10", 11900000], ["2026-11", 1190000], ["2026-12", 0]]);
  assert.deepEqual(diasCobro(fs, ps, hoy), { n: 1, promedio: 40 });
});

test("facturas del histórico: sin centro, con cliente; columnas Origen, OC y Retencion para el flujo", () => {
  const h = { origen: "Histórico", centroId: "", centro: "", cliente: "Minera Sur", estadoPago: "Mantención", folio: "77", fechaEmision: "2025-01-10", plazoDias: 30,
    neto: 1000000, iva: 190000, total: 1190000, oc: "PC-1", retencion: 50000 };
  const c = facturaACampos(h, [], hoy);
  assert.equal(c.Origen, "Histórico"); assert.equal(c.OC, "PC-1"); assert.equal(c.Retencion, "50000"); assert.equal(c.Saldo, "1140000");
  assert.match(c.Title, /^Minera Sur/);
  assert.equal(facturaACampos(emit(), [], hoy).Origen, "App");
  const p = pendientes([{ ...h, id: "h1" }], [], [], {}, hoy);
  assert.match(p[0].detalle, /^Sin centro · Minera Sur/);
});
