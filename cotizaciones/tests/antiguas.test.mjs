import { test } from "node:test";
import assert from "node:assert/strict";
import { leerNombreOferta, cotizacionAntigua, calcular, centroDesdeCot, siguienteCorrelativo, asignarNumero, ESTADOS, CFG_DEFAULTS } from "../datos.js";

test("leerNombreOferta: N°, revisión y proyecto desde el nombre del archivo", () => {
  assert.deepEqual(leerNombreOferta("N°6926 Rev.1 - Tablero CCM.pdf"), { numero: "6926", revision: 1, titulo: "Tablero CCM" });
  assert.deepEqual(leerNombreOferta("Oferta_7026VP_Rev2_Ampliación planta.docx"), { numero: "7026VP", revision: 2, titulo: "Ampliación planta" });
  assert.deepEqual(leerNombreOferta("Cotización N° 5824 Rev 3 - Montaje.pdf"), { numero: "5824", revision: 3, titulo: "Montaje" });
  assert.deepEqual(leerNombreOferta("Propuesta tecnica.pdf"), { numero: "", revision: null, titulo: "Propuesta tecnica" });
});

const base = { numero: "N°6925", revision: 1, clienteId: "c1", clienteNombre: "Cliente Uno", titulo: "Tablero", fechaEmision: "2025-03-10", fechaCierre: "2025-04-02",
  moneda: "UF", montos: { Servicios: 100, Materiales: 50.5 }, oc: "4500123" };

test("cotizacionAntigua: queda Ganada con su N°, montos por categoría y OC", () => {
  const c = cotizacionAntigua(base, { cots: [] });
  assert.equal(c.numero, "6925"); assert.equal(c.estado, ESTADOS.GANADA); assert.equal(c.antigua, true);
  assert.equal(c.correlativo, 69); assert.equal(c.anio, "25");
  assert.equal(calcular(c).neto, 150.5);
  assert.equal(c.fechaCierre, "2025-04-02"); assert.equal(c.ocCliente, "4500123");
  const cc = centroDesdeCot(c, { hoy: c.fechaCierre });
  assert.equal(cc.codigo, "CC-6925"); assert.equal(cc.monto, 150.5); assert.equal(cc.fechaInicio, "2025-04-02");
  assert.deepEqual(cc.presupuesto.map((x) => x.categoria), ["Servicios", "Materiales"]);
});

test("cotizacionAntigua: un N° del año cuenta para el correlativo siguiente", () => {
  const c = cotizacionAntigua({ ...base, numero: "7526VP", fechaEmision: "2026-05-01", fechaCierre: "" }, { cots: [] });
  assert.equal(c.tipos, "VP"); assert.equal(c.fechaCierre, "2026-05-01");
  assert.equal(siguienteCorrelativo([c], "26", { ...CFG_DEFAULTS, numeracion: { inicial: { "26": 70 } } }), 76);
});

test("cotizacionAntigua: N° con otro formato se guarda tal cual, sin correlativo", () => {
  const c = cotizacionAntigua({ ...base, numero: "6925", fechaEmision: "2024-01-05", fechaCierre: "2024-02-01" }, { cots: [] });
  assert.equal(c.numero, "6925"); assert.equal(c.correlativo, 0);
});

test("cotizacionAntigua: avisa lo que falta, fechas al revés y duplicados", () => {
  assert.throws(() => cotizacionAntigua({ numero: "" }), /N° de la oferta.*cliente.*proyecto.*emisión.*monto/);
  assert.throws(() => cotizacionAntigua({ ...base, fechaCierre: "2025-01-01" }), /anterior a la emisión/);
  const ya = { id: "1", numero: "6925", revision: 1, titulo: "Otra", estado: "Ganada", fechaEmision: "2025-02-01" };
  assert.throws(() => cotizacionAntigua(base, { cots: [ya] }), /Ya existe la oferta N°6925 Rev.1/);
  assert.ok(cotizacionAntigua({ ...base, revision: 2 }, { cots: [ya] }));
});

test("asignarNumero: una antigua conserva su N° aunque se marquen otros tipos", () => {
  const c = { ...cotizacionAntigua(base, { cots: [] }), id: "9", tipos: "M" };
  assert.equal(asignarNumero(c, []).numero, "6925");
});
