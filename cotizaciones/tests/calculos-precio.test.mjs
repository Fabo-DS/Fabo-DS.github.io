import { test } from "node:test";
import assert from "node:assert/strict";
import { utilidad, importacion, convertir, leerNumero, redondear } from "../calculos-precio.js";

const cerca = (a, b, eps = 1e-6) => assert.ok(Math.abs(a - b) < eps, `${a} ≈ ${b}`);

test("leerNumero: formato chileno y punto decimal", () => {
  assert.equal(leerNumero("1.500.000"), 1500000);
  assert.equal(leerNumero("1.234,5"), 1234.5);
  assert.equal(leerNumero("12,5"), 12.5);
  assert.equal(leerNumero("12.5"), 12.5);
  assert.equal(leerNumero("$ 2.000"), 2000);
  assert.equal(leerNumero(""), 0);
  assert.equal(leerNumero("abc"), 0);
});

test("utilidad: margen, recargo y precio quedan coherentes", () => {
  const m = utilidad({ costo: 75, fijo: "margen", margen: 25, ivaPct: 19 });
  cerca(m.precio, 100); cerca(m.markup, 100 / 3); cerca(m.utilidadUnit, 25); cerca(m.iva, 19); cerca(m.totalConIva, 119);
  const k = utilidad({ costo: 100, fijo: "markup", markup: 30, cantidad: 3 });
  cerca(k.precio, 130); cerca(k.utilidad, 90); cerca(k.venta, 390); cerca(k.margen, 30 / 1.3);
  const p = utilidad({ costo: 80, fijo: "precio", precio: "100" });
  cerca(p.margen, 20); cerca(p.markup, 25);
  const g = utilidad({ costo: 100, gastosPct: 10, fijo: "markup", markup: 0 });
  cerca(g.costoUnit, 110); cerca(g.precio, 110);
  assert.equal(utilidad({ costo: 10, margen: 100 }).valido, false);
  cerca(utilidad({ costo: 100, fijo: "precio", precio: 90 }).margen, -100 / 9);
});

test("importacion: CIF con seguro presunto, arancel 6 %, IVA aparte del costo", () => {
  const r = importacion({ fob: 1000, flete: 200, seguroPresunto: true, tc: 950, arancelPct: 6, ivaPct: 19, gastos: ["150.000", 50000], cantidad: 10 });
  cerca(r.seguro, 24); cerca(r.cif, 1224); cerca(r.cifCLP, 1162800);
  cerca(r.arancel, 69768); cerca(r.iva, (1162800 + 69768) * 0.19);
  cerca(r.costo, 1162800 + 69768 + 200000); cerca(r.unitario, r.costo / 10); cerca(r.desembolso, r.costo + r.iva);
  const s = importacion({ fob: 1000, seguroPresunto: false, seguro: 5, tc: 1, arancelPct: 0 });
  cerca(s.cif, 1005); cerca(s.arancel, 0);
});

test("convertir y redondear", () => {
  cerca(convertir(39650, "CLP", "UF", { UF: 39650 }), 1);
  cerca(convertir(10, "USD", "UF", { USD: 950, UF: 38000 }), 0.25);
  assert.equal(convertir(10, "USD", "UF", { USD: 950 }), null);
  assert.equal(convertir(7, "UF", "UF", {}), 7);
  assert.equal(redondear(39.425, 2), 39.43);
  assert.equal(redondear(1234.5, 0), 1235);
});
