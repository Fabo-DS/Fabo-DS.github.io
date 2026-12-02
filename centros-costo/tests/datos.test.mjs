import { test } from "node:test";
import assert from "node:assert/strict";
import {
  CFG_DEFAULTS, CATEGORIAS_GASTO, grupoPresupuesto, convertirGasto, validarGasto, resumenCentro, nivelMargen, tablero, rutaRespaldo, gastoACampos,
  claveGasto, filaCopiada, shareId,
} from "../datos.js";
import { valorEnFecha, TipoCambio, TipoCambioDemo } from "../tipo-cambio.js";
import { datosDemo } from "../demo.js";

const hoy = "2026-12-01";
const ccUF = { id: "1", codigo: "CC-7026VP", nombre: "Variadores", moneda: "UF", monto: 1000, cotizado: 1050,
  presupuesto: [{ categoria: "Servicios", monto: 500 }, { categoria: "Equipos", monto: 400 }, { categoria: "Materiales", monto: 100 }] };

test("convertirGasto: pesos a UF con el valor del día, y siempre su equivalencia en pesos", () => {
  const g = convertirGasto({ moneda: "CLP", monto: 1250000 }, ccUF, 39650);
  assert.equal(g.montoCLP, 1250000); assert.equal(g.montoCentro, 31.53); assert.equal(g.valorCentro, 39650); assert.equal(g.monedaCentro, "UF");
  const u = convertirGasto({ moneda: "UF", monto: 62, valorMoneda: 39650 }, ccUF, 0);
  assert.equal(u.montoCentro, 62); assert.equal(u.montoCLP, 2458300);
  // Dólares en un centro en UF: dólar → pesos → UF.
  const d = convertirGasto({ moneda: "USD", monto: 1000, valorMoneda: 950 }, ccUF, 39650);
  assert.equal(d.montoCLP, 950000); assert.equal(d.montoCentro, 23.96);
  // Centro en pesos: el monto del centro son los pesos.
  const p = convertirGasto({ moneda: "UF", monto: 10, valorMoneda: 39650.5 }, { ...ccUF, moneda: "CLP" }, 0);
  assert.equal(p.montoCentro, 396505); assert.equal(p.valorCentro, 1);
});

test("validarGasto: pide fecha, categoría, descripción, monto y valores de cambio", () => {
  const ok = convertirGasto({ centroId: "1", fecha: hoy, categoria: "Materiales", descripcion: " Cables ", moneda: "CLP", monto: 1000 }, ccUF, 39650);
  assert.equal(validarGasto(ok).descripcion, "Cables");
  assert.throws(() => validarGasto({ ...ok, descripcion: "" }), /descripción/);
  assert.throws(() => validarGasto({ ...ok, monto: 0 }), /mayor que cero/);
  assert.throws(() => validarGasto({ ...ok, categoria: "Comida" }), /categoría/);
  assert.throws(() => validarGasto({ ...ok, fecha: "" }), /fecha/);
  assert.throws(() => validarGasto(convertirGasto({ ...ok }, ccUF, 0)), /valor del UF/);
  assert.throws(() => validarGasto(convertirGasto({ ...ok, moneda: "USD", valorMoneda: 0 }, ccUF, 39650)), /valor del USD/);
});

test("resumenCentro: utilidad = adjudicado − gastado, margen, consumo y presupuesto por grupo", () => {
  const gastos = [
    convertirGasto({ centroId: "1", categoria: "Equipos", moneda: "UF", monto: 300, valorMoneda: 39650 }, ccUF, 39650),
    convertirGasto({ centroId: "1", categoria: "Mano de obra", moneda: "UF", monto: 200, valorMoneda: 39650 }, ccUF, 39650),
    convertirGasto({ centroId: "1", categoria: "Viáticos y traslados", moneda: "CLP", monto: 396500 }, ccUF, 39650),
    convertirGasto({ centroId: "otro", categoria: "Equipos", moneda: "UF", monto: 999, valorMoneda: 39650 }, ccUF, 39650),
  ];
  const r = resumenCentro(ccUF, gastos);
  assert.equal(r.gastado, 510); assert.equal(r.utilidad, 490); assert.equal(r.margen, 0.49); assert.equal(r.nivel, "ok");
  assert.equal(r.cotizado, 1050); assert.equal(r.descuento, 50); assert.equal(r.nGastos, 3);
  assert.equal(r.gastadoCLP, 300 * 39650 + 200 * 39650 + 396500);
  assert.deepEqual(r.porGrupo.map((g) => [g.grupo, g.gastado, g.presupuesto]), [["Equipos", 300, 400], ["Materiales", 0, 100], ["Servicios", 210, 500]]);
  assert.deepEqual(r.porCategoria.map((x) => x.categoria), ["Equipos", "Mano de obra", "Viáticos y traslados"]);
  // El cotizado sale de la oferta cuando está disponible.
  const cot = { moneda: "UF", ivaPct: 19, items: [{ cantidad: 1, precio: 1100 }] };
  assert.equal(resumenCentro(ccUF, [], cot).cotizado, 1100);
  assert.equal(resumenCentro({ ...ccUF, monto: 0 }, []).margen, null);
});

test("nivelMargen: verde desde el aviso, amarillo bajo él y rojo con pérdida", () => {
  assert.equal(nivelMargen(0.15), "ok"); assert.equal(nivelMargen(0.149), "warn"); assert.equal(nivelMargen(0), "warn");
  assert.equal(nivelMargen(-0.01), "bad"); assert.equal(nivelMargen(null), "off");
  assert.equal(nivelMargen(0.2, { centrosCosto: { margenAviso: 25 } }), "warn");
});

test("grupoPresupuesto y categorías", () => {
  assert.equal(CATEGORIAS_GASTO.length, 6);
  assert.equal(grupoPresupuesto("Equipos"), "Equipos"); assert.equal(grupoPresupuesto("Materiales"), "Materiales");
  assert.equal(grupoPresupuesto("Subcontratos"), "Servicios"); assert.equal(grupoPresupuesto("Otros"), "Servicios");
});

test("tablero: filtra por estado, cliente y búsqueda; totales por moneda", () => {
  const { centros, gastos, cotizaciones } = datosDemo(hoy);
  const enCurso = tablero(centros, gastos, cotizaciones, { filtro: { estado: "Activo" } });
  assert.equal(enCurso.filas.length, 2);
  assert.deepEqual(Object.keys(enCurso.totales), ["UF"]);
  const todos = tablero(centros, gastos, cotizaciones);
  assert.equal(todos.filas.length, 3);
  assert.equal(todos.totales.CLP.utilidad, 18500000 - (8100000 + 9400000 + 1700000));
  assert.equal(todos.totales.CLP.margen < 0, true);
  assert.equal(tablero(centros, gastos, cotizaciones, { filtro: { q: "oxiquim" } }).filas.length, 1);
  assert.equal(tablero(centros, gastos, cotizaciones, { filtro: { cliente: "Pucobre" } }).filas[0].cc.codigo, centros[1].codigo);
});

test("rutaRespaldo: en la biblioteca del sitio de administración, carpeta del centro, en Gastos", () => {
  assert.equal(rutaRespaldo(ccUF, hoy, "factura 1/2.pdf"), "Centros de costo/CC-7026VP - Variadores/Gastos/2026-12-01 factura 1 2.pdf");
});

test("migración: filaCopiada cambia el centro al id nuevo (columna y Datos) y claveGasto no depende del id", () => {
  const f = { id: "7", Title: "Cables", CentroId: "3", Centro: "CC-1", Fecha: hoy, Monto: "10", Moneda: "CLP", Datos: JSON.stringify({ centroId: "3", proveedor: "X" }), "@odata.etag": "x" };
  const c = filaCopiada(f, ["CentroId", "Centro", "Fecha", "Monto", "Moneda", "Datos"], { 3: "41" });
  assert.equal(c.CentroId, "41"); assert.equal(JSON.parse(c.Datos).centroId, "41"); assert.equal(JSON.parse(c.Datos).proveedor, "X");
  assert.equal(c.id, undefined); assert.equal(c["@odata.etag"], undefined);
  assert.equal(claveGasto(f), claveGasto({ ...f, id: "99", CentroId: "41" }));
  assert.notEqual(claveGasto(f), claveGasto({ ...f, Monto: "11" }));
  // Un centro se copia tal cual (sin CentroId).
  assert.deepEqual(filaCopiada({ Title: "Variadores", Codigo: "CC-1", Monto: 1000 }, ["Codigo", "Monto", "Estado"]), { Title: "Variadores", Codigo: "CC-1", Monto: "1000" });
});

test("shareId: formato u!base64url de Graph", () => {
  assert.equal(shareId("https://onedrive.live.com/redir?resid=1231244193912!12&authKey=1201919!12921!1"),
    "u!aHR0cHM6Ly9vbmVkcml2ZS5saXZlLmNvbS9yZWRpcj9yZXNpZD0xMjMxMjQ0MTkzOTEyITEyJmF1dGhLZXk9MTIwMTkxOSExMjkyMSEx");
});

test("gastoACampos: columnas de texto para SharePoint y el resto en Datos", () => {
  const f = gastoACampos({ id: "9", centroId: 4, centro: "CC-1", descripcion: "Cables", fecha: hoy, categoria: "Materiales", moneda: "CLP", monto: 10, montoCLP: 10, montoCentro: 0, respaldo: { url: "u" } });
  assert.equal(f.Title, "Cables"); assert.equal(f.CentroId, "4"); assert.equal(f.Respaldo, "u"); assert.equal(f.MontoCentro, "0");
  assert.equal(JSON.parse(f.Datos).id, undefined);
});

test("valorEnFecha: el del día o el último publicado antes (fines de semana)", () => {
  const serie = [{ fecha: "2026-11-27T03:00:00.000Z", valor: 950 }, { fecha: "2026-11-30T03:00:00.000Z", valor: 955 }, { fecha: "2026-12-01T03:00:00.000Z", valor: 948 }];
  assert.deepEqual(valorEnFecha(serie, "2026-12-01"), { fecha: "2026-12-01", valor: 948 });
  assert.deepEqual(valorEnFecha(serie, "2026-11-29"), { fecha: "2026-11-27", valor: 950 });
  assert.equal(valorEnFecha(serie, "2026-11-01"), null);
});

test("TipoCambio: lee la serie del año una vez y usa el año anterior a principios de enero", async () => {
  const pedidos = [];
  const fetchFn = async (u) => { pedidos.push(u); const anio = u.split("/").pop();
    const serie = anio === "2027" ? [{ fecha: "2027-01-05T03:00:00.000Z", valor: 960 }] : [{ fecha: "2026-12-30T03:00:00.000Z", valor: 951 }];
    return { ok: true, json: async () => ({ serie }) }; };
  const tc = new TipoCambio({ fuente: "https://x.test/api/", fetchFn });
  assert.equal((await tc.valor("USD", "2027-01-06")).valor, 960);
  assert.equal((await tc.valor("USD", "2027-01-02")).valor, 951);
  assert.equal((await tc.valor("USD", "2027-01-07")).valor, 960);
  assert.deepEqual(pedidos, ["https://x.test/api/dolar/2027", "https://x.test/api/dolar/2026"]);
  assert.equal((await tc.valor("CLP", hoy)).valor, 1);
  const malo = new TipoCambio({ fetchFn: async () => ({ ok: false, status: 500 }) });
  assert.equal(await malo.valor("UF", hoy), null);
  assert.equal((await new TipoCambioDemo().valor("UF", hoy)).valor, 39650.12);
});

test("config: la lista de gastos y el aviso de margen tienen valor por defecto", () => {
  assert.equal(CFG_DEFAULTS.listas.gastos, "GastosCC");
  assert.equal(CFG_DEFAULTS.listas.centros, "CentrosCosto");
  assert.equal(CFG_DEFAULTS.centrosCosto.margenAviso, 15);
});
