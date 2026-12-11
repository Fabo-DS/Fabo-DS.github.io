import { test } from "node:test";
import assert from "node:assert/strict";
import { textosCompartidos, celdasDeHoja, registrosHistorico, parseFecha, prepararImportacion, buscarCliente, foliosFaltantes, ORIGEN_HISTORICO, MEDIO_HISTORICO } from "../importar.js";
import { estadoFactura, validarFactura, ESTADOS_FACT } from "../datos.js";

// Datos ficticios con la forma de la planilla "FACTURAS EMITIDAS" (encabezado en la fila 2, datos desde la 6).
const hoy = "2026-12-10";
const S = ["RUT", "RAZON SOCIAL", "FOLIO", "FECHA DE EMISIÓN", "FECHA DE VENCIMIENTO ", "MONTO TOTAL", "MONTO CON RETENCION", "TIPO DE SERVICIO ", "DETALLE ", "N° COTIZACION", "OC",
  "ESTADO DE PAGO", "FECHA DE RECEPCIÓN DEL PAGO ", "DIAS DE ATRASO", "MINERA DEL NORTE S A", "PAGADA", "VENCIDA", "PENDIENTE", "lunes, 16 de noviembre de 2026", "Servicio &amp; mantención", "13-02-206"];
const sst = `<sst>${S.map((t) => `<si><t xml:space="preserve">${t}</t></si>`).join("")}<si><r><t>AGUAS </t></r><r><t>DEL VALLE SPA</t></r></si></sst>`;
const c = (ref, v, t) => (t === "s" ? `<c r="${ref}" t="s"><v>${v}</v></c>` : t === "str" ? `<c r="${ref}" t="str"><f>IF(1,1)</f><v>${v}</v></c>` : `<c r="${ref}"><v>${v}</v></c>`);
const hoja = `<worksheet><sheetData>
  <row r="2">${["B", "D", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q"].map((col, i) => c(`${col}2`, [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13][i], "s")).join("")}</row>
  <row r="6">${c("D6", 14, "s")}${c("F6", 101)}${c("G6", 46150)}${c("I6", 1190000)}${c("L6", 19, "s")}<c r="N6" t="inlineStr"><is><t>OCE - 000001</t></is></c>${c("O6", "PAGADA", "str")}${c("P6", 46170)}</row>
  <row r="7">${c("D7", 21, "s")}${c("F7", 103)}${c("G7", 45900)}${c("I7", 2380000)}${c("O7", "VENCIDA", "str")}</row>
  <row r="8">${c("D8", 14, "s")}${c("F8", 104)}${c("G8", 18, "s")}${c("I8", 595000)}<c r="O8" t="inlineStr"><is><t>PENDIENTE</t></is></c></row>
  <row r="9">${c("D9", 14, "s")}${c("F9", 105)}${c("G9", 46000)}${c("I9", 1190000)}${c("O9", "PAGADA", "str")}${c("P9", 20, "s")}</row>
  <row r="10">${c("D10", 14, "s")}${c("F10", 106)}${c("G10", 46100)}${c("I10", 1190000)}${c("O10", "PAGADA", "str")}${c("P10", 46000)}</row>
  <row r="11">${c("D11", 14, "s")}${c("F11", 107)}${c("G11", 46000)}${c("I11", 11900000)}${c("J11", 11400000)}${c("O11", "PAGADA", "str")}${c("P11", 46030)}</row>
  <row r="12">${c("D12", 14, "s")}${c("F12", 108)}${c("G12", 46364)}${c("I12", 1190000)}${c("O12", "PENDIENTE", "str")}</row>
  <row r="20"><c r="S20" t="s"><v>16</v></c><c r="U20"><v>5</v></c></row>
</sheetData></worksheet>`;

const leer = () => registrosHistorico(celdasDeHoja(hoja, textosCompartidos(sst)));

test("lee textos compartidos (también con formato) y celdas con fórmula, número y texto en línea", () => {
  const t = textosCompartidos(sst);
  assert.equal(t[19], "Servicio & mantención");
  assert.equal(t.at(-1), "AGUAS DEL VALLE SPA");
  const f = celdasDeHoja(hoja, t);
  assert.equal(f[6][3], "MINERA DEL NORTE S A");
  assert.equal(f[6][14], "PAGADA");
  assert.equal(f[8][14], "PENDIENTE");
  assert.equal(f[6][5], 101);
});

test("registrosHistorico: encuentra el encabezado, mapea columnas y salta filas sin factura", () => {
  const { encabezado, columnas, registros } = leer();
  assert.equal(encabezado, 2);
  assert.equal(columnas.folio, "F"); assert.equal(columnas.fechaPago, "P"); assert.equal(columnas.estadoExcel, "O"); assert.equal(columnas.cotizacion, "M");
  assert.equal(registros.length, 7);
  assert.equal(registros[0].cliente, "MINERA DEL NORTE S A");
  assert.throws(() => registrosHistorico({ 1: { 0: "hola" } }), /encabezados/);
});

test("parseFecha: serial de Excel, texto dd-mm-aaaa, texto largo en español y año mal escrito", () => {
  assert.deepEqual(parseFecha(46150), { iso: "2026-05-08" });
  assert.equal(parseFecha("05-08-2026").iso, "2026-08-05");
  assert.equal(parseFecha("lunes, 16 de noviembre de 2026").iso, "2026-11-16");
  assert.equal(parseFecha("viernes, 27 de noviembre de 2026").texto, true);
  const mal = parseFecha("13-02-206");
  assert.equal(mal.iso, null); assert.equal(mal.sugerencia, "2026-02-13");
  assert.equal(parseFecha("31-02-2026").iso, null);
  assert.deepEqual(parseFecha(""), { iso: "" });
});

test("buscarCliente: calza la razón social del Excel con la cartera aunque cambien S.A., SpA o tildes", () => {
  const cartera = [{ id: "c1", nombre: "Minera del Norte" }, { id: "c2", nombre: "Aguas del Valle" }];
  assert.equal(buscarCliente("MINERA DEL NORTE S A", cartera)?.id, "c1");
  assert.equal(buscarCliente("Aguas del Valle SpA", cartera)?.id, "c2");
  assert.equal(buscarCliente("Otra Empresa", cartera), null);
});

test("prepararImportacion: facturas históricas con pago, estado recalculado, errores y facturas ya cargadas", () => {
  const { registros } = leer();
  const r = prepararImportacion(registros, { hoy, plazoDias: 30, iva: 19, clientes: [{ id: "c1", nombre: "Minera del Norte" }],
    existentes: [{ folio: "104" }], quien: { email: "fin@x.cl", name: "Finanzas" } });
  const por = Object.fromEntries(r.filas.map((x) => [x.folio, x]));
  // 101: pagada, con su pago por el total; cliente de la cartera; OC limpia.
  assert.equal(por["101"].accion, "cargar"); assert.equal(por["101"].estado, ESTADOS_FACT.PAGADA);
  assert.equal(por["101"].factura.origen, ORIGEN_HISTORICO); assert.equal(por["101"].factura.clienteId, "c1"); assert.equal(por["101"].factura.cliente, "Minera del Norte");
  assert.equal(por["101"].factura.oc, "OCE-000001"); assert.equal(por["101"].factura.neto, 1000000); assert.equal(por["101"].factura.iva, 190000);
  assert.equal(por["101"].pago.monto, 1190000); assert.equal(por["101"].pago.medio, MEDIO_HISTORICO); assert.equal(por["101"].pago.fecha, "2026-05-28");
  assert.equal(por["101"].factura.estadoPago, "Servicio & mantención");
  // 103: vencida → por revisar.
  assert.equal(por["103"].estado, ESTADOS_FACT.VENCIDA); assert.equal(por["103"].factura.porRevisar, true);
  // 104: ya está en Finanzas.
  assert.equal(por["104"].accion, "existe");
  // 105: año del pago mal escrito: se usa la sugerencia con aviso.
  assert.equal(por["105"].fechaPago, "2026-02-13"); assert.ok(por["105"].problemas.some((p) => p.nivel === "aviso" && /13-02-2026/.test(p.msg)));
  // 106: pago antes de la emisión: error, y se corrige.
  assert.equal(por["106"].accion, "error");
  const r2 = prepararImportacion(registros, { hoy, correcciones: { 10: { fechaPago: "2026-04-01" } } });
  assert.equal(r2.filas.find((x) => x.folio === "106").accion, "cargar");
  // 107: retención del mandante: el pago es lo que llegó al banco; la diferencia queda por cobrar aparte.
  const f107 = por["107"];
  assert.equal(f107.factura.retencion, 500000); assert.equal(f107.factura.retencionPct, 5); assert.equal(f107.pago.monto, 11400000);
  const e107 = estadoFactura({ ...f107.factura, id: "x" }, [{ ...f107.pago, facturaId: "x" }], hoy);
  assert.equal(e107.estado, ESTADOS_FACT.PAGADA); assert.equal(e107.retencion, 500000); assert.equal(e107.saldo, 0);
  // 108: sin fecha de corte, se carga aunque sea de esta semana.
  assert.equal(por["108"].accion, "cargar");
  // Cuadre contra la columna de estado del Excel.
  assert.equal(r.cuadre.excel.facturado, r.cuadre.app.facturado);
  assert.equal(r.cuadre.app.retencion, 500000);
  assert.deepEqual(r.conteo, { cargar: 5, pagar: 0, error: 1, existe: 1, avisos: 3 });
  // Una factura histórica sin centro pasa la validación (la identifica el cliente).
  assert.equal(validarFactura(por["103"].factura, [], hoy).folio, "103");
  assert.throws(() => validarFactura({ ...por["103"].factura, origen: "App" }, [], hoy), /centro de costo/);
});

test("prepararImportacion: folio repetido en el archivo es error en ambas filas", () => {
  const regs = [{ fila: 6, folio: 5, cliente: "A", emision: 46000, total: 100 }, { fila: 7, folio: 5, cliente: "A", emision: 46001, total: 100 }];
  const r = prepararImportacion(regs, { hoy });
  assert.deepEqual(r.filas.map((x) => x.accion), ["error", "error"]);
  assert.deepEqual(foliosFaltantes([{ folio: "3" }, { folio: "6" }]), [4, 5]);
});

test("volver a importar a diario: agrega el pago anotado después en el Excel a la factura del histórico ya cargada", () => {
  const regs = [{ fila: 6, folio: 9, cliente: "A", emision: 46000, total: 1190000, fechaPago: 46100 }, { fila: 7, folio: 10, cliente: "A", emision: 46000, total: 1190000, fechaPago: 46100 },
    { fila: 8, folio: 11, cliente: "A", emision: 46000, total: 1190000 }];
  const existentes = [{ id: "h9", folio: "9", origen: "Histórico", total: 1190000 }, { id: "h10", folio: "10", origen: "Histórico", total: 1190000 }, { id: "a11", folio: "11", origen: "App", total: 1190000 }];
  const r = prepararImportacion(regs, { hoy, existentes, pagos: [{ facturaId: "h10", monto: 1190000 }] });
  assert.deepEqual(r.filas.map((x) => x.accion), ["pagar", "existe", "existe"]);
  assert.equal(r.filas[0].pago.facturaId, "h9"); assert.equal(r.filas[0].factura.id, "h9");
  assert.equal(r.conteo.pagar, 1);
});

test("vencidas: las de 2026 se avisan; las anteriores quedan por revisar y fuera del correo", async () => {
  const { pendientes, avisosDelDia, facturaACampos } = await import("../datos.js");
  // 46030 = 08-01-2026; 45900 = 01-09-2025.
  const regs = [{ fila: 6, folio: 1, cliente: "A", emision: 46030, total: 1190000 }, { fila: 7, folio: 2, cliente: "A", emision: 45900, total: 1190000 }];
  const r = prepararImportacion(regs, { hoy });
  const [nueva, vieja] = r.filas.map((x) => ({ ...x.factura, id: `f${x.folio}` }));
  assert.equal(nueva.porRevisar, undefined); assert.equal(vieja.porRevisar, true);
  assert.deepEqual(pendientes([nueva, vieja], [], [], {}, hoy).map((a) => a.ref.folio), ["1"]);
  assert.equal(facturaACampos(vieja, [], hoy).Avisar, "No"); assert.equal(facturaACampos(nueva, [], hoy).Avisar, "Sí");
  assert.ok(avisosDelDia([vieja], [], [], { repetirCadaDias: 1 }, hoy).length === 0);
});

test("sugerirCentro: por OC del centro o por el número de la cotización escrito en el detalle", async () => {
  const { sugerirCentro, numerosCotizacion } = await import("../importar.js");
  const centros = [{ id: "a", codigo: "CC-7026VP", numero: "7026VP", oc: "OCE-000010108", clienteNombre: "Minera Sur" },
    { id: "b", codigo: "CC-6926VPE", numero: "6926VPE", oc: "OC 4500123987", clienteNombre: "Aguas del Valle" },
    { id: "c", codigo: "CC-0526P", cotId: "q1", oc: "", clienteNombre: "Minera Sur" }, { id: "d", codigo: "CC-0526PM", numero: "0526PM", clienteNombre: "Otra" }];
  assert.deepEqual(numerosCotizacion("6926VPE_INTEGRACIÓN 12 FILTROS", "MTTO / OCT 2026", "0526P_M4TS.REV2", "200CV08"), ["6926", "0526"]);
  assert.equal(sugerirCentro({ oc: "OCE - 000010108" }, centros)?.centro.id, "a");
  assert.equal(sugerirCentro({ oc: "4500123987" }, centros)?.por, "OC");
  assert.equal(sugerirCentro({ detalle: "6926VPE_INTEGRACIÓN" }, centros)?.centro.id, "b");
  assert.equal(sugerirCentro({ cotizacion: "7026P", oc: "OCE-1" }, centros)?.por, "cotización");
  // Dos centros con 0526: gana el del mismo cliente; sin cliente, no se sugiere.
  assert.equal(sugerirCentro({ oc: "0526P_M4TS.REV2", cliente: "MINERA SUR" }, centros)?.centro.id, "c");
  assert.equal(sugerirCentro({ oc: "0526P_M4TS.REV2" }, centros), null);
  assert.equal(sugerirCentro({ detalle: "MANTENCION SIST DE CONTROL OCT 2026" }, centros), null);
  // En la importación, la factura y su pago quedan con el centro sugerido, salvo que elijan otro.
  const regs = [{ fila: 6, folio: 1, cliente: "Minera Sur", emision: 46000, total: 1190000, oc: "OCE-000010108", fechaPago: 46020 }];
  const r = prepararImportacion(regs, { hoy, centros });
  assert.equal(r.filas[0].factura.centroId, "a"); assert.equal(r.filas[0].factura.centro, "CC-7026VP"); assert.equal(r.filas[0].pago.centroId, "a");
  assert.equal(prepararImportacion(regs, { hoy, centros, centroElegido: { 6: "" } }).filas[0].factura.centroId, "");
});
