import { test } from "node:test";
import assert from "node:assert/strict";
import {
  dvRut, normalizarRut, rutValido, parseMonto, buscarFecha, adivinarCategoria, leerXmlDte, esXmlDte, leerTextoDocumento,
  montoGasto, textoDocumento, documentoRepetido, gastosDeDocumento,
} from "../lector.js";

// Datos de ejemplo inventados (RUT con dígito verificador válido, empresas ficticias).
const RUT_PROV = `76.123.456-${dvRut("76123456")}`;

test("RUT: dígito verificador y formato", () => {
  assert.equal(dvRut("77756597"), "4");
  assert.equal(normalizarRut("77756597-4"), "77.756.597-4");
  assert.equal(normalizarRut("7.775.659-k"), "7.775.659-K");
  assert.ok(rutValido("77.756.597-4"));
  assert.ok(!rutValido("77.756.597-5"));
});

test("parseMonto: formatos chilenos", () => {
  assert.equal(parseMonto("$ 1.234.567"), 1234567);
  assert.equal(parseMonto("1.990"), 1990);
  assert.equal(parseMonto("31,5"), 31.5);
  assert.equal(parseMonto("1.234,50"), 1234.5);
  assert.equal(parseMonto("1,234.50"), 1234.5);
  assert.equal(parseMonto("-5.000"), -5000);
});

test("buscarFecha: con mes en palabras, con barras y en ISO", () => {
  assert.equal(buscarFecha("Fecha Emision: 28 de Noviembre del 2026"), "2026-11-28");
  assert.equal(buscarFecha("FECHA: 03/12/2026 14:22"), "2026-12-03");
  assert.equal(buscarFecha("03-12-26"), "2026-12-03");
  assert.equal(buscarFecha("2026-11-05"), "2026-11-05");
  assert.equal(buscarFecha("sin fecha"), "");
});

test("adivinarCategoria por palabras clave", () => {
  assert.equal(adivinarCategoria("CABLE THHN 2,5MM ROJO"), "Materiales");
  assert.equal(adivinarCategoria("Variador de frecuencia 75 kW"), "Equipos");
  assert.equal(adivinarCategoria("Petróleo diésel"), "Viáticos y traslados");
  assert.equal(adivinarCategoria("Servicio de montaje"), "Subcontratos");
  assert.equal(adivinarCategoria("Algo raro", "Otros"), "Otros");
});

const XML = `<?xml version="1.0" encoding="ISO-8859-1"?>
<EnvioDTE xmlns="http://www.sii.cl/SiiDte" version="1.0"><SetDTE ID="SetDoc">
<DTE version="1.0"><Documento ID="F512T33">
<Encabezado><IdDoc><TipoDTE>33</TipoDTE><Folio>512</Folio><FchEmis>2026-11-20</FchEmis></IdDoc>
<Emisor><RUTEmisor>${RUT_PROV.replace(/\./g, "")}</RUTEmisor><RznSoc>FERRETERIA EL PERNO &amp; CIA LTDA</RznSoc><GiroEmis>Ferreteria</GiroEmis></Emisor>
<Receptor><RUTRecep>77756597-4</RUTRecep><RznSocRecep>Absolute Control Spa</RznSocRecep></Receptor>
<Totales><MntNeto>100000</MntNeto><TasaIVA>19</TasaIVA><IVA>19000</IVA><MntTotal>119000</MntTotal></Totales></Encabezado>
<Detalle><NroLinDet>1</NroLinDet><NmbItem>CABLE THHN 2,5MM</NmbItem><DscItem>Rollo 100 m</DscItem><QtyItem>2</QtyItem><PrcItem>35000</PrcItem><MontoItem>70000</MontoItem></Detalle>
<Detalle><NroLinDet>2</NroLinDet><NmbItem>TERMINAL OJO 6MM</NmbItem><QtyItem>100</QtyItem><PrcItem>350</PrcItem><MontoItem>35000</MontoItem></Detalle>
<DscRcgGlobal><NroLinDR>1</NroLinDR><TpoMov>D</TpoMov><GlosaDR>Descuento cliente</GlosaDR><TpoValor>$</TpoValor><ValorDR>5000</ValorDR></DscRcgGlobal>
</Documento></DTE></SetDTE></EnvioDTE>`;

test("XML del SII: encabezado, totales e ítems con descuento global", () => {
  assert.ok(esXmlDte(XML));
  const r = leerXmlDte(XML);
  assert.equal(r.tipo, "Factura"); assert.equal(r.folio, "512"); assert.equal(r.fecha, "2026-11-20");
  assert.equal(r.proveedor, "FERRETERIA EL PERNO & CIA LTDA"); assert.equal(r.rut, RUT_PROV); assert.ok(r.rutValido);
  assert.equal(r.neto, 100000); assert.equal(r.iva, 19000); assert.equal(r.total, 119000);
  assert.equal(r.items.length, 3);
  assert.deepEqual(r.items[0], { descripcion: "CABLE THHN 2,5MM · Rollo 100 m", cantidad: 2, precio: 35000, monto: 70000 });
  assert.equal(r.items[2].monto, -5000);
  assert.equal(r.items.reduce((s, it) => s + it.monto, 0), montoGasto(r));
  assert.equal(textoDocumento(r), "Factura 512");
  assert.deepEqual(r.avisos, []);
});

test("XML: un archivo que no es DTE da un error claro", () => {
  assert.throws(() => leerXmlDte("<algo/>"), /SII/);
});

// Texto como sale de un PDF de factura electrónica (líneas reconstruidas por posición).
const PDF_FACTURA = `FERRETERIA EL PERNO LIMITADA
Giro: Venta de articulos de ferreteria
Casa Matriz: Av. Los Aromos 123, Santiago
R.U.T.: ${RUT_PROV}
FACTURA ELECTRONICA
N° 0018233
S.I.I. - SANTIAGO CENTRO
Fecha Emision: 28 de Noviembre del 2026
SEÑOR(ES): ABSOLUTE CONTROL SPA
R.U.T.: 77.756.597-4
GIRO: Servicios de ingenieria
Codigo   Descripcion   Cantidad   Precio   %Impto Adic.   %Desc.   Valor
10023   CABLE THHN 2,5MM ROJO   3   25.990   77.970
10411   PERNO HEX 3/8 X 2   50   120   6.000
20001   CINTA AISLANTE 3M   10   1.590   15.900
Forma de Pago: Credito
MONTO NETO $ 99.870
I.V.A. 19% $ 18.975
TOTAL $ 118.845
Timbre Electronico SII
Res. 80 de 2014 Verifique documento: www.sii.cl`;

test("PDF de factura: proveedor, RUT, folio, fecha, totales e ítems", () => {
  const r = leerTextoDocumento(PDF_FACTURA, { rutPropio: "77.756.597-4" });
  assert.equal(r.tipo, "Factura"); assert.equal(r.folio, "18233"); assert.equal(r.fecha, "2026-11-28");
  assert.equal(r.rut, RUT_PROV); assert.ok(r.rutValido);
  assert.equal(r.proveedor, "FERRETERIA EL PERNO LIMITADA");
  assert.equal(r.neto, 99870); assert.equal(r.iva, 18975); assert.equal(r.total, 118845);
  assert.equal(r.items.length, 3);
  assert.deepEqual(r.items.map((it) => it.monto), [77970, 6000, 15900]);
  assert.deepEqual(r.items.map((it) => it.cantidad), [3, 50, 10]);
  assert.match(r.items[0].descripcion, /CABLE THHN/);
  assert.equal(montoGasto(r), 99870);
});

// Boleta de supermercado/ferretería leída con OCR (con ruido típico).
const OCR_BOLETA = `COMERCIAL LOS ANDES S.A.
RUT: ${RUT_PROV.replace(/\./g, "")}
BOLETA ELECTRONICA
N° 4455667
Sucursal Quilicura  Caja 3
FECHA 01/12/2026 13:45
CINTA AISLANTE         2 x 1.990     3.980
GUANTES NITRILO              4.590
BENCINA 93 15 LT            19.350
TOTAL                      $ 27.920
EFECTIVO                     30.000
VUELTO                        2.080
El IVA de esta boleta es $ 4.458`;

test("Foto de boleta: total con IVA e ítems; el pago y el vuelto no son ítems", () => {
  const r = leerTextoDocumento(OCR_BOLETA, { rutPropio: "77.756.597-4" });
  assert.equal(r.tipo, "Boleta"); assert.equal(r.folio, "4455667"); assert.equal(r.fecha, "2026-12-01");
  assert.equal(r.proveedor, "COMERCIAL LOS ANDES S.A.");
  assert.equal(r.total, 27920);
  assert.deepEqual(r.items.map((it) => it.descripcion), ["CINTA AISLANTE", "GUANTES NITRILO", "BENCINA 93 15 LT"]);
  assert.deepEqual(r.items.map((it) => it.monto), [3980, 4590, 19350]);
  assert.equal(r.items[0].cantidad, 2); assert.equal(r.items[0].precio, 1990);
  assert.equal(montoGasto(r), 27920);
  assert.equal(adivinarCategoria(r.items[2].descripcion), "Viáticos y traslados");
});

test("Texto sin ítems ni totales: avisa lo que falta", () => {
  const r = leerTextoDocumento("hola\nmundo");
  assert.equal(r.items.length, 0);
  assert.ok(r.avisos.some((a) => /total/.test(a)));
  assert.ok(r.avisos.some((a) => /fecha/.test(a)));
});

test("Factura sólo con total: calcula neto e IVA", () => {
  const r = leerTextoDocumento(`PROVEEDOR UNO SPA\nRUT ${RUT_PROV}\nFACTURA ELECTRONICA N° 77\nFecha: 02/11/2026\nTOTAL 119.000`);
  assert.equal(r.neto, 100000); assert.equal(r.iva, 19000); assert.equal(r.folio, "77");
});

test("documentoRepetido: mismo RUT, tipo y folio en otro gasto", () => {
  const doc = { rut: RUT_PROV, codigoTipo: 33, folio: "018233" };
  const gastos = [{ id: "9", centro: "CC-1", documentoTributario: { rut: RUT_PROV.replace(/\./g, ""), codigoTipo: 33, folio: "18233" } }];
  assert.equal(documentoRepetido(doc, gastos).id, "9");
  assert.equal(documentoRepetido({ ...doc, folio: "1" }, gastos), null);
  assert.equal(documentoRepetido({ folio: "1" }, gastos), null);
});

test("gastosDeDocumento: un gasto por ítem o uno solo por el total", () => {
  const base = { centroId: "1", fecha: "2026-11-20", moneda: "CLP", proveedor: "Ferretería", documento: "Factura 512" };
  const items = [{ descripcion: "Cable", categoria: "Materiales", monto: 70000 }, { descripcion: "Terminal", categoria: "Materiales", monto: 35000 },
    { descripcion: "", monto: 10 }, { descripcion: "Descuento", categoria: "Materiales", monto: -5000 }];
  const sep = gastosDeDocumento(base, items, { separar: true, grupo: "g1" });
  assert.equal(sep.length, 3);
  assert.deepEqual(sep.map((g) => g.monto), [70000, 35000, -5000]);
  assert.equal(sep[0].itemDocumento, "1/3"); assert.equal(sep[0].documento, "Factura 512");
  const uno = gastosDeDocumento(base, items, { separar: false, categoria: "Materiales" });
  assert.equal(uno.length, 1); assert.equal(uno[0].monto, 100000); assert.equal(uno[0].descripcion, "Cable, Terminal, Descuento");
});

// Así sale el texto de un PDF real cuando el recuadro del RUT queda a la misma altura que la razón social.
const PDF_COLUMNAS = `FERRETERIA EL PERNO LIMITADA   R.U.T.: ${RUT_PROV}
Giro: Venta de articulos de ferreteria   FACTURA ELECTRONICA
Casa Matriz: Av. Los Aromos 123, Santiago
N° 18233
Fecha Emision: 28 de Noviembre del 2026
SEÑOR(ES): ABSOLUTE CONTROL SPA   R.U.T.: 77.756.597-4
Codigo   Descripcion   Cantidad   Precio   %Desc.   Valor
20001   CINTA AISLANTE 3M SUPER 33   10   1.590   15.900
30550   FLETE A FAENA   1   12.000   12.000
Forma de Pago: Credito 30 dias   MONTO NETO   $ 27.900
I.V.A. 19%   $ 5.301
TOTAL   $ 33.201`;

test("PDF con columnas: razón social junto al RUT, números dentro de la descripción y códigos de producto", () => {
  const r = leerTextoDocumento(PDF_COLUMNAS, { rutPropio: "77.756.597-4" });
  assert.equal(r.proveedor, "FERRETERIA EL PERNO LIMITADA");
  assert.equal(r.folio, "18233"); assert.equal(r.neto, 27900); assert.equal(r.total, 33201);
  assert.deepEqual(r.items.map((it) => [it.descripcion, it.cantidad, it.precio, it.monto]),
    [["CINTA AISLANTE 3M SUPER 33", 10, 1590, 15900], ["FLETE A FAENA", 1, 12000, 12000]]);
});

test("OCR: lee el folio aunque el símbolo N° salga como N* o No", () => {
  assert.equal(leerTextoDocumento("BOLETA ELECTRONICA\nN* 4455667\nTOTAL 1.000").folio, "4455667");
  assert.equal(leerTextoDocumento("BOLETA ELECTRONICA\nNo 991\nTOTAL 1.000").folio, "991");
});

test("OCR: folio con el símbolo mal leído (NS 4455667) en la línea bajo el tipo", () => {
  assert.equal(leerTextoDocumento("BOLETA ELECTRONICA\nNS 4455667\nTOTAL 1.000").folio, "4455667");
});
