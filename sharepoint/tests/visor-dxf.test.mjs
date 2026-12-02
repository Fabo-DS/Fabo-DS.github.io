import { test } from "node:test";
import assert from "node:assert/strict";
import { parseDxf, aplanar, encuadre, colorAci, esDxfBinario } from "../../compartido/visor-dxf.js";

const dxf = (...lineas) => lineas.flat().join("\n");
const sec = (nombre, ...cuerpo) => ["0", "SECTION", "2", nombre, ...cuerpo.flat(), "0", "ENDSEC"];
const MUESTRA = dxf(
  sec("HEADER", "9", "$INSUNITS", "70", "4"),
  sec("TABLES", "0", "TABLE", "2", "LAYER",
    "0", "LAYER", "2", "MUROS", "70", "0", "62", "1",
    "0", "LAYER", "2", "OCULTA", "70", "0", "62", "-3",
    "0", "ENDTAB"),
  sec("BLOCKS",
    "0", "BLOCK", "2", "PUERTA", "10", "0", "20", "0",
    "0", "LINE", "8", "0", "10", "0", "20", "0", "11", "1", "21", "0",
    "0", "ENDBLK"),
  sec("ENTITIES",
    "0", "LINE", "8", "MUROS", "10", "0", "20", "0", "11", "10", "21", "0",
    "0", "CIRCLE", "8", "OCULTA", "62", "3", "10", "5", "20", "5", "40", "2",
    "0", "LWPOLYLINE", "8", "MUROS", "90", "3", "70", "1", "10", "0", "20", "0", "10", "4", "20", "0", "42", "1", "10", "4", "20", "4",
    "0", "INSERT", "8", "MUROS", "2", "PUERTA", "10", "20", "20", "10", "41", "2", "42", "2", "50", "90",
    "0", "TEXT", "8", "MUROS", "10", "1", "20", "2", "40", "0.5", "1", "Sala %%c50",
    "0", "MTEXT", "8", "MUROS", "10", "3", "20", "4", "40", "0.25", "71", "1", "1", "{\\fArial|b0;Línea 1}\\PLínea 2"),
  "0", "EOF");

test("lee capas, bloques, entidades y unidades", () => {
  const d = parseDxf(MUESTRA);
  assert.equal(d.unidades, 4);
  assert.equal(d.capas.MUROS.color, 1);
  assert.equal(d.capas.OCULTA.visible, false);
  assert.ok(d.bloques.PUERTA);
  assert.deepEqual(d.entidades.map((e) => e.tipo), ["LINE", "CIRCLE", "LWPOLYLINE", "INSERT", "TEXT", "MTEXT"]);
});

test("aplana con colores por capa, bloques transformados y textos limpios", () => {
  const { prims, capas } = aplanar(parseDxf(MUESTRA));
  const lineas = prims.filter((p) => p.t === "l");
  assert.deepEqual(lineas[0].p, [0, 0, 10, 0]);
  assert.equal(lineas[0].color, "#ff0000");
  assert.equal(lineas[1].color, "#00ff00"); // color propio gana a la capa
  assert.ok(lineas[2].cerr && lineas[2].p.length > 8); // bulge = semicírculo teselado
  const puerta = lineas[3].p.map((v) => Math.round(v * 1e6) / 1e6);
  assert.deepEqual(puerta, [20, 10, 20, 12]); // escala 2 y giro 90°
  assert.equal(lineas[3].capa, "MUROS"); // capa 0 del bloque toma la del INSERT
  const textos = prims.filter((p) => p.t === "x");
  assert.equal(textos[0].s, "Sala Ø50");
  assert.equal(textos[1].s, "Línea 1\nLínea 2");
  assert.deepEqual(capas.map((c) => c.nombre), ["MUROS", "OCULTA"]);
});

test("encuadre y POLYLINE con vértices", () => {
  const d = parseDxf(dxf(sec("ENTITIES",
    "0", "POLYLINE", "8", "0", "66", "1", "70", "1",
    "0", "VERTEX", "10", "0", "20", "0", "0", "VERTEX", "10", "3", "20", "0", "0", "VERTEX", "10", "3", "20", "2",
    "0", "SEQEND"), "0", "EOF"));
  const { prims } = aplanar(d);
  assert.equal(prims.length, 1);
  assert.deepEqual(encuadre(prims), { x0: 0, y0: 0, x1: 3, y1: 2 });
});

test("colores ACI y DXF binario", () => {
  assert.equal(colorAci(10), "#ff0000");
  assert.equal(colorAci(11), "#ff7f7f");
  assert.equal(colorAci(12), "#cc0000");
  assert.equal(colorAci(30), "#ff7f00");
  assert.ok(esDxfBinario("AutoCAD Binary DXF\r\n\x1a\0"));
  assert.throws(() => parseDxf("AutoCAD Binary DXF\r\n"), /binario/);
});
