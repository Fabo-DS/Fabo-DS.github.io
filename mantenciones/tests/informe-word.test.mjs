// Generador del informe en Word (informe-word.js), con la plantilla ficticia de la demostración.
import { test } from "node:test";
import assert from "node:assert/strict";
import { reemplazarTexto, fijarFilasRevision, analizarBase, armarDocumento, marcarActualizarCampos, limpiarMarcadores, textoXml, medidaFoto, reemplazosComunes } from "../informe-word.js";
import { documento, estilos, piePagina } from "../plantilla-demo.js";

const parrafos = (xml) => (xml.match(/<w:p(?:\s[^>]*)?>(?:(?!<w:p[\s>])[\s\S])*?<\/w:p>/g) || []).map(textoXml);

test("reemplazarTexto: cambia texto partido en varias corridas y conserva el resto", () => {
  const p = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>N° 100_INFMAN_0</w:t></w:r><w:r><w:t>03</w:t></w:r><w:r><w:t xml:space="preserve"> REV.1</w:t></w:r></w:p>`;
  const x = reemplazarTexto(p, [[/100_INFMAN_003/g, "100_INFMAN_004"]]);
  assert.equal(textoXml(x), "N° 100_INFMAN_004 REV.1");
  assert.match(x, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">N° 100_INFMAN_004<\/w:t>/);
  assert.equal(reemplazarTexto(p, [[/nada/g, "x"]]), p);
  assert.equal(textoXml(reemplazarTexto(`<w:p><w:r><w:t>A &amp; B</w:t></w:r></w:p>`, [[/B/g, "<C>"]])), "A & <C>");
});

test("analizarBase: N°, documento anterior, período y conteos", () => {
  const b = analizarBase(documento(), estilos());
  assert.deepEqual({ numero: b.numero, anterior: b.anterior, periodo: b.periodo, actividades: b.actividades, ilustraciones: b.ilustraciones, tiene: b.tieneActividades },
    { numero: "100_INFMAN_003", anterior: "100_INFMAN_002", periodo: "2025-03", actividades: 1, ilustraciones: 1, tiene: true });
});

test("armarDocumento: portada, introducción, actividades nuevas, índices y FIN DOCUMENTO", () => {
  const datos = { numero: "100_INFMAN_006 REV.1", periodo: "2025-06", fecha: "30/06/2025", prep: "X.Y",
    actividades: [
      { area: "CHANCADO", titulo: "Cambio de fuente 24 V", texto: "Se cambia la fuente.\nSe prueba.", fotos: [{ rid: "r1", ancho: 800, alto: 600, pie: "Fuente nueva" }] },
      { area: "CHANCADO", titulo: "Respaldo TIA Portal", texto: "", columnas: 2, fotos: [{ rid: "r2", ancho: 800, alto: 600, pie: "A" }, { rid: "r3", ancho: 600, alto: 800, pie: "B" }] },
      { area: "FILTROS", titulo: "", texto: "", fotos: [] },
    ] };
  const r = armarDocumento(documento(), estilos(), datos);
  const t = parrafos(r.xml);
  assert.ok(t.includes("Periodo JUNIO 2025"));
  assert.ok(t.includes("Numero Documento: 100_INFMAN_006 REV.1"));
  assert.ok(t.includes("100_INFMAN_005 REV.1"), "el documento anterior es el número nuevo menos uno");
  assert.ok(t.some((x) => /mes de JUNIO del año 2025/.test(x)));
  assert.ok(!t.some((x) => /Actividad de ejemplo|mes anterior/.test(x)), "se borran las actividades de la base");
  assert.deepEqual(r.titulos.map((x) => x.texto), ["2.1 Cambio de fuente 24 V", "2.2 Respaldo TIA Portal", "2.3 Actividad 3"]);
  assert.deepEqual(r.figuras, ["Ilustración 1 Fuente nueva", "Ilustración 2 A", "Ilustración 3 B"]);
  assert.ok(t.includes("Se detallan actividades realizadas en área CHANCADO") && t.includes("Se detallan actividades realizadas en área FILTROS"));
  assert.equal((r.xml.match(/Se detallan actividades realizadas en área CHANCADO/g) || []).length, 1, "el área no se repite en actividades seguidas");
  assert.ok(t.includes("2.2 Respaldo TIA Portal") && t.includes("Ilustración 3 B"), "índice y tabla de ilustraciones con lo nuevo");
  assert.equal((r.xml.match(/w:dirty="true"/g) || []).length, 2, "los dos índices quedan marcados para actualizar");
  assert.ok(t.indexOf("FIN DOCUMENTO") > t.indexOf("Respaldo TIA Portal"));
  assert.equal((r.xml.match(/<w:tbl>/g) || []).length, (r.xml.match(/<\/w:tbl>/g) || []).length);
  assert.match(r.xml, /<w:tblGrid><w:gridCol w:w="5000"\/><w:gridCol w:w="5000"\/><\/w:tblGrid>/, "dos fotos por fila van en una tabla");
  assert.ok(t.includes("30/06/2025") && t.includes("X.Y") && t.includes("C.D"), "fila de revisión: fecha y preparado por cambian, lo vacío queda");
});

test("armarDocumento: sin el título de actividades, avisa", () => {
  assert.throws(() => armarDocumento(documento().replaceAll("Actividades realizadas", "Otra cosa"), estilos(), { actividades: [] }), /Actividades realizadas/);
});

test("pie de página y filas de revisión", () => {
  const x = reemplazosComunes(piePagina(), { numero: "100_INFMAN_004", periodo: "2025-04", fecha: "01/05/2025" }, analizarBase(documento(), estilos()));
  const t = parrafos(x);
  assert.ok(t.includes("01/05/2025") && t.includes("100_INFMAN_004") && !t.includes("28/03/2025"));
  assert.equal(fijarFilasRevision(`<w:tr><w:tc><w:p><w:r><w:t>Fecha</w:t></w:r></w:p></w:tc></w:tr>`, { fecha: "x" }).includes("x<"), false);
});

test("settings, marcadores y medidas de fotos", () => {
  const s = marcarActualizarCampos(`<w:settings><w:zoom/><w:compat/><w:rsids/></w:settings>`);
  assert.equal(s, `<w:settings><w:zoom/><w:updateFields w:val="true"/><w:compat/><w:rsids/></w:settings>`);
  assert.equal(marcarActualizarCampos(s), s);
  assert.equal(limpiarMarcadores(`<w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="b"/><w:bookmarkEnd w:id="3"/>`),
    `<w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/>`);
  assert.deepEqual(medidaFoto({ ancho: 1600, alto: 900 }, 1), [15 * 360000, Math.round(15 * 0.5625 * 360000)], "ancho completo: 15 cm");
  assert.deepEqual(medidaFoto({ ancho: 1600, alto: 1200 }, 1), [5280000, 11 * 360000], "sin pasar de 11 cm de alto");
  assert.equal(medidaFoto({ ancho: 1600, alto: 900 }, 2)[0], 8 * 360000, "dos por fila: 8 cm");
  const [vx, vy] = medidaFoto({ ancho: 600, alto: 1200 }, 1);
  assert.equal(vy, 11 * 360000); assert.equal(vx, 5.5 * 360000);
});
