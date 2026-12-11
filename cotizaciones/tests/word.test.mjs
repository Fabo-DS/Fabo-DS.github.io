import { test } from "node:test";
import assert from "node:assert/strict";
import { unirCorridas, reemplazar, repetirFilas, bloque, bloquesTexto, xmlSecciones, valoresWord, rellenarDocumento, medidaLogo, nombreArchivo } from "../word.js";
import { CFG_DEFAULTS } from "../datos.js";
import { datosDemo } from "../demo.js";

const p = (t, ppr = "") => `<w:p>${ppr}<w:r><w:rPr><w:b/></w:rPr><w:t>${t}</w:t></w:r></w:p>`;

test("unirCorridas junta un marcador partido por Word", () => {
  const x = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>N°{{NUM</w:t></w:r><w:r><w:t>ERO}}</w:t></w:r></w:p>`;
  assert.equal(unirCorridas(x), `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">N°{{NUMERO}}</w:t></w:r></w:p>`);
  assert.equal(unirCorridas(p("{{A}}")), p("{{A}}"));
});

test("reemplazar: texto escapado y listas que repiten el párrafo", () => {
  assert.equal(reemplazar(p("N°{{N}} <x>"), { N: "6 & 7" }), p("N°6 &amp; 7 <x>"));
  assert.equal(reemplazar(p("{{L}}"), { L: ["a", "b"] }), p("a") + p("b"));
  assert.equal(reemplazar(p("{{L}}"), { L: [] }), p(""));
  assert.equal(reemplazar(p("{{OTRO}}"), {}), p("{{OTRO}}"));
});

test("repetirFilas y bloque", () => {
  const tr = `<w:tr>${p("{{I.N}}")}${p("{{I.DESC}}")}</w:tr>`;
  const out = repetirFilas(`<w:tbl>${tr}</w:tbl>`, "I", [{ N: "1", DESC: ["x", "y"] }, { N: "2", DESC: ["z"] }]);
  assert.equal(out, `<w:tbl><w:tr>${p("1")}${p("x")}${p("y")}</w:tr><w:tr>${p("2")}${p("z")}</w:tr></w:tbl>`);
  const doc = p("antes") + p("{{#B}}") + p("dentro") + p("{{/B}}") + p("después");
  assert.equal(bloque(doc, "B", () => null), p("antes") + p("después"));
  assert.equal(bloque(doc, "B", (i) => i), p("antes") + p("dentro") + p("después"));
});

test("bloquesTexto: párrafos, viñetas y subtítulos", () => {
  assert.deepEqual(bloquesTexto("Uno\ndos\n\n- a\n• b\n-\n## Sub\nTres"), [
    { tipo: "texto", texto: "Uno dos" }, { tipo: "vineta", texto: "a" }, { tipo: "vineta", texto: "b" },
    { tipo: "subtitulo", texto: "Sub" }, { tipo: "texto", texto: "Tres" }]);
});

test("xmlSecciones usa los párrafos muestra", () => {
  const interior = p("{{S.TITULO}}", "<w:pPr><w:pStyle w:val=\"Ttulo1\"/></w:pPr>") + p("{{S.TEXTO}}") + p("{{S.VINETA}}");
  const out = xmlSecciones(interior, [{ titulo: "Exclusiones", texto: "Se excluye:\n- A" }]);
  assert.ok(out.startsWith(`<w:p><w:pPr><w:pStyle w:val="Ttulo1"/></w:pPr>`));
  assert.ok(out.includes("<w:t>Exclusiones</w:t>") && out.includes("<w:t>Se excluye:</w:t>") && out.includes("<w:t>A</w:t>"));
});

test("valoresWord y documento completo sin marcadores pendientes", () => {
  const d = datosDemo("2026-12-01");
  const c = d.cotizaciones[0];
  const v = valoresWord(c, { cfg: CFG_DEFAULTS, equipo: d.equipo });
  assert.equal(v.vals.NUMERO, "6126PM"); assert.equal(v.vals.ATENCION, "Andrés Rojas");
  assert.equal(v.vals.TOTAL_NETO, "693,03 UF"); assert.equal(v.vals.DURACION, "11 semanas");
  assert.deepEqual(v.vals.TELEFONOS, ["+56 9 2222 2222", "+56 9 1111 1111"]);
  assert.equal(v.items.length, 4); assert.equal(v.items[3].TOTAL, "Opcional");
  assert.equal(v.vals.IVA_TXT, "VALOR NETO NO INCLUYE I.V.A. 19%");
  const plantilla = p("{{NUMERO}}") + p("{{LOGO_CLIENTE}}") + p("{{#SECCIONES}}") + p("{{S.TITULO}}") + p("{{S.TEXTO}}") + p("{{/SECCIONES}}")
    + p("{{#HITOS}}") + `<w:tbl><w:tr>${p("{{H.NOMBRE}}")}</w:tr></w:tbl>` + p("{{/HITOS}}") + `<w:tbl><w:tr>${p("{{I.DESC}}")}</w:tr></w:tbl>`;
  const out = rellenarDocumento(plantilla, v, { rid: "rId9", cx: 100, cy: 50 });
  assert.equal(out.match(/\{\{/g), null);
  assert.ok(out.includes('r:embed="rId9"'));
  assert.equal((out.match(/<w:tr>/g) || []).length, 8 + 6); // hitos + ítems + tabla de la sección "Equipos considerados" (barra, título, encabezado y 3 filas)
  const sinHitos = rellenarDocumento(plantilla, { ...v, hitos: [] }, null);
  assert.ok(!sinHitos.includes("Revisión de ingeniería") && !sinHitos.includes("<w:drawing"));
});

test("medidaLogo y nombre de archivo", () => {
  assert.deepEqual(medidaLogo(200, 100), [1800000, 900000]);
  assert.equal(nombreArchivo({ numero: "6926", revision: 1, titulo: "Integración filtros: TT-120" }), "Oferta_6926_Rev1_Integracion_filtros_TT-120.docx");
});

test("sección con tabla: formato Absolute, N° automático y sin filas vacías", async () => {
  const { seccionWord, xmlTabla, anchosColumnas } = await import("../word.js");
  const s = { titulo: "Equipos", texto: "Para {cliente}:", tipo: "tabla",
    tabla: { numerar: true, columnas: ["Equipo", "Cant."], filas: [["PLC <S7>", "2"], ["", ""], ["HMI", "1"]] } };
  const w = seccionWord(s, { clienteNombre: "Pucobre" });
  assert.equal(w.texto, "Para Pucobre:");
  assert.deepEqual(w.tabla.encabezados, ["N°", "Equipo", "Cant."]);
  assert.deepEqual(w.tabla.filas, [["1", "PLC <S7>", "2"], ["2", "HMI", "1"]]);
  const x = xmlTabla(w.tabla);
  assert.match(x, /w:fill="00B0F0"/);
  assert.match(x, /<w:b\/><w:bCs\/>.*EQUIPOS<\/w:t>/); // fila de título con el título de la sección
  assert.match(x, />CANT\.<\/w:t>/);
  assert.match(x, /<w:tblHeader\/>/);
  assert.match(x, /PLC &lt;S7&gt;/);
  assert.equal((x.match(/<w:tr>/g) || []).length, 5);
  const anchos = anchosColumnas(w.tabla);
  assert.equal(anchos.reduce((a, b) => a + b, 0), 10710);
  assert.equal(anchos[0], 700);
  assert.equal(seccionWord({ ...s, tabla: { ...s.tabla, numerar: false } }, {}).tabla.encabezados[0], "Equipo");
});

test("sección con imágenes: tamaño, borde negro y título", async () => {
  const { seccionWord, xmlImagenSeccion, medidaImagen } = await import("../word.js");
  const im = { archivo: "a1", nombre: "foto.jpg", ancho: 1600, alto: 1200, titulo: "Tablero {proyecto}", anchoCm: 10, borde: true };
  const w = seccionWord({ titulo: "Fotos", texto: "", tipo: "imagen", imagenes: [im, { nombre: "sin archivo" }] }, { titulo: "Filtros" });
  assert.equal(w.imagenes.length, 1);
  assert.equal(w.imagenes[0].titulo, "Tablero Filtros");
  assert.deepEqual(medidaImagen(w.imagenes[0]), [3600000, 2700000]);
  assert.deepEqual(medidaImagen({ ancho: 100, alto: 1000, anchoCm: 16 }), [720000, 7200000]); // máx. 20 cm de alto
  const x = xmlImagenSeccion({ ...w.imagenes[0], rid: "rIdSecImg1" }, 9101);
  assert.match(x, /<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"\/>/);
  assert.match(x, /r:embed="rIdSecImg1"/);
  assert.match(x, /<w:i\/><w:sz w:val="18"\/><\/w:rPr><w:t xml:space="preserve">Tablero Filtros/);
  const sinBorde = xmlImagenSeccion({ ...w.imagenes[0], rid: "rIdSecImg1", borde: false, titulo: "" });
  assert.doesNotMatch(sinBorde, /<w:tbl>/);
  assert.match(xmlImagenSeccion({ nombre: "x.png" }), /Imagen no disponible: x\.png/);
});

test("xmlSecciones agrega la tabla después del texto", () => {
  const interior = p("{{S.TITULO}}") + p("{{S.TEXTO}}");
  const out = xmlSecciones(interior, [{ titulo: "T", texto: "Hola", tabla: { numerada: false, encabezados: ["A"], filas: [["1"]] }, imagenes: [] }]);
  assert.ok(out.indexOf("Hola") < out.indexOf("<w:tbl>"));
  assert.match(out, /<\/w:tbl><w:p>/);
});
