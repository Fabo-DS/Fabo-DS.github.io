// Generador del informe en Word (informe-word.js), con la plantilla ficticia de la demostración.
import { test } from "node:test";
import assert from "node:assert/strict";
import { aplicarRevisiones, revisionDe, siguienteRevision, reemplazarListaAreas, ordenarPorArea, reemplazarTexto, fijarFilasRevision, analizarBase, armarDocumento, marcarActualizarCampos, limpiarMarcadores, textoXml, medidaFoto, reemplazosComunes, formatoBase, estilosBase } from "../informe-word.js";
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
  const iA = t.findIndex((x) => /siguientes áreas:$/.test(x));
  assert.deepEqual(t.slice(iA + 1, iA + 4), ["CHANCADO", "FILTROS", "Anexado también se exponen oportunidades de mejora."], "la introducción lista las áreas del mes");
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

test("áreas: orden de las actividades y lista de la introducción", () => {
  const acts = [{ area: "B", titulo: "1" }, { area: "A", titulo: "2" }, { area: "B", titulo: "3" }, { area: "C", titulo: "4" }];
  assert.deepEqual(ordenarPorArea(acts, ["A", "B"]).map((a) => a.titulo), ["2", "1", "3", "4"]);
  const xml = `<w:p><w:r><w:t>Se contemplan las siguientes áreas:</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Vieja 1</w:t></w:r></w:p><w:p><w:r><w:t>Vieja 2</w:t></w:r></w:p><w:p><w:r><w:t>${"Párrafo largo ".repeat(8)}</w:t></w:r></w:p>`;
  const x = reemplazarListaAreas(xml, ["Tranque & DLC", "A220"]);
  assert.deepEqual(parrafos(x).slice(0, 3), ["Se contemplan las siguientes áreas:", "Tranque & DLC", "A220"]);
  assert.ok(!x.includes("Vieja") && x.includes("Párrafo largo") && x.includes(`<w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">A220`));
  assert.equal(reemplazarListaAreas(xml, []), xml);
});

test("revisiones: REV.2 en el N°, tabla de la portada con historial y pie con la vigente", () => {
  assert.equal(revisionDe("042401_INFMAN_024 REV.2"), "2"); assert.equal(revisionDe("X_INFMAN_1"), "");
  assert.equal(siguienteRevision("1"), "2"); assert.equal(siguienteRevision("A"), "B");
  const base = analizarBase(documento(), estilos());
  const datos = { numero: "100_INFMAN_004 REV.2", periodo: "2025-04", actividades: [{ area: "X", titulo: "T" }],
    revisiones: [{ fecha: "05/05/2025", prep: "A.B", revision: "2", obs: "Corrección de fotos" }, { fecha: "30/04/2025", prep: "A.B", revision: "1", obs: "Entrega Cliente" }] };
  const t = parrafos(armarDocumento(documento(), estilos(), datos, base).xml);
  assert.ok(t.includes("Numero Documento: 100_INFMAN_004 REV.2") && t.includes("100_INFMAN_003 REV.1"), "el anterior conserva su revisión");
  const i = t.indexOf("Observaciones");
  assert.deepEqual(t.slice(i + 1, i + 25).filter((x) => /^\d\d\/|^[12A]$|Corrección|Entrega|Interna/.test(x)),
    ["05/05/2025", "2", "Corrección de fotos", "30/04/2025", "1", "Entrega Cliente", "30/04/2025", "A", "Revisión Interna"]);
  const pie = parrafos(reemplazosComunes(piePagina(), datos, base));
  assert.ok(pie.includes("05/05/2025") && pie.includes("2") && !pie.includes("30/04/2025"));
  assert.equal(aplicarRevisiones("<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Hola</w:t></w:r></w:p></w:tc></w:tr></w:tbl>", [{ fecha: "x" }]).includes("x"), false);
});

test("formato: las actividades nuevas copian letra, tamaño y color de las de la plantilla", () => {
  const rT = `<w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:color w:val="1F3864"/><w:sz w:val="28"/>`;
  const rX = `<w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="18"/>`;
  const rP = `<w:i/><w:color w:val="C00000"/><w:sz w:val="16"/>`;
  const base = documento().replace(/(<w:p>(?:(?!<w:p[\s>])[\s\S])*?<\/w:p>)/g, (p) => {
    if (/w:pStyle w:val="Titulo2"/.test(p)) return p.replace(/<w:r>/g, `<w:r><w:rPr>${rT}</w:rPr>`);
    if (/w:pStyle w:val="Descripcion"/.test(p)) return p.replace(/<w:r>(?=<w:t)/g, `<w:r><w:rPr>${rP}</w:rPr>`);
    return p;
  });
  // Un párrafo de texto con formato puesto a mano y uno dentro de una tabla (no cuenta).
  const conTexto = base.replace(/(<w:p><w:pPr><w:pStyle w:val="Titulo2"\/>[\s\S]*?<\/w:p>)/,
    `$1<w:p><w:pPr><w:spacing w:after="80"/></w:pPr><w:r><w:rPr>${rX}</w:rPr><w:t>${"Texto largo de la plantilla con su formato propio. ".repeat(8)}</w:t></w:r></w:p>`
    + `<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val="12"/></w:rPr><w:t>celda</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`);
  const f = formatoBase(conTexto, estilosBase(estilos()));
  assert.equal(f.h2.rpr, rT); assert.equal(f.texto.rpr, rX); assert.equal(f.pie.rpr, rP);
  const { xml } = armarDocumento(conTexto, estilos(), { numero: "100_INFMAN_006 REV.1", periodo: "2025-06",
    actividades: [{ area: "CHANCADO", titulo: "Título nuevo", texto: "Detalle nuevo", fotos: [{ rid: "r1", ancho: 800, alto: 600, pie: "Pie nuevo" }] }] });
  assert.ok(xml.includes(`<w:rPr>${rT}</w:rPr><w:t xml:space="preserve">Título nuevo</w:t>`));
  assert.match(xml, new RegExp(`<w:pPr><w:spacing w:after="80"/><w:jc w:val="both"/></w:pPr><w:r><w:rPr>${rX.replace(/[/]/g, "\\/")}</w:rPr><w:t xml:space="preserve">Detalle nuevo`));
  assert.ok(xml.includes(`<w:rPr>${rP}</w:rPr><w:t xml:space="preserve"> Pie nuevo</w:t>`));
});
