import { test } from "node:test";
import assert from "node:assert/strict";
import {
  docVacio, empaquetar, desempaquetar, simplificar, tocaTrazo, tocaTexto, abrirEspacio, fondoContenido, textoPlano, tituloNota,
  notaVacia, codificar, decodificar, ALTO_INICIAL,
} from "../notas.js";
import { planBloques, notaADocx, leerNotaDocx, leerZip, esNota, nombreNota } from "../nota-word.js";

test("empaquetar/desempaquetar: enteros con diferencias, sin puntos repetidos", () => {
  const p = empaquetar([[10.2, 20.6], [12, 21], [12.1, 21.2], [15, 18]]);
  assert.deepEqual(p, [10, 21, 2, 0, 3, -3]);
  assert.deepEqual(desempaquetar(p), [[10, 21], [12, 21], [15, 18]]);
  assert.equal(simplificar([[0, 0], [5, 0.1], [10, 0]], 0.5).length, 2);
});

test("simplificar no pierde un trazo cerrado (rectángulo)", () => {
  const r = simplificar([[80, 260], [200, 260], [400, 260], [400, 420], [80, 420], [80, 260]], 0.5);
  assert.deepEqual(r, [[80, 260], [400, 260], [400, 420], [80, 420], [80, 260]]);
});

test("goma: toca trazos y textos", () => {
  const tr = { p: empaquetar([[0, 0], [100, 0]]), w: 4 };
  assert.equal(tocaTrazo(tr, 50, 3.5, 2), true);
  assert.equal(tocaTrazo(tr, 50, 20, 2), false);
  assert.equal(tocaTexto({ x: 10, y: 10, w: 100, h: 30 }, 50, 30), true);
  assert.equal(tocaTexto({ x: 10, y: 10, w: 100, h: 30 }, 50, 60), false);
});

test("abrirEspacio baja lo de abajo y cerrar no monta nada encima", () => {
  const doc = { ...docVacio(), textos: [{ id: "a", x: 0, y: 100, w: 100, h: 32, t: "arriba" }, { id: "b", x: 0, y: 400, w: 100, h: 32, t: "abajo" }],
    trazos: [{ id: "t", k: "ink", c: "#000", w: 3, p: empaquetar([[0, 500], [50, 520]]) }] };
  const { doc: d } = abrirEspacio(doc, 300, 200);
  assert.equal(d.textos[0].y, 100); assert.equal(d.textos[1].y, 600);
  assert.deepEqual(desempaquetar(d.trazos[0].p)[0], [0, 700]);
  assert.ok(d.h >= ALTO_INICIAL + 200);
  const { doc: c, dy } = abrirEspacio(d, 300, -500);
  assert.equal(dy, 136 - 300);
  assert.equal(c.textos[1].y, 600 + dy);
  assert.ok(fondoContenido(c) > 0);
});

test("textoPlano, título y nota vacía", () => {
  const doc = { ...docVacio(), textos: [{ x: 300, y: 50, t: "derecha" }, { x: 10, y: 52, t: "izquierda" }, { x: 0, y: 200, t: "  " }, { x: 0, y: 100, t: "Segunda" }] };
  assert.equal(textoPlano(doc), "izquierda\nderecha\nSegunda");
  assert.equal(tituloNota("", doc), "izquierda");
  assert.equal(tituloNota("  Mi  nota ", doc), "Mi nota");
  assert.match(tituloNota("", docVacio()), /^Nota del /);
  assert.equal(notaVacia(docVacio(), []), true);
  assert.equal(notaVacia({ ...docVacio(), trazos: [{ p: [1, 1] }] }, []), false);
  assert.equal(notaVacia(docVacio(), [{ t: "", s: "hola" }]), false);
});

test("codificar comprime y decodificar devuelve lo mismo", async () => {
  const trazos = Array.from({ length: 200 }, (_, i) => ({ id: "t" + i, k: "ink", c: "#1f2937", w: 3.5, p: empaquetar(Array.from({ length: 30 }, (_, j) => [100 + j * 3, 100 + i * 4 + Math.sin(j) * 5])) }));
  const doc = { ...docVacio(), trazos };
  const z = await codificar(doc);
  assert.ok(z.startsWith("z1:") && z.length < JSON.stringify(doc).length / 2);
  assert.deepEqual(await decodificar(z), doc);
  assert.equal(await decodificar("basura", "def"), "def");
});

test("planBloques: textos sueltos son párrafos; el croquis se lleva su texto al lado", () => {
  const doc = { ...docVacio(), textos: [
    { id: "a", x: 48, y: 32, w: 600, h: 32, fs: 20, t: "Asistentes" },
    { id: "b", x: 460, y: 320, w: 300, h: 32, fs: 16, t: "Croquis →" },
    { id: "c", x: 48, y: 700, w: 600, h: 32, fs: 20, t: "Acuerdos" },
    { id: "v", x: 48, y: 900, w: 600, h: 32, t: "   " }],
  trazos: [{ id: "r", k: "ink", c: "#000", w: 3, p: empaquetar([[80, 260], [400, 260], [400, 420], [80, 420]]) },
    { id: "z", k: "ink", c: "#000", w: 3, p: empaquetar([[120, 430], [200, 450]]) },
    { id: "lejos", k: "hl", c: "#ff0", w: 20, p: empaquetar([[60, 1000], [300, 1000]]) }] };
  const b = planBloques(doc);
  assert.deepEqual(b.map((x) => x.tipo === "texto" ? x.t.id : "dib:" + x.trazos.map((t) => t.id).join("+") + (x.textos.length ? "/" + x.textos.map((t) => t.id).join("+") : "")),
    ["a", "dib:r+z/b", "c", "dib:lejos"]);
  const d = b[1];
  assert.ok(d.x1 <= 80 - 1.5 && d.x2 >= 760 && d.y1 <= 258 && d.y2 >= 450);
});

test("notaADocx arma un Word válido y leerNotaDocx recupera la hoja", async () => {
  const doc = { ...docVacio(), textos: [{ id: "a", x: 48, y: 32, w: 600, fs: 20, c: "#1d4ed8", t: "Acta <reunión> & avance\nlínea 2" }],
    trazos: [{ id: "r", k: "ink", c: "#000", w: 3, p: empaquetar([[80, 260], [400, 260]]) }] };
  const trans = [{ t: "2026-12-06T03:00:00Z", s: "Buenos días" }];
  let llamadas = 0;
  const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
  const bytes = await notaADocx({ titulo: "Reunión semanal", doc, trans, autor: "Ana", proyecto: "PRY01", fecha: new Date("2026-12-06T03:40:00Z") }, async () => { llamadas++; return png; });
  assert.equal(llamadas, 1);
  const zip = await leerZip(bytes);
  for (const p of ["[Content_Types].xml", "word/document.xml", "word/_rels/document.xml.rels", "customXml/item1.xml", "word/media/dibujo1.png"]) assert.ok(zip.has(p), p);
  const xml = new TextDecoder().decode(await zip.get("word/document.xml")());
  assert.match(xml, /Reunión semanal/);
  assert.match(xml, /Acta &lt;reunión&gt; &amp; avance<\/w:t><\/w:r><w:r><w:br\/>/);
  assert.match(xml, /w:color w:val="1D4ED8"/);
  assert.match(xml, /r:embed="rIdImg1"/);
  assert.match(xml, /Transcripción/);
  assert.deepEqual(await leerNotaDocx(bytes), { titulo: "Reunión semanal", doc, trans });
});

test("leerZip lee entradas comprimidas con deflate (como guarda Word)", async () => {
  // ZIP con una entrada "a.txt" comprimida (método 8), armado a mano.
  const datos = new TextEncoder().encode("hola hola hola hola");
  const comp = new Uint8Array(await new Response(new Blob([datos]).stream().pipeThrough(new CompressionStream("deflate-raw"))).arrayBuffer());
  const nombre = new TextEncoder().encode("a.txt");
  const lh = new DataView(new ArrayBuffer(30)); lh.setUint32(0, 0x04034b50, true); lh.setUint16(8, 8, true); lh.setUint32(18, comp.length, true); lh.setUint32(22, datos.length, true); lh.setUint16(26, nombre.length, true);
  const ch = new DataView(new ArrayBuffer(46)); ch.setUint32(0, 0x02014b50, true); ch.setUint16(10, 8, true); ch.setUint32(20, comp.length, true); ch.setUint32(24, datos.length, true); ch.setUint16(28, nombre.length, true); ch.setUint32(42, 0, true);
  const cdOff = 30 + nombre.length + comp.length;
  const end = new DataView(new ArrayBuffer(22)); end.setUint32(0, 0x06054b50, true); end.setUint16(8, 1, true); end.setUint16(10, 1, true); end.setUint32(12, 46 + nombre.length, true); end.setUint32(16, cdOff, true);
  const partes = [new Uint8Array(lh.buffer), nombre, comp, new Uint8Array(ch.buffer), nombre, new Uint8Array(end.buffer)];
  const zip = new Uint8Array(partes.reduce((s, a) => s + a.length, 0)); let o = 0; for (const a of partes) { zip.set(a, o); o += a.length; }
  const z = await leerZip(zip);
  assert.equal(new TextDecoder().decode(await z.get("a.txt")()), "hola hola hola hola");
});

test("esNota y nombreNota", () => {
  const n = nombreNota(new Date(2026, 11, 6, 3, 40), "FD", "Reunión: obra/semana 1");
  assert.equal(n, "NOTA_2026-12-06_03-40_FD Reunión obra semana 1.docx");
  assert.equal(esNota(n), true);
  assert.equal(esNota("Informe.docx"), false);
  assert.equal(esNota("NOTA_x.pdf"), false);
});

test("planBloques: el destacador sobre un texto lo resalta (sigue siendo texto)", () => {
  const doc = { ...docVacio(), textos: [{ id: "a", x: 48, y: 64, w: 640, h: 64, fs: 20, t: "Asistentes\nTemas" }],
    trazos: [{ id: "h", k: "hl", c: "#facc15", w: 20, p: empaquetar([[60, 82], [380, 82]]) }] };
  const b = planBloques(doc);
  assert.equal(b.length, 1); assert.equal(b[0].tipo, "texto"); assert.equal(b[0].resalte, "#facc15");
});

test("leerVtt: nombres de Teams y frases seguidas de la misma persona juntas", async () => {
  const { leerVtt } = await import("../teams-transcripcion.js");
  const v = "WEBVTT\n\n00:00:01.000 --> 00:00:03.000\n<v Ana>Hola.</v>\n\n00:00:04.000 --> 00:00:05.000\n<v Ana>Partimos.</v>\n\n00:01:00.000 --> 00:01:02.000\n<v Luis>Ok &amp; listo.</v>\n";
  const r = leerVtt(v, "2026-12-10T15:00:00Z");
  assert.deepEqual(r, [
    { t: "2026-12-10T15:00:01.000Z", n: "Ana", s: "Hola. Partimos." },
    { t: "2026-12-10T15:01:00.000Z", n: "Luis", s: "Ok & listo." },
  ]);
});
