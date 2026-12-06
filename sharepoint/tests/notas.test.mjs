import { test } from "node:test";
import assert from "node:assert/strict";
import {
  permisosNota, ordenarNotas, filtrarNotas, resumen, deItem, MockNotes, TIPOS, COLS, docVacio,
  empaquetar, desempaquetar, simplificar, tocaTrazo, tocaTexto, abrirEspacio, fondoContenido, textoPlano, tituloNota,
  notaVacia, codificar, decodificar, camposNota, ALTO_INICIAL, MAX_COLUMNA,
} from "../notas.js";
import { permissions, ROLES } from "../roles.js";

const P = { codigo: "PRY01" };
const u = (rol, correo = "a@x.cl") => ({ email: correo, role: rol, projects: ["PRY01"] });

test("permisosNota: Visita sólo lee, Ingeniero edita las suyas, Jefe todas", () => {
  const nota = { autor: "ING@x.cl" };
  assert.deepEqual(permisosNota(permissions(u(ROLES.VISITA, "v@x.cl"), P), "v@x.cl", nota), { leer: true, crear: false, editar: false, borrar: false });
  assert.equal(permisosNota(permissions(u(ROLES.VISITA, "v@x.cl"), P), "v@x.cl").editar, false);
  const ing = permissions(u(ROLES.INGENIERO, "ing@x.cl"), P);
  assert.equal(permisosNota(ing, "ing@x.cl", nota).borrar, true);
  assert.equal(permisosNota(ing, "otro@x.cl", nota).editar, false);
  assert.deepEqual(permisosNota(ing, "otro@x.cl"), { leer: true, crear: true, editar: true, borrar: false });
  assert.equal(permisosNota(permissions(u(ROLES.JEFE, "j@x.cl"), P), "j@x.cl", nota).borrar, true);
  const fuera = permissions({ email: "j@x.cl", role: ROLES.JEFE, projects: ["PRY02"] }, P);
  assert.equal(permisosNota(fuera, "j@x.cl", nota).leer, false);
});

test("empaquetar/desempaquetar: enteros con diferencias, sin puntos repetidos", () => {
  const p = empaquetar([[10.2, 20.6], [12, 21], [12.1, 21.2], [15, 18]]);
  assert.deepEqual(p, [10, 21, 2, 0, 3, -3]);
  assert.deepEqual(desempaquetar(p), [[10, 21], [12, 21], [15, 18]]);
  assert.equal(simplificar([[0, 0], [5, 0.1], [10, 0]], 0.5).length, 2);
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
  const { doc: c, dy } = abrirEspacio(d, 300, -500); // sólo hasta lo de arriba (100 + 32 + 4)
  assert.equal(dy, 136 - 300);
  assert.equal(c.textos[1].y, 600 + dy);
  assert.equal(fondoContenido(c), Math.max(600 + dy + 32, desempaquetar(c.trazos[0].p).at(-1)[1] + 1.5));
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

test("codificar comprime y decodificar devuelve lo mismo; camposNota arma la fila", async () => {
  const trazos = Array.from({ length: 200 }, (_, i) => ({ id: "t" + i, k: "ink", c: "#1f2937", w: 3.5, p: empaquetar(Array.from({ length: 30 }, (_, j) => [100 + j * 3, 100 + i * 4 + Math.sin(j) * 5])) }));
  const doc = { ...docVacio(), trazos, textos: [{ id: "a", x: 10, y: 10, w: 500, fs: 20, c: "#000", t: "Acta" }] };
  const z = await codificar(doc);
  assert.ok(z.startsWith("z1:"));
  assert.ok(z.length < JSON.stringify(doc).length / 2, `comprimido ${z.length} vs ${JSON.stringify(doc).length}`);
  assert.deepEqual(await decodificar(z), doc);
  assert.deepEqual(await decodificar("j1:[1]"), [1]);
  assert.equal(await decodificar("basura", "def"), "def");
  const trans = [{ t: "2026-12-06T03:00:00Z", s: "Hola a todos" }];
  const f = await camposNota({ titulo: "", doc, trans });
  assert.equal(f.Title, "Acta"); assert.equal(f.Tipo, TIPOS.REUNION);
  assert.equal(f.Contenido, "Acta\n\nHola a todos");
  assert.ok(f.Dibujo.length < MAX_COLUMNA);
  assert.deepEqual(await decodificar(f.Transcripcion), trans);
  assert.ok(COLS.includes("Dibujo") && COLS.includes("AudioUrl"));
});

test("deItem, ordenar, filtrar y resumen", () => {
  const n = deItem({ id: "7", fields: { Title: "T", Contenido: "C", Proyecto: "PRY01", Autor: "A@X.cl", Fecha: "2026-12-01T00:00:00Z" } });
  assert.equal(n.autor, "a@x.cl"); assert.equal(n.tipo, TIPOS.NOTA); assert.equal(n.modificado, "2026-12-01T00:00:00Z");
  const ns = [{ titulo: "Árbol", modificado: "2026-12-01" }, { titulo: "Bomba", contenido: "anclaje", modificado: "2026-12-03" }];
  assert.deepEqual(ordenarNotas(ns).map((x) => x.titulo), ["Bomba", "Árbol"]);
  assert.deepEqual(filtrarNotas(ns, "arbol").map((x) => x.titulo), ["Árbol"]);
  assert.deepEqual(filtrarNotas(ns, "bomba ANCLAJE").map((x) => x.titulo), ["Bomba"]);
  assert.ok(resumen("palabra ".repeat(50), 40).endsWith("…"));
});

test("MockNotes: crear, guardar, borrar por proyecto", async () => {
  const m = new MockNotes();
  const campos = await camposNota({ titulo: "Nueva", doc: docVacio(), trans: [] });
  const n = await m.crear(campos, { proyecto: "PRY01", autor: "a@x.cl", autorNombre: "A" });
  assert.equal((await m.notas("pry01"))[0].id, n.id);
  await m.guardar(n.id, { ...campos, Title: "Editada" }, "a@x.cl");
  assert.equal((await m.notas("PRY01")).find((x) => x.id === n.id).titulo, "Editada");
  assert.ok((await decodificar((await m.notas("PRY01")).find((x) => x.id === "n1").dibujo)).trazos.length);
  await m.borrar(n.id);
  assert.equal((await m.notas("PRY01")).some((x) => x.id === n.id), false);
  assert.equal((await m.notas("PRY02")).length, 1);
});

test("simplificar no pierde un trazo cerrado (rectángulo)", () => {
  const r = simplificar([[80, 260], [200, 260], [400, 260], [400, 420], [80, 420], [80, 260]], 0.5);
  assert.deepEqual(r, [[80, 260], [400, 260], [400, 420], [80, 420], [80, 260]]);
});
