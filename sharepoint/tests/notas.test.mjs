import { test } from "node:test";
import assert from "node:assert/strict";
import { validarNota, permisosNota, ordenarNotas, filtrarNotas, resumen, deItem, MockNotes, TIPOS, COLS } from "../notas.js";
import { permissions, ROLES } from "../roles.js";

const P = { codigo: "PRY01" };
const u = (rol, correo = "a@x.cl") => ({ email: correo, role: rol, projects: ["PRY01"] });

test("validarNota: sin título usa la primera línea; vacía falla", () => {
  assert.deepEqual(validarNota({ titulo: "  Hola   mundo ", contenido: "x\r\ny  " }), { titulo: "Hola mundo", contenido: "x\ny" });
  assert.equal(validarNota({ titulo: "", contenido: "\n Primera línea \nsegunda" }).titulo, "Primera línea");
  assert.throws(() => validarNota({ titulo: " ", contenido: "  \n " }), /vacía/);
  assert.equal(validarNota({ titulo: "t".repeat(400) }).titulo.length, 255);
});

test("permisosNota: Visita sólo lee, Ingeniero edita las suyas, Jefe todas", () => {
  const nota = { autor: "ING@x.cl" };
  const vis = permisosNota(permissions(u(ROLES.VISITA, "v@x.cl"), P), "v@x.cl", nota);
  assert.deepEqual(vis, { leer: true, crear: false, editar: false, borrar: false });
  const ing = permissions(u(ROLES.INGENIERO, "ing@x.cl"), P);
  assert.equal(permisosNota(ing, "ing@x.cl", nota).editar, true);
  assert.equal(permisosNota(ing, "otro@x.cl", nota).editar, false);
  assert.equal(permisosNota(ing, "otro@x.cl").crear, true);
  const jefe = permissions(u(ROLES.JEFE, "j@x.cl"), P);
  assert.equal(permisosNota(jefe, "j@x.cl", nota).borrar, true);
  const fuera = permissions({ email: "j@x.cl", role: ROLES.JEFE, projects: ["PRY02"] }, P);
  assert.deepEqual(permisosNota(fuera, "j@x.cl", nota), { leer: false, crear: false, editar: false, borrar: false });
});

test("ordenarNotas, filtrarNotas y resumen", () => {
  const ns = [{ titulo: "Árbol", modificado: "2026-12-01" }, { titulo: "Bomba", contenido: "anclaje", modificado: "2026-12-03" }];
  assert.deepEqual(ordenarNotas(ns).map((n) => n.titulo), ["Bomba", "Árbol"]);
  assert.deepEqual(filtrarNotas(ns, "arbol").map((n) => n.titulo), ["Árbol"]);
  assert.deepEqual(filtrarNotas(ns, "bomba ANCLAJE").map((n) => n.titulo), ["Bomba"]);
  assert.equal(filtrarNotas(ns, " ").length, 2);
  assert.equal(resumen("uno  dos\ntres"), "uno dos tres");
  assert.ok(resumen("palabra ".repeat(50), 40).endsWith("…"));
});

test("deItem lee las columnas de SharePoint y prepara las de reunión", () => {
  const n = deItem({ id: "7", fields: { Title: "T", Contenido: "C", Proyecto: "PRY01", Autor: "A@X.cl", Fecha: "2026-12-01T00:00:00Z" } });
  assert.equal(n.autor, "a@x.cl"); assert.equal(n.tipo, TIPOS.NOTA); assert.equal(n.modificado, "2026-12-01T00:00:00Z");
  assert.equal(n.transcripcion, ""); assert.ok(COLS.includes("Transcripcion") && COLS.includes("AudioUrl"));
});

test("MockNotes: crear, guardar, borrar por proyecto", async () => {
  const m = new MockNotes();
  const n = await m.crear({ titulo: "Nueva", contenido: "x", proyecto: "PRY01", autor: "a@x.cl", autorNombre: "A" });
  assert.equal((await m.notas("pry01"))[0].id, n.id);
  await m.guardar(n.id, { titulo: "Editada", contenido: "y" }, "a@x.cl");
  assert.equal((await m.notas("PRY01")).find((x) => x.id === n.id).titulo, "Editada");
  await m.borrar(n.id);
  assert.equal((await m.notas("PRY01")).some((x) => x.id === n.id), false);
  assert.equal((await m.notas("PRY02")).length, 1);
});
