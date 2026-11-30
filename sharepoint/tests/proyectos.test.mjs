import { test } from "node:test";
import assert from "node:assert/strict";
import { checkClient, clientList } from "../proyectos.js";

const base = [{ codigo: "TO", nombre: "Tovaku" }, { codigo: "OX", nombre: "Oxiquim" }];

test("clientes: lista base más los creados con los proyectos, sin repetir", () => {
  const l = clientList(base, [{ iniciales: "ME", cliente: "Minera Escondida" }, { iniciales: "TO", cliente: "Tovaku" }, { codigo: "X" }]);
  assert.deepEqual(l.map((c) => c.codigo), ["ME", "OX", "TO"]);
});

test("cliente e iniciales del proyecto", () => {
  assert.deepEqual(checkClient({ cliente: " Tovaku ", iniciales: "to" }, base), { cliente: "Tovaku", iniciales: "TO" });
  assert.deepEqual(checkClient({ cliente: "Minera Escondida", iniciales: "ME" }, base), { cliente: "Minera Escondida", iniciales: "ME" });
  assert.throws(() => checkClient({ cliente: "", iniciales: "TO" }, base), /cliente/);
  assert.throws(() => checkClient({ cliente: "Nuevo", iniciales: "T" }, base), /2 letras/);
  assert.throws(() => checkClient({ cliente: "Nuevo", iniciales: "T1" }, base), /2 letras/);
  assert.throws(() => checkClient({ cliente: "Otro", iniciales: "TO" }, base), /Tovaku/);
});
