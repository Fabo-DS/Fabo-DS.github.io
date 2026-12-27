import { test } from "node:test";
import assert from "node:assert/strict";
import { checkClient, clientList, nombreProyecto, emparejarCodigos, ProjectRegistry } from "../proyectos.js";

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

test("nombre visible: el actual, con código sólo si se repite", () => {
  const all = [{ codigo: "A1", nombre: "Planta" }, { codigo: "A2", nombre: "planta" }, { codigo: "B", nombre: "Muelle" }];
  assert.equal(nombreProyecto(all[2], all), "Muelle");
  assert.equal(nombreProyecto(all[0], all), "Planta (A1)");
});

test("códigos antiguos: se emparejan con el historial sólo si no hay duda", async () => {
  const versiones = { 1: ["NUEVO", "VIEJO"], 2: ["B", "COMUN"], 3: ["C", "comun"] };
  const reg = new ProjectRegistry(async (url) => {
    if (/versions/.test(url)) return { value: versiones[/items\/(\d)/.exec(url)[1]].map((Codigo) => ({ fields: { Codigo } })) };
    return { id: "x" };
  });
  const h = await reg.codigosAnteriores([{ id: "1", codigo: "NUEVO" }, { id: "2", codigo: "B" }, { id: "3", codigo: "C" }, { codigo: "ARCHIVO" }]);
  assert.deepEqual(emparejarCodigos(["VIEJO", "COMUN", "NADA"], h), [{ antes: "VIEJO", ahora: "NUEVO" }]);
});
