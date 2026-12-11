import { test } from "node:test";
import assert from "node:assert/strict";
import {
  permisosCartera, validarCliente, unirClientes, buscarClientes, relacionados, sugerirIniciales, rutValido, formatoRut,
  clienteDeItem, clienteACampos, MockClientesStore, clientesConfig,
} from "../datos.js";

test("acceso: jefes y administradores ven y editan; sólo el administrador elimina", () => {
  assert.deepEqual(permisosCartera({ role: "Jefe de proyecto" }), { ver: true, editar: true, crear: true, eliminar: false });
  assert.deepEqual(permisosCartera({ role: "Administrador" }), { ver: true, editar: true, crear: true, eliminar: true });
  assert.equal(permisosCartera({ role: "Ingeniero" }).ver, false);
  // Ingeniero con acceso a Cotizaciones: agrega y edita, no elimina (pedido de Fabian, 2026-12-11).
  assert.deepEqual(permisosCartera({ role: "Ingeniero" }, { cotizaciones: true }), { ver: true, editar: true, crear: true, eliminar: false });
  assert.equal(permisosCartera({ role: "Visita" }, { cotizaciones: true }).ver, false);
  assert.equal(permisosCartera({ role: "Visita" }).ver, false);
  assert.equal(permisosCartera(null).ver, false);
});

test("RUT: dígito verificador y formato", () => {
  assert.ok(rutValido("77.756.597-4"));
  assert.ok(rutValido("777565974"));
  assert.ok(rutValido(""));
  assert.ok(!rutValido("77.756.597-5"));
  assert.ok(rutValido("10.000.013-K"));
  assert.equal(formatoRut("777565974"), "77.756.597-4");
  assert.equal(formatoRut("10000013k"), "10.000.013-K");
});

test("validarCliente: nombre, iniciales y RUT sin repetir", () => {
  const todos = [{ id: "1", nombre: "Pucobre", iniciales: "PU" }];
  assert.throws(() => validarCliente({ nombre: "" }), /Falta el nombre/);
  assert.throws(() => validarCliente({ nombre: "Otra", iniciales: "PU" }, todos), /ya son de Pucobre/);
  assert.throws(() => validarCliente({ nombre: "pucobre " }, todos), /Ya existe/);
  assert.throws(() => validarCliente({ nombre: "X", rut: "77.756.597-5" }), /RUT/);
  assert.throws(() => validarCliente({ nombre: "X", contactos: [{ correo: "malo" }] }), /Correo/);
  const ok = validarCliente({ id: "1", nombre: " Pucobre ", iniciales: "pu", rut: "777565974" }, todos);
  assert.equal(ok.nombre, "Pucobre"); assert.equal(ok.iniciales, "PU"); assert.equal(ok.rut, "77.756.597-4");
});

test("unirClientes suma los clientes que sólo conocen los proyectos", () => {
  const r = unirClientes([{ id: "1", nombre: "Tovaku", iniciales: "TO" }], [{ codigo: "TO", nombre: "Tovaku" }, { codigo: "OX", nombre: "Oxiquim" }]);
  assert.deepEqual(r.map((c) => [c.nombre, c.id, c.origen || ""]), [["Oxiquim", "", "proyectos"], ["Tovaku", "1", ""]]);
});

test("buscar por nombre, RUT o contacto, sin tildes", () => {
  const cs = [{ nombre: "Minera Escondida", contactos: [{ nombre: "José Núñez" }] }, { nombre: "Oxiquim", rut: "96.000.000-1" }];
  assert.equal(buscarClientes(cs, "nunez")[0].nombre, "Minera Escondida");
  assert.equal(buscarClientes(cs, "96.000")[0].nombre, "Oxiquim");
  assert.equal(buscarClientes(cs, "").length, 2);
});

test("relacionados: por id, y por nombre o iniciales en registros antiguos", () => {
  const c = { id: "c1", nombre: "Pucobre", iniciales: "PU" };
  const r = relacionados(c, {
    cots: [{ clienteId: "c1" }, { clienteId: "", clienteNombre: "PUCOBRE" }, { clienteId: "c2", clienteNombre: "Pucobre" }],
    centros: [{ clienteId: "c1" }], proyectos: [{ iniciales: "PU" }, { iniciales: "TO", cliente: "Pucobre" }, { cliente: "pucobre" }],
  });
  assert.equal(r.cots.length, 2); assert.equal(r.centros.length, 1); assert.equal(r.proyectos.length, 2);
});

test("sugerirIniciales evita las ocupadas", () => {
  assert.equal(sugerirIniciales("Minera Escondida"), "ME");
  assert.equal(sugerirIniciales("Minera Escondida", [{ iniciales: "ME" }]), "MI");
});

test("lista de SharePoint: ida y vuelta de los campos", () => {
  const c = { nombre: "Pucobre", iniciales: "PU", rut: "1-9", direccion: "Calle 1", giro: "Minería", ciudad: "Copiapó", web: "", logo: "data:x", notas: "n",
    contactos: [{ nombre: "A", principal: true }] };
  const back = clienteDeItem({ id: "7", fields: clienteACampos(c) });
  assert.equal(back.id, "7");
  for (const k of Object.keys(c)) assert.deepEqual(back[k], c[k], k);
});

test("demo: guardar y quitar", async () => {
  const s = new MockClientesStore([]);
  const a = await s.guardar({ nombre: "B" }); await s.guardar({ nombre: "A" });
  assert.deepEqual((await s.clientes()).map((c) => c.nombre), ["A", "B"]);
  await s.quitar(a.id);
  assert.equal((await s.clientes()).length, 1);
});

test("config: por defecto la lista Clientes del sitio de Cotizaciones", () => {
  assert.deepEqual(clientesConfig(), { hostname: "abscontrolcl.sharepoint.com", sitio: "/sites/Cotizaciones", lista: "Clientes" });
});
