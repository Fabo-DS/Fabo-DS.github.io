import { test } from "node:test";
import assert from "node:assert/strict";
import {
  permisosProveedores, validarProveedor, buscarProveedores, parseRubros, validarCompra, totalCompra, proveedorDeGasto, lineasHistorial,
  resumenProveedor, materiales, proveedorDeItem, proveedorACampos, compraDeItem, compraACampos, proveedoresConfig, MockProveedoresStore,
} from "../datos.js";
import { datosDemo } from "../demo.js";

const D = datosDemo("2026-12-06");

test("acceso: jefes y administradores ven y editan; sólo el administrador elimina", () => {
  assert.deepEqual(permisosProveedores({ role: "Jefe de proyecto" }), { ver: true, editar: true, crear: true, eliminar: false });
  assert.equal(permisosProveedores({ role: "Administrador" }).eliminar, true);
  assert.equal(permisosProveedores({ role: "Ingeniero" }).ver, false);
  assert.equal(permisosProveedores({ role: "Visita" }).ver, false);
  assert.equal(permisosProveedores(null).ver, false);
});

test("config: las listas van siempre en el sitio de administración", () => {
  globalThis.window = { ABSOLUTE_SITIO_ADMIN: { sitio: "/sites/Administracion" }, ABSOLUTE_PROVEEDORES: { listas: { compras: "Compras" } } };
  const c = proveedoresConfig();
  assert.equal(c.sitio, "/sites/Administracion");
  assert.deepEqual(c.listas, { proveedores: "Proveedores", compras: "Compras" });
  globalThis.window = {};
  assert.equal(proveedoresConfig().sitio, ""); // sin sitio-admin.js no inventa otro sitio
  delete globalThis.window;
});

test("validarProveedor: nombre, RUT válido y sin repetir", () => {
  assert.throws(() => validarProveedor({ nombre: " " }), /Falta el nombre/);
  assert.throws(() => validarProveedor({ nombre: "X", rut: "76.111.222-7" }), /no es válido/);
  assert.throws(() => validarProveedor({ nombre: "Nuevo", rut: "761112228" }, D.proveedores), /ya es de Ferretería Industrial Norte/);
  assert.throws(() => validarProveedor({ nombre: "aceros del pacifico" }, D.proveedores), /Ya existe/);
  assert.throws(() => validarProveedor({ nombre: "Y", contactos: [{ correo: "malo" }] }), /Correo no válido/);
  const ok = validarProveedor({ id: "p1", nombre: " Ferretería Industrial Norte ", rut: "761112228", rubros: "cables; ferretería,  cables" }, D.proveedores);
  assert.equal(ok.rut, "76.111.222-8");
  assert.deepEqual(ok.rubros, ["Cables", "Ferretería"]);
  assert.deepEqual(parseRubros(["a", "A", " b "]), ["A", "B"]);
});

test("compras: valida líneas y calcula totales", () => {
  assert.throws(() => validarCompra({ proveedorId: "zz", fecha: "2026-12-01", items: [] }, D.proveedores), /Elige el proveedor/);
  assert.throws(() => validarCompra({ proveedorId: "p1", fecha: "", items: [] }, D.proveedores), /fecha/);
  assert.throws(() => validarCompra({ proveedorId: "p1", fecha: "2026-12-01", items: [{}] }, D.proveedores), /al menos un material/);
  assert.throws(() => validarCompra({ proveedorId: "p1", fecha: "2026-12-01", items: [{ material: "Cable", cantidad: 0, precio: 5 }] }, D.proveedores), /mayor que cero/);
  const c = validarCompra({ proveedorId: "p1", fecha: "2026-12-01", items: [{ material: " Cable ", cantidad: 10, unidad: "m", precio: 700.5 }, { material: "Prensa", cantidad: 3, precio: 1000 }] }, D.proveedores);
  assert.equal(c.proveedor, "Ferretería Industrial Norte");
  assert.equal(c.rut, "76.111.222-8");
  assert.equal(c.items[0].material, "Cable");
  assert.equal(c.items[0].total, 7005);
  assert.equal(c.total, 10005);
  assert.equal(totalCompra([{ cantidad: 0.333, precio: 3 }]), 1);
});

test("gastos de Centros de costo: se reconocen por id, RUT o nombre", () => {
  const P = D.proveedores;
  assert.equal(proveedorDeGasto({ proveedorId: "p4" }, P).id, "p4");
  assert.equal(proveedorDeGasto({ rutProveedor: "77555666-8", proveedor: "otro nombre" }, P).id, "p3");
  assert.equal(proveedorDeGasto({ documentoTributario: { rut: "76.333.444-9" } }, P).id, "p2");
  assert.equal(proveedorDeGasto({ proveedor: "montajes ryr" }, P).id, "p5");
  assert.equal(proveedorDeGasto({ proveedor: "Interno" }, P), null);
});

test("historial: compras y gastos juntos, del más nuevo al más antiguo, sin duplicar", () => {
  const gastos = [
    { id: "g2", centroId: "cc1", centro: "CC-6526P", fecha: "2026-11-21", categoria: "Materiales", descripcion: "Cables de red", proveedor: "Ferretería Industrial Norte", documento: "Factura 5521", moneda: "CLP", monto: 1850000, montoCLP: 1850000 },
    { id: "g3", centroId: "cc1", fecha: "2026-11-25", categoria: "Mano de obra", descripcion: "Programación", proveedor: "Interno", moneda: "UF", monto: 62, montoCLP: 2458308 },
    { id: "g9", centroId: "cc1", fecha: "2026-11-20", descripcion: "Cable THHN 12 AWG", rutProveedor: "76.111.222-8", moneda: "CLP", monto: 70000, montoCLP: 70000, cantidad: 100, precio: 700 },
  ];
  const L = lineasHistorial({ proveedores: D.proveedores, compras: D.compras, gastos });
  assert.ok(!L.some((l) => l.ref === "g3")); // "Interno" no es un proveedor de la cartera
  const p1 = L.filter((l) => l.proveedorId === "p1");
  assert.deepEqual(p1.map((l) => l.fecha), [...p1.map((l) => l.fecha)].sort().reverse());
  const g2 = L.find((l) => l.ref === "g2");
  assert.equal(g2.origen, "gasto"); assert.equal(g2.centro, "CC-6526P"); assert.equal(g2.precio, null); assert.equal(g2.total, 1850000);
  assert.equal(L.find((l) => l.ref === "g9").precio, 700);
  const r = resumenProveedor(D.proveedores[0], L);
  assert.equal(r.compras, 4); // 2 facturas de compras + 2 gastos
  assert.equal(r.totalCLP, 300 * 690 + 40 * 1350 + 200 * 720 + 30 * 2900 + 1850000 + 70000);
  // buscar proveedores por material comprado
  assert.deepEqual(buscarProveedores(D.proveedores, "contactor", L).map((p) => p.id), ["p3"]);
  assert.deepEqual(buscarProveedores(D.proveedores, "escalerillas").map((p) => p.id), ["p4"]);
});

test("materiales: agrupa por nombre con la última compra y el menor precio", () => {
  const L = lineasHistorial({ proveedores: D.proveedores, compras: D.compras });
  const m = materiales(L);
  const cable = m.find((x) => x.material === "Cable THHN 12 AWG");
  assert.equal(cable.veces, 3);
  assert.equal(cable.ultima.precio, 720);
  assert.equal(cable.menor.precio, 650);
  assert.equal(cable.menor.proveedor, "Electro Distribuidora Sur");
  assert.deepEqual(cable.proveedores, ["Electro Distribuidora Sur", "Ferretería Industrial Norte"]);
  assert.deepEqual(materiales(L, "perfil").map((x) => x.material), ["Perfil C 100x50x3"]);
});

test("SharePoint: ida y vuelta de proveedor y compra", () => {
  const p = D.proveedores[0];
  const back = proveedorDeItem({ id: p.id, fields: proveedorACampos(p) });
  for (const k of ["nombre", "rut", "giro", "direccion", "ciudad", "web", "rubros", "contactos", "notas"]) assert.deepEqual(back[k], p[k], k);
  const c = D.compras[0];
  const f = compraACampos(c);
  assert.equal(f.Total, String(c.total));
  assert.ok(!JSON.parse(f.Datos).proveedorId);
  const cb = compraDeItem({ id: c.id, fields: f });
  for (const k of ["proveedorId", "proveedor", "rut", "fecha", "documento", "moneda", "total", "items", "notas"]) assert.deepEqual(cb[k], c[k], k);
});

test("demo: guardar y quitar", async () => {
  const s = new MockProveedoresStore(D);
  const n = await s.guardar({ nombre: "Nuevo" });
  assert.ok(n.id);
  assert.equal((await s.proveedores()).length, 6);
  await s.quitar(n.id);
  const k = await s.guardarCompra({ proveedorId: "p1", fecha: "2026-12-01", items: [] });
  assert.ok((await s.compras()).some((x) => x.id === k.id));
});

test("materiales: de Centros de costo sólo materiales y equipos", () => {
  const L = lineasHistorial({ proveedores: D.proveedores, gastos: [
    { id: "a", fecha: "2026-11-01", categoria: "Subcontratos", descripcion: "Montaje", proveedor: "Montajes RyR", moneda: "CLP", monto: 5 },
    { id: "b", fecha: "2026-11-02", categoria: "Materiales", descripcion: "Escalerillas", proveedor: "Aceros del Pacífico", moneda: "CLP", monto: 5 }] });
  assert.equal(L.length, 2); // en el historial del proveedor aparecen los dos
  assert.deepEqual(materiales(L).map((m) => m.material), ["Escalerillas"]);
});
