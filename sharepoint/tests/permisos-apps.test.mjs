import { test } from "node:test";
import assert from "node:assert/strict";
import { definirApps, miembrosApp, planApp, proyectosAfectados, AccesoSharePoint } from "../permisos-apps.js";

const ADMIN = { sitio: "/sites/Administracion", hostname: "h.sharepoint.com", grupos: { usuarios: "Plataforma Usuarios", administradores: "Plataforma Administradores" } };
const apps = definirApps({ admin: ADMIN, cot: { sitio: "/sites/Cotizaciones", listas: {} }, fin: {} });
const app = (id) => apps.find((a) => a.id === id);

const USERS = [
  { correo: "ana@x.cl", rol: "Administrador", proyectos: "" },
  { correo: "ing@x.cl", rol: "Ingeniero", proyectos: "PRY01" },
  { correo: "jefe@x.cl", rol: "Jefe de proyecto", proyectos: "PRY01; PRY02" },
  { correo: "vis@x.cl", rol: "Visita", proyectos: "PRY02" },
];

test("definirApps: datos de dinero siempre en el sitio de administración, nunca en Tovaku", () => {
  for (const id of ["centros", "finanzas", "proveedores"]) assert.equal(app(id).sitio, "/sites/Administracion");
  assert.equal(app("documental").sitio, "/sites/Tovaku");
  assert.equal(app("cotizaciones").sitio, "/sites/Cotizaciones");
  assert.deepEqual(app("finanzas").listas.map((l) => l.nombre), ["FacturasCC", "PagosCC", "ConfigFinanzas"]);
  assert.deepEqual(app("centros").carpetas.map((c) => c.ruta), ["Centros de costo"]);
});

test("miembrosApp: cotizaciones = equipo con rol que cotiza; administradores aparte", () => {
  const m = miembrosApp(app("cotizaciones"), { users: USERS, equipoCot: [{ correo: "ING@x.cl" }, { correo: "vis@x.cl" }, { correo: "ana@x.cl" }], adminsCfg: [] });
  assert.deepEqual(m.usuarios, ["ing@x.cl"]); // la visita no cotiza; la administradora va en su grupo
  assert.deepEqual(m.administradores, ["ana@x.cl"]);
});

test("miembrosApp: finanzas = sólo el acceso de ConfigFinanzas (también la administradora que esté ahí); todos = registrados", () => {
  const f = miembrosApp(app("finanzas"), { users: USERS, accesoFin: ["Conta@x.cl", "ana@x.cl"], adminsCfg: [] });
  assert.deepEqual(f.usuarios, ["ana@x.cl", "conta@x.cl"]);
  // El grupo de administradores no recibe permiso en las listas de Finanzas.
  assert.ok(planApp(app("finanzas")).every((o) => Object.keys(o.asignaciones).length === 1 && o.asignaciones["Finanzas Usuarios"]));
  const t = miembrosApp(app("documental"), { users: USERS, adminsCfg: ["fijo@x.cl"] });
  assert.deepEqual(t.usuarios, ["ana@x.cl", "fijo@x.cl", "ing@x.cl", "jefe@x.cl", "vis@x.cl"]);
  assert.deepEqual(t.administradores, ["ana@x.cl", "fijo@x.cl"]);
});

test("miembrosApp: centros de costo = sólo jefes de proyecto (+ administradores en su grupo)", () => {
  assert.equal(app("centros").grupos.usuarios, "Centros Usuarios");
  const c = miembrosApp(app("centros"), { users: USERS, adminsCfg: ["fijo@x.cl"] });
  assert.deepEqual(c.usuarios, ["jefe@x.cl"]); // el ingeniero y la visita no entran
  assert.deepEqual(c.administradores, ["ana@x.cl", "fijo@x.cl"]);
});

test("planApp: grupo de la app con su nivel y administradores con Editar", () => {
  const p = planApp(app("cotizaciones"));
  assert.deepEqual(p.find((o) => o.nombre === "CotizacionesEquipo").asignaciones, { "Cotizaciones Usuarios": "Leer", "Plataforma Administradores": "Editar" });
  assert.deepEqual(p.find((o) => o.nombre === "Ofertas"), { tipo: "carpeta", nombre: "Ofertas", asignaciones: { "Cotizaciones Usuarios": "Colaborar", "Plataforma Administradores": "Editar" } });
});

test("proyectosAfectados: sólo los proyectos que cambian; administrador = todos", () => {
  const todos = [{ codigo: "PRY01" }, { codigo: "PRY02" }, { codigo: "PRY03" }];
  const u = { correo: "a@x.cl", rol: "Ingeniero", proyectos: "PRY01;PRY02" };
  assert.deepEqual(proyectosAfectados(u, { ...u, proyectos: "pry02;PRY03" }, todos), ["PRY01", "PRY03"]);
  assert.deepEqual(proyectosAfectados(null, u, todos), ["PRY01", "PRY02"]);
  assert.deepEqual(proyectosAfectados(u, null, todos), ["PRY01", "PRY02"]);
  assert.deepEqual(proyectosAfectados(u, { ...u, rol: "Jefe de proyecto" }, todos), ["PRY01", "PRY02"]);
  assert.deepEqual(proyectosAfectados(u, { ...u, rol: "Administrador" }, todos), ["PRY01", "PRY02", "PRY03"]);
  assert.deepEqual(proyectosAfectados(u, { ...u }, todos), []);
});

// SharePoint simulado: listas, carpetas y grupos en memoria, para probar proteger() y sincronizar().
function fakeClient(store) {
  return {
    async listaUnica(t) { return store.listas.has(t) ? store.listas.get(t) : null; },
    async carpetaUnica(u) { return store.carpetas.has(u) ? store.carpetas.get(u) : null; },
    async applyList(t, a) { store.listas.set(t, true); store.aplicado.push([t, a]); },
    async applyFolder(u, a) { store.carpetas.set(u, true); store.aplicado.push([u, a]); },
    async findGroup(n) { return store.grupos.has(n) ? { Id: n } : null; },
    async syncGroup(n, emails) { const antes = store.grupos.get(n) || []; store.grupos.set(n, emails); return { added: emails.filter((e) => !antes.includes(e)), removed: antes.filter((e) => !emails.includes(e)) }; },
  };
}

test("proteger Finanzas: listas existentes, y facturas/pagos de cada centro de costo", async () => {
  const store = { listas: new Map([["FacturasCC", false], ["PagosCC", false]]), carpetas: new Map([
    ["/sites/Administracion/Shared Documents/Centros de costo/CC-1 - Uno/Facturas emitidas", false],
    ["/sites/Administracion/Shared Documents/Centros de costo/CC-1 - Uno/Pagos", false],
  ]), grupos: new Map(), aplicado: [] };
  const graph = async (url) => {
    if (url.endsWith("/drive?$select=webUrl")) return { webUrl: "https://h.sharepoint.com/sites/Administracion/Shared%20Documents" };
    if (url === "/sites/h.sharepoint.com:/sites/Administracion?$select=id") return { id: "sitio-adm" };
    // Nunca dos rutas con ":" seguidas: Graph responde "Resource not found for the segment 'root:'".
    assert.ok(!/:\/drive\/root:/.test(url.replace("/sites/sitio-adm/", "")), url);
    if (url.includes("Centros%20de%20costo%2FCC-1") || url.includes("Centros%20de%20costo/CC-1")) return { value: [{ name: "Facturas emitidas", folder: {} }, { name: "Pagos", folder: {} }, { name: "Gastos", folder: {} }] };
    if (url.includes("Centros%20de%20costo:")) return { value: [{ name: "CC-1 - Uno", folder: {} }, { name: "suelto.pdf" }] };
    throw Object.assign(new Error("no"), { status: 404 });
  };
  const acc = new AccesoSharePoint(graph, null, apps);
  acc.cliente = () => fakeClient(store);
  const r = await acc.proteger(app("finanzas"), { users: USERS, accesoFin: ["conta@x.cl"], adminsCfg: [] });
  assert.deepEqual(r.faltan, ["ConfigFinanzas"]);
  assert.deepEqual(r.aplicadas, ["FacturasCC", "PagosCC", "Centros de costo/CC-1 - Uno/Facturas emitidas", "Centros de costo/CC-1 - Uno/Pagos"]);
  assert.deepEqual(store.grupos.get("Finanzas Usuarios"), ["conta@x.cl"]);
  const est = await acc.estado(app("finanzas"));
  assert.equal(est.protegidas, 4); assert.deepEqual(est.faltan, ["ConfigFinanzas"]);

  // Sincronizar: sólo las aplicaciones ya protegidas (con grupo creado).
  const s = await acc.sincronizar({ users: USERS, accesoFin: ["conta@x.cl", "otra@x.cl"], adminsCfg: [] }, ["finanzas", "cotizaciones"]);
  assert.deepEqual(s, [{ id: "finanzas", cambios: 1 }]);
  assert.ok(s.every((x) => !x.error));
  assert.equal(store.grupos.has("Cotizaciones Usuarios"), false);
});

test("cartera de clientes: jefes modifican, el equipo de Cotizaciones lee; Clientes ya no es de Cotizaciones", () => {
  const cli = app("clientes");
  assert.equal(cli.sitio, "/sites/Cotizaciones");
  assert.equal(cli.grupos.usuarios, "Clientes Usuarios");
  assert.ok(!app("cotizaciones").listas.some((l) => l.nombre === "Clientes"));
  assert.deepEqual(planApp(cli), [{ tipo: "lista", nombre: "Clientes",
    asignaciones: { "Cotizaciones Usuarios": "Colaborar sin eliminar", "Clientes Usuarios": "Colaborar", "Plataforma Administradores": "Editar" } }]);
  assert.deepEqual(miembrosApp(cli, { users: USERS, adminsCfg: [] }).usuarios, ["jefe@x.cl"]);
  // En otro sitio no se mezcla el grupo de Cotizaciones.
  const otra = definirApps({ admin: ADMIN, cot: { sitio: "/sites/Cotizaciones" }, cli: { sitio: "/sites/Comercial", lista: "Clientes" }, fin: {} }).find((a) => a.id === "clientes");
  assert.deepEqual(Object.keys(planApp(otra)[0].asignaciones), ["Clientes Usuarios", "Plataforma Administradores"]);
});

test("cartera de proveedores: jefes modifican; proveedores y compras en el sitio de administración", () => {
  const p = app("proveedores");
  assert.equal(p.sitio, "/sites/Administracion");
  assert.equal(p.grupos.usuarios, "Proveedores Usuarios");
  assert.deepEqual(planApp(p).map((o) => o.nombre), ["Proveedores", "ComprasProveedores"]);
  assert.deepEqual(planApp(p)[1].asignaciones, { "Proveedores Usuarios": "Colaborar", "Plataforma Administradores": "Editar" });
  assert.deepEqual(miembrosApp(p, { users: USERS, adminsCfg: [] }).usuarios, ["jefe@x.cl"]);
});
