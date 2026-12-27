import { test } from "node:test";
import assert from "node:assert/strict";
import {
  ROLES, REQUEST, normalizeRole, resolveUser, permissions, visibleProjects, canResolveRequest,
  validateUser, assertKeepsAnAdmin, MockRoleRegistry, conProyectosCreados, asignacionesPendientes,
} from "../roles.js";

const users = [
  { id: "1", nombre: "Admin", correo: "admin@x.cl", rol: "Administrador", proyectos: [] },
  { id: "2", nombre: "Jefe", correo: "jefe@x.cl", rol: "Jefe de proyecto", proyectos: ["PRY01"] },
  { id: "3", nombre: "Ing", correo: "ing@x.cl", rol: "ingeniero", proyectos: ["PRY01", "gen"] },
  { id: "4", nombre: "Vis", correo: "vis@x.cl", rol: "Visita", proyectos: ["PRY01"] },
];
const P1 = { codigo: "PRY01" }, P2 = { codigo: "PRY02" }, GEN = { codigo: "GEN" };
const who = (email) => resolveUser({ email }, users);

test("normalizeRole acepta variantes", () => {
  assert.equal(normalizeRole("jefe"), ROLES.JEFE);
  assert.equal(normalizeRole("ADMIN"), ROLES.ADMIN);
  assert.equal(normalizeRole("Ingeniera"), ROLES.INGENIERO);
  assert.equal(normalizeRole("visita"), ROLES.VISITA);
  assert.equal(normalizeRole("otro"), null);
});

test("resolveUser: registrado, por defecto, configuración inicial y administradores fijos", () => {
  assert.equal(who("ING@x.cl").role, ROLES.INGENIERO);
  const anon = who("nadie@x.cl");
  assert.equal(anon.role, ROLES.VISITA);
  assert.deepEqual(anon.projects, []);
  const first = resolveUser({ email: "a@x.cl" }, []);
  assert.equal(first.role, ROLES.ADMIN);
  assert.equal(first.provisional, true);
  // Con un administrador fijo en la configuración ya no hay administrador provisional.
  const cfg = { administradores: ["boss@x.cl"], rolPorDefecto: "Visita" };
  assert.equal(resolveUser({ email: "a@x.cl" }, [], cfg).role, ROLES.VISITA);
  assert.equal(resolveUser({ email: "BOSS@x.cl" }, [], cfg).role, ROLES.ADMIN);
});

test("permisos por rol", () => {
  const vis = permissions(who("vis@x.cl"), P1);
  assert.equal(vis.read, true); assert.equal(vis.upload, false); assert.equal(vis.delete, false);
  const ing = permissions(who("ing@x.cl"), P1);
  assert.equal(ing.upload, true); assert.equal(ing.delete, "request"); assert.equal(ing.approveDeletes, false);
  assert.equal(permissions(who("ing@x.cl"), GEN).upload, true, "código sin distinguir mayúsculas");
  assert.equal(permissions(who("ing@x.cl"), P2).read, false, "proyecto no asignado");
  const jefe = permissions(who("jefe@x.cl"), P1);
  assert.equal(jefe.delete, "direct"); assert.equal(jefe.approveDeletes, true); assert.equal(jefe.manageUsers, false);
  assert.equal(permissions(who("jefe@x.cl"), P2).delete, false);
  const adm = permissions(who("admin@x.cl"), P2);
  assert.equal(adm.delete, "direct"); assert.equal(adm.manageUsers, true); assert.equal(adm.manageProjects, true);
  assert.equal(permissions(who("admin@x.cl"), null).read, true, "toda la biblioteca sólo admin");
  assert.equal(permissions(who("ing@x.cl"), null).read, false);
});

test("visibleProjects filtra por asignación", () => {
  const all = [P1, P2, GEN];
  assert.deepEqual(visibleProjects(who("ing@x.cl"), all).map((p) => p.codigo), ["PRY01", "GEN"]);
  assert.equal(visibleProjects(who("admin@x.cl"), all).length, 3);
  assert.equal(visibleProjects(who("nadie@x.cl"), all).length, 0);
  assert.equal(visibleProjects(who("vis@x.cl"), [{ code: "PRY01" }]).length, 1, "acepta {code} del control documental");
});

test("sólo el jefe del proyecto (o un admin) resuelve una solicitud pendiente", () => {
  const req = { proyecto: "PRY01", estado: REQUEST.PENDING };
  assert.equal(canResolveRequest(who("jefe@x.cl"), req), true);
  assert.equal(canResolveRequest(who("jefe@x.cl"), { ...req, proyecto: "PRY02" }), false);
  assert.equal(canResolveRequest(who("ing@x.cl"), req), false);
  assert.equal(canResolveRequest(who("admin@x.cl"), { ...req, proyecto: "X" }), true);
  assert.equal(canResolveRequest(who("jefe@x.cl"), { ...req, estado: REQUEST.APPROVED }), false);
});

test("validateUser y no quedarse sin administradores", () => {
  assert.throws(() => validateUser({ nombre: "a", correo: "malo", rol: "Visita" }), /correo/);
  assert.throws(() => validateUser({ nombre: "a", correo: "jefe@x.cl", rol: "Visita" }, users), /Ya existe/);
  const u = validateUser({ nombre: " Ana ", correo: "Ana@X.cl", rol: "ingeniero", proyectos: "pry01; PRY01, gen" });
  assert.deepEqual(u, { id: undefined, nombre: "Ana", correo: "ana@x.cl", rol: ROLES.INGENIERO, proyectos: ["PRY01", "GEN"] });
  assert.throws(() => assertKeepsAnAdmin(users, { id: "1", remove: true }), /al menos un administrador/);
  assert.throws(() => assertKeepsAnAdmin(users, { id: "1", rol: ROLES.VISITA }), /al menos un administrador/);
  assert.doesNotThrow(() => assertKeepsAnAdmin(users, { id: "2", remove: true }));
});

test("flujo de borrado en el registro demo: ingeniero solicita, jefe aprueba y se borra", async () => {
  const reg = new MockRoleRegistry(users);
  const ing = who("ing@x.cl"), jefe = who("jefe@x.cl");
  const req = await reg.createRequest({ nombre: "plano.pdf", proyecto: "PRY01", driveId: "d", itemId: "i1", motivo: "duplicado" }, ing);
  assert.equal(req.estado, REQUEST.PENDING);
  await assert.rejects(reg.resolveRequest(req, true, ing, "", async () => {}), /No puedes/);
  const borrados = [];
  const done = await reg.resolveRequest(req, true, jefe, "ok", async (d, i) => borrados.push(`${d}/${i}`));
  assert.equal(done.estado, REQUEST.APPROVED);
  assert.deepEqual(borrados, ["d/i1"]);
  const rej = await reg.createRequest({ nombre: "b.pdf", proyecto: "PRY01", driveId: "d", itemId: "i2" }, ing);
  const r2 = await reg.resolveRequest(rej, false, jefe, "se necesita", async () => { throw new Error("no debe borrar"); });
  assert.equal(r2.estado, REQUEST.REJECTED);
});

test("jefe de proyecto agrega proyectos; ingeniero y visita no; editar ajenos sigue siendo de admin", () => {
  assert.equal(permissions(who("jefe@x.cl"), null).addProjects, true);
  assert.equal(permissions(who("jefe@x.cl"), null).manageProjects, false);
  assert.equal(permissions(who("ing@x.cl"), null).addProjects, false);
  assert.equal(permissions(who("vis@x.cl"), null).addProjects, false);
  assert.equal(permissions(who("admin@x.cl"), null).addProjects, true);
});

test("conProyectosCreados: el jefe ve y lleva al instante el proyecto que creó", () => {
  const projs = [P1, { codigo: "NUEVO", creadoPor: "JEFE@x.cl" }, { codigo: "OTRO", creadoPor: "ing@x.cl" }];
  const j = conProyectosCreados(who("jefe@x.cl"), projs);
  assert.deepEqual(j.projects, ["PRY01", "NUEVO"]);
  assert.equal(permissions(j, { codigo: "NUEVO" }).delete, "direct");
  assert.deepEqual(visibleProjects(j, projs).map((p) => p.codigo), ["PRY01", "NUEVO"]);
  // A un ingeniero no se le asigna nada por la columna (sólo jefes crean proyectos).
  assert.deepEqual(conProyectosCreados(who("ing@x.cl"), projs).projects, ["PRY01", "gen"]);
});

test("asignacionesPendientes: filas de jefes a las que falta el proyecto que crearon", () => {
  const projs = [{ codigo: "nuevo", creadoPor: "jefe@x.cl" }, { codigo: "PRY01", creadoPor: "jefe@x.cl" }, { codigo: "X", creadoPor: "ing@x.cl" }];
  const r = asignacionesPendientes(projs, users);
  assert.equal(r.length, 1);
  assert.equal(r[0].user.id, "2");
  assert.deepEqual(r[0].proyectos, ["PRY01", "NUEVO"]);
  assert.deepEqual(asignacionesPendientes(projs, [{ ...users[1], proyectos: ["PRY01", "NUEVO"] }]), []);
});

test("código de proyecto cambiado: huérfanos y reemplazo en las filas de usuario", async () => {
  const { codigosHuerfanos, reemplazarCodigos } = await import("../roles.js");
  const users = [
    { id: "1", rol: "Ingeniero", proyectos: ["viejo", "B"] }, { id: "2", rol: "Jefe de proyecto", proyectos: ["B"] },
    { id: "3", rol: "Administrador", proyectos: ["VIEJO"] }, { id: "4", rol: "Visita", proyectos: "VIEJO; NUEVO" },
  ];
  assert.deepEqual(codigosHuerfanos(users, [{ codigo: "NUEVO" }, { codigo: "B" }]), ["VIEJO"]);
  assert.deepEqual(reemplazarCodigos(users, [{ antes: "VIEJO", ahora: "NUEVO" }]).map((x) => [x.user.id, x.proyectos]), [["1", ["NUEVO", "B"]], ["4", ["NUEVO"]]]);
});
