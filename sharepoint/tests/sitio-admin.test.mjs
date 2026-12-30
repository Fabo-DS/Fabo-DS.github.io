import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
import { listasAdmin, planPermisos, miembrosGrupos, claveFila } from "../sitio-admin.js";
import { sharedRolesConfig, resolveUser, ROLES } from "../roles.js";
import { ProjectRegistry } from "../proyectos.js";

test("config: roles y proyectos apuntan al sitio de administración", () => {
  const win = {};
  for (const f of ["sitio-admin.js", "roles.js", "proyectos.js"]) {
    vm.runInNewContext(readFileSync(new URL(`../../config/${f}`, import.meta.url), "utf8"), { window: win });
  }
  globalThis.window = win;
  try {
    assert.equal(win.ABSOLUTE_SITIO_ADMIN.sitio, "/sites/Administracion");
    assert.equal(sharedRolesConfig().sitio, "/sites/Administracion");
    assert.equal(new ProjectRegistry(() => {}).sitePath, "/sites/Administracion");
    const nombres = listasAdmin().map((l) => l.nombre);
    assert.deepEqual(nombres, ["UsuariosPlataforma", "Proyectos", "SolicitudesBorrado", "ActividadDocumentos", "PlantillasCarpetas", "DocumentosCompartidos"]);
  } finally { delete globalThis.window; }
});

test("sin config: respaldo también en el sitio de administración", () => {
  assert.equal(sharedRolesConfig().sitio, "/sites/Administracion");
  assert.equal(new ProjectRegistry(() => {}).sitePath, "/sites/Administracion");
});

test("planPermisos: lectura para todos, edición para administradores, actividad sólo propia", () => {
  const p = planPermisos({ usuarios: "U", administradores: "A" });
  assert.deepEqual(p.usuarios.asignaciones, { U: "Leer", A: "Editar" });
  assert.equal(p.actividad.soloPropios, true);
  assert.equal(p.solicitudes.asignaciones.U, "Colaborar sin eliminar");
});

test("miembrosGrupos: todos los registrados y los administradores aparte", () => {
  const m = miembrosGrupos([
    { correo: "Ana@x.cl", rol: "Ingeniero" }, { correo: "jefe@x.cl", rol: "Administrador" },
    { correo: "", rol: "Visita" }, { correo: "raro@x.cl", rol: "???" },
  ], ["fijo@x.cl"]);
  assert.deepEqual(m.usuarios, ["ana@x.cl", "fijo@x.cl", "jefe@x.cl"]);
  assert.deepEqual(m.administradores, ["fijo@x.cl", "jefe@x.cl"]);
});

test("claveFila: ignora columnas ajenas y espacios", () => {
  assert.equal(claveFila({ Title: "a ", Correo: "x", Otro: 1 }, ["Correo"]), claveFila({ Title: "a", Correo: "x" }, ["Correo"]));
});

test("resolveUser: sin acceso al sitio no hay administrador provisional", () => {
  assert.equal(resolveUser({ email: "a@x.cl" }, [], undefined, true).role, ROLES.ADMIN);
  const u = resolveUser({ email: "a@x.cl" }, [], undefined, false);
  assert.equal(u.role, ROLES.VISITA);
  assert.ok(!u.provisional);
});

test("claveFila: usuarios se comparan sólo por correo (no se duplica al cambiar el rol)", () => {
  const cols = ["Correo", "Rol", "Proyectos"];
  const vieja = { Title: "Bryan", Correo: "B@x.cl", Rol: "Jefe de proyecto", Proyectos: "P1" };
  const nueva = { Title: "Bryan", Correo: "b@x.cl ", Rol: "Administrador", Proyectos: "" };
  assert.equal(claveFila(vieja, cols, "Correo"), claveFila(nueva, cols, "Correo"));
  assert.notEqual(claveFila(vieja, cols), claveFila(nueva, cols));
});

test("resolveUser: correo repetido usa el rol más alto", () => {
  const users = [
    { id: "1", nombre: "B", correo: "b@x.cl", rol: "Jefe de proyecto", proyectos: ["P1"] },
    { id: "2", nombre: "B", correo: "b@x.cl", rol: "Administrador", proyectos: [] },
  ];
  assert.equal(resolveUser({ email: "b@x.cl" }, users).role, ROLES.ADMIN);
  assert.equal(resolveUser({ email: "b@x.cl" }, users.slice().reverse()).role, ROLES.ADMIN);
});

test("planPermisos: los jefes agregan proyectos sin eliminar; miembrosGrupos los separa", () => {
  const p = planPermisos({ usuarios: "U", administradores: "A", jefes: "J" });
  assert.deepEqual(p.proyectos.asignaciones, { U: "Leer", J: "Colaborar sin eliminar", A: "Editar" });
  assert.deepEqual(p.usuarios.asignaciones, { U: "Leer", A: "Editar" });
  const m = miembrosGrupos([{ correo: "j@x.cl", rol: "Jefe de proyecto" }, { correo: "a@x.cl", rol: "Administrador" }]);
  assert.deepEqual(m.jefes, ["j@x.cl"]);
});
