import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
import { isoConfig } from "../iso.js";
import { groupNames, desiredMembers, planFolders, previewChanges, MockPermissions } from "../permisos.js";

const win = {};
vm.runInNewContext(readFileSync(new URL("../../config/iso.js", import.meta.url), "utf8"), { window: win });
const cfg = isoConfig(win);

const users = [
  { correo: "Admin@x.cl", rol: "Administrador", proyectos: "" },
  { correo: "jefe@x.cl", rol: "Jefe de proyecto", proyectos: "TOVAKU" },
  { correo: "ing@x.cl", rol: "ingeniero", proyectos: "OTRO; tovaku" },
  { correo: "vis@x.cl", rol: "Visita", proyectos: "TOVAKU" },
  { correo: "otro@x.cl", rol: "Ingeniero", proyectos: "OTRO" },
  { correo: "", rol: "Visita", proyectos: "TOVAKU" },
];

test("grupos por proyecto y sus miembros", () => {
  assert.deepEqual(Object.values(groupNames("tovaku")), ["TOVAKU Visitas", "TOVAKU Ingenieros", "TOVAKU Jefes", "TOVAKU Administradores"]);
  assert.deepEqual(desiredMembers("TOVAKU", users), {
    "TOVAKU Visitas": ["vis@x.cl"], "TOVAKU Ingenieros": ["ing@x.cl"], "TOVAKU Jefes": ["jefe@x.cl"], "TOVAKU Administradores": ["admin@x.cl"],
  });
});

test("plan de carpetas según la matriz", () => {
  const plan = planFolders(cfg, "TOVAKU");
  const root = plan.find((p) => p.path === "");
  assert.equal(root.assignments["TOVAKU Ingenieros"], "Colaborar sin eliminar");
  assert.equal(root.assignments["TOVAKU Visitas"], "Leer");
  const ges = plan.find((p) => p.path === "00 Gestión del proyecto");
  assert.deepEqual(ges.assignments, { "TOVAKU Jefes": "Editar", "TOVAKU Administradores": "Control total" });
  // Las subcarpetas de Gestión heredan de ella: no se listan.
  assert.ok(!plan.some((p) => p.path.startsWith("00 Gestión del proyecto/")));
  assert.equal(plan.find((p) => p.path === "99 Obsoletos").assignments["TOVAKU Ingenieros"], "Leer");
  assert.ok(!plan.some((p) => p.path === "01 Ingeniería"));
});

test("vista previa: quién pierde y quién gana acceso", () => {
  const current = [{ email: "a@x.cl", via: "Miembros" }, { email: "b@x.cl", via: "Miembros" }, { email: "owner@x.cl", via: "Propietarios" }, { email: "A@x.cl", via: "Otro" }];
  const r = previewChanges(current, new Set(["b@x.cl", "c@x.cl"]), new Set(["owner@x.cl"]));
  assert.deepEqual(r.lose.map((p) => p.email), ["a@x.cl"]);
  assert.deepEqual(r.lose[0].via, ["Miembros", "Otro"]);
  assert.deepEqual(r.gain, [{ email: "c@x.cl" }]);
});

test("simulador", async () => {
  const m = new MockPermissions(["a@x.cl"]);
  assert.equal((await m.folderAccess("/x")).unique, false);
  assert.deepEqual(await m.syncGroup("T Jefes", ["j@x.cl"]), { added: ["j@x.cl"], removed: [] });
  await m.applyFolder("/x", { "T Jefes": "Editar" });
  const acc = await m.folderAccess("/x");
  assert.equal(acc.unique, true);
  assert.deepEqual(acc.assignments.map((a) => a.title), ["Propietarios de Documentación", "T Jefes"]);
});
