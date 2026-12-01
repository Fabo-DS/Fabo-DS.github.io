import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import {
  isoConfig, withStoredTemplates, findTemplate, projectTemplateCode, useProjectStructure, resolveStructure,
  optionalPaths, templatePaths, missingFolders, folderRules, checkTemplate, cleanStructure, joinOptionals, parseOptionals,
} from "../iso.js";
import { templateFromFields, templateToFields } from "../plantillas.js";

// Carga el /config/iso.js real (script clásico) en una ventana simulada.
const win = {};
vm.runInNewContext(fs.readFileSync(new URL("../../config/iso.js", import.meta.url), "utf8"), { window: win });
const cfg = () => isoConfig(win);

test("plantilla por defecto AEI: automatización, electricidad e instrumentación, sin mecánica ni montaje", () => {
  const c = cfg();
  assert.equal(c.plantillaPorDefecto, "AEI");
  const aei = findTemplate(c, "AEI");
  const base = resolveStructure(aei.estructura, []);
  const paths = templatePaths({ ...c, estructura: base }).map((t) => t.path);
  assert.ok(paths.includes("01 Ingeniería/AT Automatización y control"));
  assert.ok(paths.includes("01 Ingeniería/EL Electricidad"));
  assert.ok(paths.includes("01 Ingeniería/IN Instrumentación"));
  assert.ok(paths.includes("99 Obsoletos"));
  assert.ok(!paths.some((p) => /Mecánica|montaje|estructural/i.test(p)), paths.join("\n"));
  assert.deepEqual(optionalPaths(aei.estructura).map((o) => o.nombre),
    ["ME Mecánica", "CI Civil y estructuras", "Recepción de calidad estructural", "08 Construcción y montaje"]);
  assert.deepEqual(checkTemplate(aei, c), []);
});

test("proyectos que ya existían (sin plantilla) siguen con la estructura anterior", () => {
  const c = cfg();
  assert.equal(projectTemplateCode(c, { codigo: "TOVAKU" }), "GENERAL");
  useProjectStructure(c, { codigo: "TOVAKU" });
  assert.ok(templatePaths(c).some((t) => t.path === "01 Ingeniería/MEC Mecánica"));
  assert.equal(folderRules(c, "01 Ingeniería/MEC Mecánica/x").disciplina, "ME");
  // Plantilla desconocida: también la anterior.
  assert.equal(projectTemplateCode(c, { plantilla: "NOEXISTE" }), "GENERAL");
});

test("opcionales activadas por proyecto", () => {
  const c = cfg();
  useProjectStructure(c, { plantilla: "aei", opcionales: "01 Ingeniería/ME Mecánica;08 Construcción y montaje" });
  const paths = templatePaths(c).map((t) => t.path);
  assert.ok(paths.includes("01 Ingeniería/ME Mecánica"));
  assert.ok(paths.includes("08 Construcción y montaje"));
  assert.ok(!paths.includes("01 Ingeniería/CI Civil y estructuras"));
  assert.equal(folderRules(c, "01 Ingeniería/IN Instrumentación").disciplina, "IN");
  assert.equal(folderRules(c, "00 Gestión del proyecto/Actas internas").acceso, "restringida");
  // Sólo faltan las que no existen; nunca propone borrar.
  const miss = missingFolders(c, ["00 Gestión del proyecto", "MiCarpetaVieja"]);
  assert.ok(!miss.includes("00 Gestión del proyecto"));
  assert.ok(miss.includes("01 Ingeniería"));
  assert.deepEqual(parseOptionals(" a ; ;b"), ["a", "b"]);
  assert.equal(joinOptionals(["a", "b"]), "a;b");
});

test("plantillas guardadas reemplazan a las de fábrica y pueden marcarse por defecto", () => {
  const c = cfg();
  const merged = withStoredTemplates(c, [
    { codigo: "AEI", nombre: "AEI editada", estructura: [{ nombre: "01 Ingeniería" }], id: "1" },
    { codigo: "SOLO-EL", nombre: "Sólo eléctrica", estructura: [{ nombre: "EL" }], porDefecto: true, id: "2" },
  ]);
  assert.equal(findTemplate(merged, "AEI").nombre, "AEI editada");
  assert.equal(findTemplate(merged, "AEI").base.nombre, "Automatización, electricidad e instrumentación");
  assert.equal(merged.plantillaPorDefecto, "SOLO-EL");
  assert.equal(merged.plantillas.length, 3);
  // Las de fábrica siguen disponibles para restablecer.
  assert.equal(withStoredTemplates(merged, []).plantillas.length, 2);
});

test("validación de plantillas", () => {
  const ok = { codigo: "X1", nombre: "X", estructura: [{ nombre: "A", subcarpetas: [{ nombre: "B" }] }] };
  assert.deepEqual(checkTemplate(ok), []);
  const errs = checkTemplate({ codigo: "a b", nombre: "", estructura: [{ nombre: "A" }, { nombre: "a" }, { nombre: "C:D" }, { nombre: "" }, { nombre: "E", acceso: "x" }] });
  assert.ok(errs.some((e) => /código/.test(e)));
  assert.ok(errs.some((e) => /nombre de la plantilla/.test(e)));
  assert.ok(errs.some((e) => /repetida/.test(e)));
  assert.ok(errs.some((e) => /no admite/.test(e)));
  assert.ok(errs.some((e) => /sin nombre/.test(e)));
  assert.ok(errs.some((e) => /acceso/.test(e)));
});

test("guardar y leer una plantilla de la lista", () => {
  const t = { codigo: "aei", nombre: " AEI ", descripcion: "d", porDefecto: true,
    estructura: [{ nombre: " 01 Ingeniería ", acceso: "normal", disciplina: "at", opcional: false, subcarpetas: [] }] };
  const f = templateToFields(t);
  assert.equal(f.Codigo, "AEI"); assert.equal(f.Title, "AEI");
  const back = templateFromFields(f, "7");
  assert.equal(back.id, "7"); assert.equal(back.porDefecto, true); assert.equal(back.origen, "lista");
  assert.deepEqual(back.estructura, [{ nombre: "01 Ingeniería", disciplina: "AT" }]);
  assert.equal(templateFromFields({ Codigo: "X", Estructura: "{roto" }), null);
  assert.deepEqual(cleanStructure([{ nombre: "A", nota: " " }]), [{ nombre: "A" }]);
});
