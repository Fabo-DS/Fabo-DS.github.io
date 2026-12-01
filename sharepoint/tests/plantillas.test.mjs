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
  assert.ok(paths.includes("02_INGENIERIA/02_Automatizacion_Control/03_PLC/Siemens"));
  assert.ok(paths.includes("02_INGENIERIA/03_Electricidad/02_Diagramas_Unilineales"));
  assert.ok(paths.includes("02_INGENIERIA/04_Instrumentacion/09_Calibraciones"));
  assert.ok(paths.includes("99_OBSOLETOS"));
  assert.ok(!paths.some((p) => /Mecanica|MONTAJE|Estructural/i.test(p)), paths.join("\n"));
  assert.deepEqual(optionalPaths(aei.estructura).map((o) => o.nombre),
    ["08_Mecanica", "09_Civil_y_Estructuras", "04_MONTAJE_E_INSTALACION", "06_Recepcion_Calidad_Estructural"]);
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
  useProjectStructure(c, { plantilla: "aei", opcionales: "02_INGENIERIA/08_Mecanica;04_MONTAJE_E_INSTALACION" });
  const paths = templatePaths(c).map((t) => t.path);
  assert.ok(paths.includes("02_INGENIERIA/08_Mecanica"));
  assert.ok(paths.includes("04_MONTAJE_E_INSTALACION"));
  assert.ok(!paths.includes("02_INGENIERIA/09_Civil_y_Estructuras"));
  assert.equal(folderRules(c, "02_INGENIERIA/04_Instrumentacion/04_Hojas_de_Datos").disciplina, "IN");
  assert.equal(folderRules(c, "00_GESTION_PROYECTO/04_Carta_Gantt").acceso, "restringida");
  assert.equal(folderRules(c, "01_ANTECEDENTES_CLIENTE/03_Planos_Existentes").externo, true);
  // Sólo faltan las que no existen; nunca propone borrar.
  const miss = missingFolders(c, ["00_GESTION_PROYECTO", "MiCarpetaVieja"]);
  assert.ok(!miss.includes("00_GESTION_PROYECTO"));
  assert.ok(miss.includes("02_INGENIERIA"));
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
