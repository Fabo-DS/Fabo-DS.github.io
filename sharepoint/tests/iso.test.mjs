import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";
import {
  isoConfig, parseNameCode, checkFile, copySignals, folderRules, missingFolders, templatePaths,
  nextNumber, withCode, accessFor, reviewReport, codeFields,
} from "../iso.js";

// Usa la configuración real de /config/iso.js.
const win = {};
vm.runInNewContext(readFileSync(new URL("../../config/iso.js", import.meta.url), "utf8"), { window: win });
const cfg = isoConfig(win);
const kinds = (r) => r.issues.map((i) => i.kind).sort();

test("lee el código al inicio del nombre", () => {
  const p = parseNameCode(cfg, "abs-tovaku-mec-pl-0001 Plano general.pdf");
  assert.equal(p.code, "ABS-TOVAKU-MEC-PL-0001");
  assert.equal(p.title, "Plano general");
  assert.equal(parseNameCode(cfg, "ABS-TOVAKU-MEC-PL-0001.pdf").title, "");
  assert.equal(parseNameCode(cfg, "ABS-TOVAKU-MEC-PL-0001_Plano.pdf").title, "Plano");
  assert.equal(parseNameCode(cfg, "ABS-TOVAKU-MEC-PL-0001 - Plano.pdf").title, "Plano");
  assert.equal(parseNameCode(cfg, "Plano general.pdf"), null);
  assert.equal(parseNameCode(cfg, "ABS-TOVAKU-MEC-PL-0001A.pdf"), null);
});

test("nombre válido en su carpeta no tiene avisos", () => {
  const r = checkFile(cfg, "ABS-TOVAKU-MEC-PL-0001 Planta.pdf", { projectCode: "TOVAKU", folderPath: "01 Ingeniería/MEC Mecánica" });
  assert.deepEqual(r.issues, []);
});

test("sin código, código inválido, otro proyecto, disciplina de otra carpeta", () => {
  assert.deepEqual(kinds(checkFile(cfg, "Planta.pdf", { projectCode: "TOVAKU" })), ["sin-codigo"]);
  assert.deepEqual(kinds(checkFile(cfg, "ABS-TOV-1 Planta.pdf", { projectCode: "TOVAKU" })), ["codigo-invalido"]);
  assert.deepEqual(kinds(checkFile(cfg, "ABS-TOVAKU-MEC-PL-01 Planta.pdf", { projectCode: "TOVAKU" })), ["codigo-invalido"]);
  assert.deepEqual(kinds(checkFile(cfg, "ABS-OTRO-MEC-PL-0001 Planta.pdf", { projectCode: "TOVAKU" })), ["proyecto"]);
  assert.deepEqual(kinds(checkFile(cfg, "ABS-TOVAKU-ELE-PL-0001 x.pdf", { projectCode: "TOVAKU", folderPath: "01 ingenieria/mec mecanica/sub" })), ["disciplina"]);
  assert.deepEqual(kinds(checkFile(cfg, "ABS-TOVAKU-XXX-ZZ-0001 x.pdf", { projectCode: "TOVAKU" })), ["disciplina-desconocida", "tipo-desconocido"]);
});

test("documentos externos no exigen código", () => {
  assert.deepEqual(checkFile(cfg, "NCh 432 Of2010.pdf", { projectCode: "TOVAKU", folderPath: "05 Documentos externos" }).issues, []);
});

test("código duplicado en otra carpeta del proyecto", () => {
  const others = [{ id: "a", name: "ABS-TOVAKU-MEC-PL-0001 Planta.pdf", parentPath: "01 Ingeniería" }, { id: "b", name: "x.pdf", code: "ABS-TOVAKU-MEC-PL-0002" }];
  const r = checkFile(cfg, "ABS-TOVAKU-MEC-PL-0001 Otra.pdf", { projectCode: "TOVAKU", others });
  assert.deepEqual(kinds(r), ["duplicado"]);
  assert.equal(r.issues[0].ref.id, "a");
  assert.deepEqual(kinds(checkFile(cfg, "ABS-TOVAKU-MEC-PL-0002 y.pdf", { projectCode: "TOVAKU", others })), ["duplicado"]);
  assert.deepEqual(checkFile(cfg, "ABS-TOVAKU-MEC-PL-0001 Planta.pdf", { projectCode: "TOVAKU", others, selfId: "a" }).issues, []);
});

test("señales de copia", () => {
  assert.deepEqual(copySignals(cfg, "Planta - copia.pdf"), ["copia"]);
  assert.deepEqual(copySignals(cfg, "Copy of Planta.pdf"), ["Copy of"]);
  assert.deepEqual(copySignals(cfg, "Planta (1).pdf"), ["(1)"]);
  assert.ok(copySignals(cfg, "ABS-TOVAKU-MEC-PL-0001 Planta final v2.pdf").length >= 2);
  assert.deepEqual(copySignals(cfg, "ABS-TOVAKU-MEC-PL-0001 Planta general.pdf"), []);
});

test("modo bloquear", () => {
  const c = { ...cfg, codigo: { ...cfg.codigo, modo: "bloquear" } };
  assert.equal(checkFile(c, "Planta.pdf", { projectCode: "TOVAKU" }).blocking, true);
  assert.equal(checkFile(c, "ABS-TOVAKU-MEC-PL-0001 Planta copia.pdf", { projectCode: "TOVAKU" }).blocking, false);
  assert.equal(checkFile(cfg, "Planta.pdf", { projectCode: "TOVAKU" }).blocking, false);
});

test("plantilla de carpetas, reglas y faltantes", () => {
  const paths = templatePaths(cfg).map((t) => t.path);
  assert.ok(paths.includes("01 Ingeniería/MEC Mecánica"));
  assert.ok(paths.indexOf("01 Ingeniería") < paths.indexOf("01 Ingeniería/MEC Mecánica"));
  assert.equal(folderRules(cfg, "00 Gestión del proyecto/Actas internas").acceso, "restringida");
  assert.equal(folderRules(cfg, "Otra carpeta").acceso, "normal");
  const miss = missingFolders(cfg, ["01 Ingenieria", "00 gestión del proyecto"]);
  assert.ok(!miss.includes("01 Ingeniería") && miss.includes("01 Ingeniería/MEC Mecánica") && miss.includes("99 Obsoletos"));
  assert.equal(accessFor(cfg, "00 Gestión del proyecto")["Ingeniero"], null);
  assert.equal(accessFor(cfg, "00 Gestión del proyecto")["Jefe de proyecto"], "Editar");
  assert.equal(accessFor(cfg, "99 Obsoletos")["Ingeniero"], "Leer");
  assert.equal(accessFor(cfg, "02 Calidad")["Visita"], "Leer");
});

test("siguiente correlativo y renombrar con código", () => {
  const files = [{ name: "ABS-TOVAKU-MEC-PL-0003 a.pdf" }, { name: "b.pdf", code: "ABS-TOVAKU-MEC-PL-0007" }, { name: "ABS-TOVAKU-ELE-PL-0009 c.pdf" }];
  assert.equal(nextNumber(cfg, files, { project: "tovaku", discipline: "MEC", docType: "PL" }), 8);
  assert.equal(nextNumber(cfg, [], { project: "TOVAKU", discipline: "MEC", docType: "PR" }), 1);
  assert.equal(withCode(cfg, "Planta general.PDF", "ABS-TOVAKU-MEC-PL-0001"), "ABS-TOVAKU-MEC-PL-0001 Planta general.pdf");
  assert.equal(withCode(cfg, "ABS-X-MEC-PL-0001 Planta.pdf", "ABS-TOVAKU-MEC-PL-0002"), "ABS-TOVAKU-MEC-PL-0002 Planta.pdf");
  assert.deepEqual(codeFields(parseNameCode(cfg, "ABS-TOVAKU-MEC-PL-0001 a.pdf")), { Codigo: "ABS-TOVAKU-MEC-PL-0001", Proyecto: "TOVAKU", Disciplina: "MEC", TipoDocumento: "PL" });
});

test("informe del proyecto", () => {
  const r = reviewReport(cfg, [
    { id: 1, name: "ABS-TOVAKU-MEC-PL-0001 a.pdf", parentPath: "01 Ingeniería/MEC Mecánica" },
    { id: 2, name: "ABS-TOVAKU-MEC-PL-0001 a.pdf", parentPath: "03 Construcción y montaje" },
    { id: 3, name: "Planta.pdf", parentPath: "" },
    { id: 4, name: "ABS-TOVAKU-MEC-PL-0002 a - copia.pdf", parentPath: "" },
    { id: 5, name: "carpeta", isFolder: true },
    { id: 6, name: "ABS-TOVAKU-MEC-PL-0003 ok.pdf", parentPath: "" },
  ], "TOVAKU");
  assert.equal(r.total, 5);
  assert.equal(r.sinCodigo.length, 1);
  assert.equal(r.copias.length, 1);
  assert.equal(r.duplicados.length, 1);
  assert.equal(r.duplicados[0].files.length, 2);
  assert.equal(r.ok, 1);
});
