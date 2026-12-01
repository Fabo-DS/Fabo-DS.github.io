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
// Formato antiguo ABS-PROYECTO-DISC-TIPO-0001 (sin "segmentos"), con las disciplinas antiguas en las carpetas.
const old = JSON.parse(JSON.stringify(win.ABSOLUTE_ISO).replace(/"disciplina":"(ME|EL|CI|IN)"/g, '"disciplina":"$1$1"')
  .replace(/"MEME"/g, '"MEC"').replace(/"ELEL"/g, '"ELE"').replace(/"CICI"/g, '"CIV"').replace(/"ININ"/g, '"INS"'));
delete old.codigo.segmentos;
const legacy = isoConfig({ ABSOLUTE_ISO: old });
const kinds = (r) => r.issues.map((i) => i.kind).sort();

test("formato antiguo: lee el código al inicio del nombre", () => {
  const p = parseNameCode(legacy, "abs-tovaku-mec-pl-0001 Plano general.pdf");
  assert.equal(p.code, "ABS-TOVAKU-MEC-PL-0001");
  assert.equal(p.title, "Plano general");
  assert.equal(parseNameCode(legacy, "ABS-TOVAKU-MEC-PL-0001.pdf").title, "");
  assert.equal(parseNameCode(legacy, "ABS-TOVAKU-MEC-PL-0001_Plano.pdf").title, "Plano");
  assert.equal(parseNameCode(legacy, "ABS-TOVAKU-MEC-PL-0001 - Plano.pdf").title, "Plano");
  assert.equal(parseNameCode(legacy, "Plano general.pdf"), null);
  assert.equal(parseNameCode(legacy, "ABS-TOVAKU-MEC-PL-0001A.pdf"), null);
});

test("nombre válido en su carpeta no tiene avisos", () => {
  const r = checkFile(legacy, "ABS-TOVAKU-MEC-PL-0001 Planta.pdf", { projectCode: "TOVAKU", folderPath: "01 Ingeniería/MEC Mecánica" });
  assert.deepEqual(r.issues, []);
});

test("sin código, código inválido, otro proyecto, disciplina de otra carpeta", () => {
  assert.deepEqual(kinds(checkFile(legacy, "Planta.pdf", { projectCode: "TOVAKU" })), ["sin-codigo"]);
  assert.deepEqual(kinds(checkFile(legacy, "ABS-TOV-1 Planta.pdf", { projectCode: "TOVAKU" })), ["codigo-invalido"]);
  assert.deepEqual(kinds(checkFile(legacy, "ABS-TOVAKU-MEC-PL-01 Planta.pdf", { projectCode: "TOVAKU" })), ["codigo-invalido"]);
  assert.deepEqual(kinds(checkFile(legacy, "ABS-OTRO-MEC-PL-0001 Planta.pdf", { projectCode: "TOVAKU" })), ["proyecto"]);
  assert.deepEqual(kinds(checkFile(legacy, "ABS-TOVAKU-ELE-PL-0001 x.pdf", { projectCode: "TOVAKU", folderPath: "01 ingenieria/mec mecanica/sub" })), ["disciplina"]);
  assert.deepEqual(kinds(checkFile(legacy, "ABS-TOVAKU-XXX-ZZ-0001 x.pdf", { projectCode: "TOVAKU" })), ["disciplina-desconocida", "tipo-desconocido"]);
});

test("documentos externos no exigen código", () => {
  assert.deepEqual(checkFile(legacy, "NCh 432 Of2010.pdf", { projectCode: "TOVAKU", folderPath: "05 Documentos externos" }).issues, []);
});

test("código duplicado en otra carpeta del proyecto", () => {
  const others = [{ id: "a", name: "ABS-TOVAKU-MEC-PL-0001 Planta.pdf", parentPath: "01 Ingeniería" }, { id: "b", name: "x.pdf", code: "ABS-TOVAKU-MEC-PL-0002" }];
  const r = checkFile(legacy, "ABS-TOVAKU-MEC-PL-0001 Otra.pdf", { projectCode: "TOVAKU", others });
  assert.deepEqual(kinds(r), ["duplicado"]);
  assert.equal(r.issues[0].ref.id, "a");
  assert.deepEqual(kinds(checkFile(legacy, "ABS-TOVAKU-MEC-PL-0002 y.pdf", { projectCode: "TOVAKU", others })), ["duplicado"]);
  assert.deepEqual(checkFile(legacy, "ABS-TOVAKU-MEC-PL-0001 Planta.pdf", { projectCode: "TOVAKU", others, selfId: "a" }).issues, []);
});

test("señales de copia", () => {
  assert.deepEqual(copySignals(legacy, "Planta - copia.pdf"), ["copia"]);
  assert.deepEqual(copySignals(legacy, "Copy of Planta.pdf"), ["Copy of"]);
  assert.deepEqual(copySignals(legacy, "Planta (1).pdf"), ["(1)"]);
  assert.ok(copySignals(legacy, "ABS-TOVAKU-MEC-PL-0001 Planta final v2.pdf").length >= 2);
  assert.deepEqual(copySignals(legacy, "ABS-TOVAKU-MEC-PL-0001 Planta general.pdf"), []);
});

test("modo bloquear", () => {
  const c = { ...legacy, codigo: { ...legacy.codigo, modo: "bloquear" } };
  assert.equal(checkFile(c, "Planta.pdf", { projectCode: "TOVAKU" }).blocking, true);
  assert.equal(checkFile(c, "ABS-TOVAKU-MEC-PL-0001 Planta copia.pdf", { projectCode: "TOVAKU" }).blocking, false);
  assert.equal(checkFile(legacy, "Planta.pdf", { projectCode: "TOVAKU" }).blocking, false);
});

test("plantilla de carpetas, reglas y faltantes", () => {
  const paths = templatePaths(cfg).map((t) => t.path);
  assert.ok(paths.includes("01 Ingeniería/MEC Mecánica"));
  assert.ok(paths.indexOf("01 Ingeniería") < paths.indexOf("01 Ingeniería/MEC Mecánica"));
  assert.equal(folderRules(legacy, "00 Gestión del proyecto/Actas internas").acceso, "restringida");
  assert.equal(folderRules(legacy, "Otra carpeta").acceso, "normal");
  const miss = missingFolders(legacy, ["01 Ingenieria", "00 gestión del proyecto"]);
  assert.ok(!miss.includes("01 Ingeniería") && miss.includes("01 Ingeniería/MEC Mecánica") && miss.includes("99 Obsoletos"));
  assert.equal(accessFor(legacy, "00 Gestión del proyecto")["Ingeniero"], null);
  assert.equal(accessFor(legacy, "00 Gestión del proyecto")["Jefe de proyecto"], "Editar");
  assert.equal(accessFor(legacy, "99 Obsoletos")["Ingeniero"], "Leer");
  assert.equal(accessFor(legacy, "02 Calidad")["Visita"], "Leer");
});

test("siguiente correlativo y renombrar con código", () => {
  const files = [{ name: "ABS-TOVAKU-MEC-PL-0003 a.pdf" }, { name: "b.pdf", code: "ABS-TOVAKU-MEC-PL-0007" }, { name: "ABS-TOVAKU-ELE-PL-0009 c.pdf" }];
  assert.equal(nextNumber(legacy, files, { project: "tovaku", discipline: "MEC", docType: "PL" }), 8);
  assert.equal(nextNumber(legacy, [], { project: "TOVAKU", discipline: "MEC", docType: "PR" }), 1);
  assert.equal(withCode(legacy, "Planta general.PDF", "ABS-TOVAKU-MEC-PL-0001"), "ABS-TOVAKU-MEC-PL-0001 Planta general.pdf");
  assert.equal(withCode(legacy, "ABS-X-MEC-PL-0001 Planta.pdf", "ABS-TOVAKU-MEC-PL-0002"), "ABS-TOVAKU-MEC-PL-0002 Planta.pdf");
  assert.deepEqual(codeFields(parseNameCode(legacy, "ABS-TOVAKU-MEC-PL-0001 a.pdf")), { Codigo: "ABS-TOVAKU-MEC-PL-0001", Proyecto: "TOVAKU", Disciplina: "MEC", TipoDocumento: "PL" });
});

test("informe del proyecto", () => {
  const r = reviewReport(legacy, [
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

// ---------- formato de la guía Tovaku (segmentos de /config/iso.js) ----------
import { buildCode, codePrefix, checkValues, projectSegmentValue, formatHint } from "../iso.js";

test("guía Tovaku: arma, lee y valida el código", () => {
  const v = { proyecto: "TO", fase: "fs", servicio: "pc027971", wbs: "7000", disciplina: "AP", tipo: "INF" };
  assert.equal(codePrefix(cfg, v), "TO-FS-PC027971-7000-AP-INF");
  assert.equal(buildCode(cfg, v, 1), "TO-FS-PC027971-7000-AP-INF-0001");
  assert.equal(buildCode(cfg, { ...v, wbs: "" }, 1), null);
  assert.equal(formatHint(cfg), "PROYECTO-FASE-XXXXXXXX-WBS-DISCIPLINA-TIPO-0000");
  const p = parseNameCode(cfg, "TO-FS-PC027971-7000-AP-INF-0001.pdf");
  assert.equal(p.code, "TO-FS-PC027971-7000-AP-INF-0001");
  assert.deepEqual(p.values, { proyecto: "TO", fase: "FS", servicio: "PC027971", wbs: "7000", disciplina: "AP", tipo: "INF", correlativo: "0001" });
  assert.equal(p.number, 1);
  assert.deepEqual(checkFile(cfg, "TO-FS-PC027971-7000-AP-INF-0001.pdf", { projectCode: "TOVAKU" }).issues, []);
  assert.deepEqual(codeFields(p, cfg), { Codigo: p.code, Cliente: "TO", Fase: "FS", Servicio: "PC027971", WBS: "7000", Disciplina: "AP", TipoDocumento: "INF" });
});

test("guía Tovaku: avisos", () => {
  assert.deepEqual(kinds(checkFile(cfg, "Informe.pdf", { projectCode: "TOVAKU" })), ["sin-codigo"]);
  assert.deepEqual(kinds(checkFile(cfg, "TO-FS-12.pdf", { projectCode: "TOVAKU" })), ["codigo-invalido"]);
  assert.deepEqual(kinds(checkFile(cfg, "OX-FS-PC027971-7000-AP-INF-0001.pdf", { projectCode: "TOVAKU" })), ["proyecto"]);
  assert.deepEqual(kinds(checkFile(cfg, "TO-ZZ-PC027971-7777-AP-XXX-0001.pdf", { projectCode: "TOVAKU" })), ["valor-desconocido", "valor-desconocido"]);
  // Tipo de documento libre: se acepta un código fuera de la lista (ej. EEC) si son 2 a 8 letras o números.
  assert.deepEqual(checkFile(cfg, "TO-FS-PC027971-7000-AP-EEC-0001.pdf", { projectCode: "TOVAKU" }).issues, []);
  assert.deepEqual(kinds(checkFile(cfg, "TO-FS-PC027971-7000-AP-ABCDEFGHI-0001.pdf", { projectCode: "TOVAKU" })), ["codigo-invalido"]);
  assert.deepEqual(kinds(checkFile(cfg, "TO-FS-PC027971-7000-EL-INF-0001.pdf", { projectCode: "TOVAKU", folderPath: "01 Ingeniería/MEC Mecánica" })), ["disciplina"]);
  assert.deepEqual(checkFile(cfg, "TO-FS-PC027971-7000-ME-PLA-0001.pdf", { projectCode: "TOVAKU", folderPath: "01 Ingeniería/MEC Mecánica" }).issues, []);
});

test("guía Tovaku: casillas de la pantalla de carga", () => {
  assert.equal(projectSegmentValue(cfg, "tovaku"), "TO");
  assert.equal(projectSegmentValue(cfg, "OTRO"), null);
  const e = checkValues(cfg, { proyecto: "TO", fase: "", servicio: "PC-02", wbs: "7000", disciplina: "AP", tipo: "INF", correlativo: "12345" });
  assert.deepEqual(Object.keys(e).sort(), ["correlativo", "fase", "servicio"]);
  assert.deepEqual(checkValues(cfg, { proyecto: "TO", fase: "FS", servicio: "PC027971", wbs: "7000", disciplina: "AP", tipo: "INF", correlativo: "1" }), {});
  assert.deepEqual(checkValues(cfg, { proyecto: "TO", fase: "FS", servicio: "PC027971", wbs: "7000", disciplina: "AP", tipo: "EEC", correlativo: "1" }), {});
  assert.deepEqual(Object.keys(checkValues(cfg, { proyecto: "TO", fase: "FS", servicio: "PC027971", wbs: "7000", disciplina: "AP", tipo: "E-1", correlativo: "1" })), ["tipo"]);
  const v = { proyecto: "TO", fase: "FS", servicio: "PC027971", wbs: "7000", disciplina: "AP", tipo: "INF" };
  const files = [{ name: "TO-FS-PC027971-7000-AP-INF-0004.pdf" }, { name: "x.pdf", code: "TO-FS-PC027971-7000-AP-INF-0002" }];
  assert.equal(nextNumber(cfg, files, v), 5);
  assert.equal(nextNumber(cfg, files, v, ["TO-FS-PC027971-7000-AP-INF-0009"]), 10);
  assert.equal(nextNumber(cfg, files, { ...v, tipo: "" }), null);
  // Listas cargadas del Excel
  const seg = (k) => cfg.codigo.segmentos.find((s) => s.clave === k);
  assert.equal(seg("wbs").opciones.length, 60);
  assert.ok(seg("tipo").opciones.some((o) => o.codigo === "PLA"));
  assert.equal(new Set(seg("tipo").opciones.map((o) => o.codigo)).size, seg("tipo").opciones.length);
});
