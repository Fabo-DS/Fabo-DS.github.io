// Pruebas de la lógica del flujo. Ejecutar: node --test control-documental/tests/workflow.test.mjs
import test from "node:test";
import assert from "node:assert/strict";
import { CONFIG } from "../config.js";
import { STATUS, buildCode, parseCode, validateCode, nextNumber, nextRevision,
  reviewProgress, availableActions, transition } from "../workflow.js";

const C = CONFIG.coding;
C.projects = [{ code: "PRY01", name: "P1", folder: "Proyectos/PRY01" }]; // lista fija para las pruebas
const ana = { name: "Ana", email: "ana@x.com" }, rev1 = { name: "R1", email: "r1@x.com" },
  rev2 = { name: "R2", email: "r2@x.com" }, apr = { name: "Ap", email: "ap@x.com" };

test("codificación", () => {
  const parts = { project: "PRY01", discipline: "MEC", docType: "PL" };
  assert.equal(buildCode(C, parts, 7), "ABS-PRY01-MEC-PL-0007");
  assert.deepEqual(parseCode(C, "abs-pry01-mec-pl-0012"), { ...parts, number: 12 });
  assert.equal(parseCode(C, "ABS-PRY01-MEC-PL-12"), null);
  assert.deepEqual(validateCode(C, "ABS-PRY01-MEC-PL-0001"), []);
  assert.match(validateCode(C, "ABS-XX-MEC-PL-0001")[0], /Proyecto desconocido/);
  const docs = [{ code: "ABS-PRY01-MEC-PL-0003" }, { code: "ABS-PRY01-MEC-PL-0001" }, { code: "ABS-PRY01-ELE-PL-0009" }];
  assert.equal(nextNumber(C, docs, parts), 4);
  assert.equal(nextNumber(C, docs, { ...parts, docType: "IN" }), 1);
});

test("revisiones", () => {
  assert.equal(nextRevision(""), "0");
  assert.equal(nextRevision("0"), "1");
  assert.equal(nextRevision("9"), "10");
  assert.equal(nextRevision("B"), "0"); // numérica tras letras
  assert.equal(nextRevision("", "letras"), "A");
  assert.equal(nextRevision("C", "letras"), "D");
  assert.equal(nextRevision("Z", "letras"), "AA");
});

test("flujo completo: borrador → revisores → aprobador → aprobado", () => {
  let doc = { id: "1", status: STATUS.DRAFT, revision: "", reviewers: "r1@x.com; R2@x.com", approver: "ap@x.com" };
  const hist = [];
  const step = (action, user, extra = {}) => {
    const { fields, entry } = transition(doc, hist, action, { user, ...extra, now: new Date(Date.now() + hist.length * 1000) });
    doc = { ...doc, ...fields }; hist.push(entry);
  };
  assert.deepEqual(availableActions(doc, hist, ana.email), ["submit"]);
  step("submit", ana, { reason: "Emisión inicial" });
  assert.equal(doc.status, STATUS.REVIEW);
  assert.equal(doc.reason, "Emisión inicial");
  assert.equal(reviewProgress(doc, hist).phase, "revisores");
  assert.deepEqual(availableActions(doc, hist, apr.email), []); // aún no le toca
  assert.deepEqual(availableActions(doc, hist, rev1.email), ["review_ok", "review_reject"]);
  step("review_ok", rev1);
  assert.deepEqual(availableActions(doc, hist, rev1.email), []); // ya aceptó
  step("review_ok", rev2);
  assert.equal(reviewProgress(doc, hist).phase, "aprobador");
  assert.deepEqual(availableActions(doc, hist, apr.email), ["approve", "approve_reject"]);
  step("approve", apr);
  assert.equal(doc.status, STATUS.APPROVED);
  assert.equal(doc.revision, "0");
  assert.ok(doc.approvedOn);
  // nueva revisión y segunda aprobación
  step("new_revision", ana, { reason: "Cambio de cotas" });
  assert.equal(doc.status, STATUS.DRAFT);
  step("submit", ana);
  assert.equal(reviewProgress(doc, hist).accepted.length, 0, "cada ronda reinicia las aceptaciones");
  step("review_ok", rev1); step("review_ok", rev2); step("approve", apr);
  assert.equal(doc.revision, "1");
});

test("rechazos exigen comentario y vuelven a borrador", () => {
  const doc = { id: "1", status: STATUS.REVIEW, reviewers: "r1@x.com", approver: "ap@x.com" };
  const hist = [{ action: "submit", at: "2026-01-01T00:00:00Z", by: ana }];
  assert.throws(() => transition(doc, hist, "review_reject", { user: rev1 }), /comentario/);
  const r = transition(doc, hist, "review_reject", { user: rev1, comment: "Falta tabla" });
  assert.equal(r.fields.status, STATUS.DRAFT);
  assert.equal(r.entry.comment, "Falta tabla");
  assert.throws(() => transition(doc, hist, "approve", { user: apr }), /aprobador/);
  assert.throws(() => transition(doc, hist, "review_ok", { user: ana }), /pendiente/);
});

test("validaciones al enviar y modo Power Automate", () => {
  const d = { id: "1", status: STATUS.DRAFT, reviewers: "", approver: "" };
  assert.throws(() => transition(d, [], "submit", { user: ana }), /revisor/);
  assert.throws(() => transition({ ...d, reviewers: "r1@x.com" }, [], "submit", { user: ana }), /aprobador/);
  const inRev = { id: "1", status: STATUS.REVIEW, reviewers: "r1@x.com", approver: "ap@x.com" };
  const h = [{ action: "submit", at: "2026-01-01T00:00:00Z", by: ana }];
  assert.deepEqual(availableActions(inRev, h, rev1.email, { approvalMode: "powerAutomate" }), []);
  assert.deepEqual(availableActions({ ...inRev, status: STATUS.APPROVED }, h, ana.email), ["new_revision", "obsolete"]);
});
