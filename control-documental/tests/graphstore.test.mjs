// Pruebas de GraphStore con un fetch simulado. Ejecutar: node --test control-documental/tests/
import test from "node:test";
import assert from "node:assert/strict";
import { CONFIG } from "../config.js";
import { GraphStore } from "../store.js";

function fakeGraph(routes, calls) {
  globalThis.fetch = async (url, opts = {}) => {
    calls.push({ url: decodeURIComponent(url), method: opts.method || "GET" });
    const hit = routes.find(([re]) => re.test(decodeURIComponent(url)));
    const body = hit ? hit[1] : { error: { message: "no route " + url } };
    return { ok: !!hit, status: hit ? 200 : 404, headers: { get: () => "application/json" }, json: async () => body };
  };
}
const auth = { getToken: async () => "t" };
const item = (id, folder, code = "") => ({ id: "li" + id, fields: { Codigo: code, Estado: "Borrador" },
  driveItem: { id: "di" + id, name: id + ".pdf", file: {}, parentReference: { path: `/drives/D1/root:/${encodeURI(folder)}` } } });

test("conecta a Tovaku aunque Graph llame 'Documentos' a 'Documentos compartidos' y filtra por carpeta", async () => {
  CONFIG.sitePath = "/sites/Tovaku"; CONFIG.libraryName = "Documentos compartidos";
  CONFIG.coding.projects = [{ code: "PROYECTO", name: "1.- PROYECTO", folder: "1.- PROYECTO", site: "/sites/Tovaku", library: "Documentos compartidos" }];
  const calls = [];
  fakeGraph([
    [/\/sites\/abscontrolcl\.sharepoint\.com:\/sites\/Tovaku:\?/, { id: "S1", displayName: "Tovaku" }],
    [/\/sites\/S1\/lists\?/, { value: [
      { id: "L1", name: "Shared Documents", displayName: "Documentos", webUrl: "https://abscontrolcl.sharepoint.com/sites/Tovaku/Documentos compartidos", list: { template: "documentLibrary" } },
      { id: "H1", name: "HistorialDocumental", displayName: "HistorialDocumental", list: { template: "genericList" } },
    ] }],
    [/\/lists\/L1\/drive\?/, { id: "D1", name: "Documentos" }],
    [/\/lists\/L1\/items\?/, { value: [item(1, "1.- PROYECTO/Planos"), item(2, "Otra carpeta"), item(3, "Otra carpeta", "ABS-X"), { id: "f", fields: {}, driveItem: { id: "x", folder: {} } }] }],
  ], calls);
  const s = new GraphStore(auth);
  const info = await s.connect();
  assert.equal(info.siteName, "Tovaku");
  assert.equal(info.driveId, "D1");
  assert.ok(info.historyAvailable);
  const docs = await s.listDocuments();
  assert.deepEqual(docs.map((d) => d.id), ["di1", "di3"]);
  assert.equal(docs[0].folder, "1.- PROYECTO/Planos");
  assert.equal(docs[0].driveId, "D1");

  // Alta: se sube dentro de la carpeta del proyecto
  calls.length = 0;
  fakeGraph([
    [/\/root:\/1\.- PROYECTO\/nuevo\.pdf:\/content/, { id: "di9" }],
    [/\/items\/di9\/listItem\/fields/, {}],
    [/\/items\/di9\/listItem\?/, item(9, "1.- PROYECTO", "ABS-PROYECTO-MEC-PL-0001")],
  ], calls);
  const d = await s.createDocument({ file: { name: "nuevo.pdf", type: "application/pdf" }, fields: { project: "PROYECTO", code: "ABS-PROYECTO-MEC-PL-0001" } });
  assert.equal(d.code, "ABS-PROYECTO-MEC-PL-0001");
  assert.match(calls[0].url, /\/drives\/D1\/root:\/1\.- PROYECTO\/nuevo\.pdf:\/content/);
});
