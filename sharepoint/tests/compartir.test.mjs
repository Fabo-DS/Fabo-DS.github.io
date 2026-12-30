import { test } from "node:test";
import assert from "node:assert/strict";
import { validarCorreos, fechaVence, revisarPermisos, motivoBloqueo, compartidosConfig, textoCorreo, Compartidos, ESTADO, MAX_DIAS } from "../compartir.js";
import { permissions, ROLES } from "../roles.js";
import { isoConfig } from "../iso.js";
import { planPermisos } from "../sitio-admin.js";

const vence = fechaVence(21);
const bueno = (x = {}) => ({ id: "p1", roles: ["read"], expirationDateTime: vence, link: { scope: "users", type: "view", webUrl: "https://x.sharepoint.com/:b:/s/abc" }, ...x });

test("plazo: nunca más de 3 semanas", () => {
  assert.equal(MAX_DIAS, 21);
  assert.equal(fechaVence(21, new Date("2026-12-30T10:00:00.123Z")), "2027-01-20T10:00:00Z");
  for (const d of [0, 22, -1, 1.5, "x", null, undefined]) assert.throws(() => fechaVence(d));
  assert.deepEqual(compartidosConfig({ ABSOLUTE_COMPARTIDOS: { dias: [7, 21, 60], diasPorDefecto: 60 } }).dias, [7, 21]);
});

test("correos: separa, normaliza y rechaza lo que no es un correo", () => {
  assert.deepEqual(validarCorreos(" Ana@X.cl; b@y.com\nana@x.cl"), ["ana@x.cl", "b@y.com"]);
  for (const c of ["", "ana", "ana@x", "a@x.cl?bcc=z@z.cl", "<a@x.cl>"]) assert.throws(() => validarCorreos(c));
  assert.throws(() => validarCorreos(Array.from({ length: 11 }, (_, i) => `a${i}@x.cl`).join(";")));
});

test("revisarPermisos: sólo acepta personas específicas, sólo ver y con vencimiento", () => {
  const o = { vence, correos: ["c@x.cl"] };
  const grupo = { id: "g", roles: ["owner"], grantedToV2: { siteGroup: { displayName: "Propietarios" } } };
  assert.equal(revisarPermisos([grupo, bueno()], o), "");
  const mal = {
    anonimo: [bueno(), bueno({ link: { scope: "anonymous", type: "view" } })],
    organizacion: [bueno({ link: { scope: "organization", type: "view" } })],
    edita: [bueno({ link: { scope: "users", type: "edit" }, roles: ["write"] })],
    rolEscribe: [bueno({ roles: ["read", "write"] })],
    sinRol: [bueno({ roles: [] })],
    sinVence: [bueno({ expirationDateTime: undefined })],
    noVence: [bueno({ expirationDateTime: "0001-01-01T00:00:00Z" })],
    largo: [bueno({ expirationDateTime: new Date(Date.now() + 30 * 86400000).toISOString() })],
    dos: [bueno(), bueno({ id: "p2" })],
    ninguno: [grupo],
    directo: [bueno(), { id: "d", roles: ["read"], grantedToV2: { siteUser: { email: "C@x.cl" } } }],
  };
  for (const [k, v] of Object.entries(mal)) assert.notEqual(revisarPermisos(v, o), "", k);
});

test("no se comparten carpetas, carpetas restringidas ni documentos obsoletos", () => {
  const cfg = isoConfig({ ABSOLUTE_ISO: { plantillas: [{ codigo: "A", nombre: "A", estructura: [{ nombre: "00 Gestión", acceso: "restringida", subcarpetas: [{ nombre: "Contrato" }] }, { nombre: "01 Ing" }] }] } });
  const doc = { name: "a.pdf", status: "Aprobado" };
  assert.equal(motivoBloqueo(doc, "01 Ing", cfg), "");
  assert.ok(motivoBloqueo(doc, "00 Gestión/Contrato", cfg));
  assert.ok(motivoBloqueo({ ...doc, status: "Obsoleto" }, "01 Ing", cfg));
  assert.ok(motivoBloqueo({ ...doc, isFolder: true }, "01 Ing", cfg));
});

test("sólo comparten el jefe del proyecto y el administrador", () => {
  const p = { codigo: "P1" };
  const puede = (role, projects = ["P1"]) => permissions({ role, projects }, p).shareClient;
  assert.equal(puede(ROLES.JEFE), true);
  assert.equal(puede(ROLES.ADMIN, []), true);
  assert.equal(puede(ROLES.JEFE, ["P2"]), false);
  assert.equal(puede(ROLES.INGENIERO), false);
  assert.equal(puede(ROLES.VISITA), false);
  const plan = planPermisos({ usuarios: "U", administradores: "A", jefes: "J" }).compartidos.asignaciones;
  assert.deepEqual(plan, { U: "Leer", J: "Colaborar sin eliminar", A: "Editar" });
});

test("textoCorreo lleva el enlace y la fecha", () => {
  const t = textoCorreo({ nombre: "a.pdf", vence, enlace: "https://e" }, () => "20 de enero");
  assert.match(t.cuerpo, /https:\/\/e/); assert.match(t.cuerpo, /20 de enero/);
});

// SharePoint simulado: guarda archivos, permisos y filas, y anota cada escritura.
function falso(opts = {}) {
  const f = { archivos: { "D/orig": "2026-12-01T00:00:00Z" }, permisos: {}, filas: [], log: [], contenido: null };
  const err = (status) => Object.assign(new Error("HTTP " + status), { status });
  f.lib = {
    async createFolderIn(d, p, n) { f.log.push(`carpeta ${d}`); f.carpeta = n; return { id: "carp" }; },
    async uploadTo(d, p, file) { f.log.push(`subir ${d}/${p}`); f.contenido = await file.text(); f.archivos["C/copia"] = "2026-12-02T00:00:00Z"; return { id: "copia" }; },
    async replaceIn(d, id, blob) { f.log.push(`reemplazar ${d}/${id}`); f.contenido = await blob.text(); f.archivos[`${d}/${id}`] = "2026-12-20T00:00:00Z"; },
    async blobFresco() { return new Blob([opts.texto || "v1"]); },
    async fresco(url) {
      if (/^\/sites\/[^/]+:/.test(url)) return { id: "S" };
      if (url.startsWith("/sites/S/drive")) return { id: "C" };
      const m = url.match(/^\/drives\/([^/]+)\/items\/([^/?]+)(\/permissions)?/), k = `${m[1]}/${m[2]}`;
      if (m[3]) return { value: f.permisos[k] || [] };
      if (!f.archivos[k]) throw err(404);
      return { id: m[2], name: "plano.pdf", lastModifiedDateTime: f.archivos[k] };
    },
    async api(url, o = {}) {
      const met = o.method || "GET", b = o.body && JSON.parse(o.body);
      if (met !== "GET") f.log.push(`${met} ${url}`);
      if (url.endsWith("/createLink")) {
        f.pedido = b;
        const p = bueno({ expirationDateTime: b.expirationDateTime, ...(opts.enlace || {}) });
        f.permisos["C/copia"] = [p];
        return p;
      }
      if (url.endsWith("/grant")) { f.invitados = b; if (opts.falla) throw err(400); if (opts.trasInvitar) f.permisos["C/copia"].push(opts.trasInvitar); return {}; }
      if (met === "DELETE") return null;
      if (/\/items\/\d+\/fields$/.test(url)) { Object.assign(f.filas[0], b); return {}; }
      if (url.includes("/lists/L/items") && met === "POST") { f.filas.push(b.fields); return { id: "1" }; }
      if (url.includes("/lists/")) return { id: "L" };
      return { id: "ADM" };
    },
  };
  f.sh = new Compartidos(f.lib, { purgar: async () => { f.log.push("purgar"); } });
  return f;
}
const doc = { driveId: "D", itemId: "orig", nombre: "plano.pdf", proyecto: "P1" }, jefe = { email: "j@a.cl", name: "Jefe" };
const borrados = (f) => f.log.filter((l) => l.startsWith("DELETE"));

test("compartir: copia aparte, enlace de personas específicas, y registro sin el enlace", async () => {
  const f = falso(), r = await f.sh.compartir(doc, "c@x.cl", 21, jefe);
  assert.equal(r.enlace, "https://x.sharepoint.com/:b:/s/abc");
  assert.deepEqual([f.pedido.type, f.pedido.scope], ["view", "users"]);
  assert.ok(Date.parse(f.pedido.expirationDateTime) <= Date.now() + 21 * 86400000);
  assert.deepEqual(f.invitados, { recipients: [{ email: "c@x.cl" }], roles: ["read"] });
  assert.equal(f.filas[0].Estado, ESTADO.ACTIVO);
  assert.ok(!JSON.stringify(f.filas).includes("https://"), "el enlace no se guarda");
  assert.ok(!f.log.some((l) => l.includes("/drives/D/")), "nunca escribe en el sitio del proyecto");
});

test("compartir: si SharePoint no aplica lo pedido, borra la copia y no invita a nadie", async () => {
  for (const enlace of [{ expirationDateTime: undefined }, { roles: ["write"] }, { link: { scope: "anonymous", type: "view", webUrl: "https://x" } }]) {
    const f = falso({ enlace });
    await assert.rejects(f.sh.compartir(doc, "c@x.cl", 7, jefe), /No se compartió nada/);
    assert.equal(f.invitados, undefined);
    assert.ok(borrados(f).includes("DELETE /drives/C/items/carp"));
    assert.equal(f.filas[0].Estado, ESTADO.FALLIDO);
  }
});

test("compartir: si falla la invitación o aparece un permiso de más, se deshace", async () => {
  for (const o of [{ falla: true }, { trasInvitar: { id: "d", roles: ["read"], grantedToV2: { user: { email: "c@x.cl" } } } }]) {
    const f = falso(o);
    await assert.rejects(f.sh.compartir(doc, "c@x.cl", 7, jefe));
    assert.ok(borrados(f).includes("DELETE /drives/C/items/carp"));
    assert.equal(f.filas[0].Estado, ESTADO.FALLIDO);
  }
});

test("retirar: borra enlace y copia; nunca un archivo fuera del sitio de copias", async () => {
  const f = falso(), { fila } = await f.sh.compartir(doc, "c@x.cl", 7, jefe);
  await f.sh.retirar(fila, jefe);
  assert.deepEqual(borrados(f), ["DELETE /drives/C/items/copia/permissions/p1", "DELETE /drives/C/items/carp"]);
  assert.equal(f.filas[0].Estado, ESTADO.RETIRADO);
  const n = f.log.length;
  await assert.rejects(f.sh.retirar({ ...fila, copiaDrive: "D", copiaCarpeta: "orig" }, jefe), /no se borró nada/);
  assert.equal(f.log.length, n);
});

test("actualizar: lleva la última versión a la copia sólo si el original cambió", async () => {
  const o = {}, f = falso(o), { fila } = await f.sh.compartir(doc, "c@x.cl", 7, jefe);
  assert.equal(await f.sh.actualizar(fila), false);
  f.archivos["D/orig"] = "2026-12-10T00:00:00Z"; o.texto = "v2";
  assert.equal(await f.sh.actualizar(fila), true);
  assert.equal(f.contenido, "v2");
  assert.equal(f.log.at(-1), "purgar");
  assert.equal(await f.sh.actualizar({ ...fila, vence: "2020-01-01T00:00:00Z" }), false);
});

test("vencidos: se borra la copia y queda anotado", async () => {
  const f = falso(), { fila } = await f.sh.compartir(doc, "c@x.cl", 7, jefe);
  assert.equal(await f.sh.limpiarVencidos([fila], jefe), 0);
  assert.equal(await f.sh.limpiarVencidos([{ ...fila, vence: "2020-01-01T00:00:00Z" }], jefe), 1);
  assert.equal(f.filas[0].Estado, ESTADO.VENCIDO);
});

test("la configuración no puede apuntar a Tovaku ni a Administración", async () => {
  for (const sitio of ["/sites/Tovaku", "/sites/administracion"]) {
    const sh = new Compartidos(falso().lib, { cfg: { ...compartidosConfig(), sitio } });
    await assert.rejects(sh.compartir(doc, "c@x.cl", 7, jefe), /no puede ser Tovaku/);
  }
});
