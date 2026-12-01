import { test } from "node:test";
import assert from "node:assert/strict";
import { ACCIONES, desdePeriodo, resumirActividad, totales, MockActivity } from "../actividad.js";

const ahora = new Date("2026-12-01T12:00:00Z");
const dias = (n) => new Date(ahora.getTime() - n * 86400000).toISOString();
const ev = [
  { usuario: "Ana@x.cl", accion: ACCIONES.SUBIR, proyecto: "PRY01", elementoId: "a", fecha: dias(1) },
  { usuario: "ana@x.cl", accion: ACCIONES.VER, proyecto: "PRY01", elementoId: "a", fecha: dias(2) },
  { usuario: "ana@x.cl", accion: ACCIONES.MODIFICAR, proyecto: "PRY02", elementoId: "b", fecha: dias(20) },
  { usuario: "jefe@x.cl", accion: ACCIONES.VER, proyecto: "PRY01", elementoId: "c", fecha: dias(40) },
  { usuario: "jefe@x.cl", accion: "Otra", fecha: dias(1) },
];

test("desdePeriodo: semana y mes", () => {
  assert.equal(desdePeriodo("semana", ahora).toISOString(), dias(7));
  assert.equal(desdePeriodo("mes", ahora).toISOString(), dias(30));
});

test("resumirActividad suma por usuario (correo sin mayúsculas) dentro del periodo", () => {
  const sem = resumirActividad(ev, { desde: desdePeriodo("semana", ahora) });
  assert.deepEqual({ ...sem.get("ana@x.cl") }, { subidos: 1, modificados: 0, vistos: 1, documentos: 1, ultima: dias(1) });
  assert.equal(sem.has("jefe@x.cl"), false);
  const mes = resumirActividad(ev, { desde: desdePeriodo("mes", ahora) });
  assert.equal(mes.get("ana@x.cl").modificados, 1);
  assert.equal(mes.get("ana@x.cl").documentos, 2);
});

test("resumirActividad filtra por proyecto y totales cuenta activos", () => {
  const r = resumirActividad(ev, { proyecto: "pry01" });
  assert.equal(r.get("ana@x.cl").modificados, 0);
  assert.equal(r.get("jefe@x.cl").vistos, 1);
  assert.deepEqual(totales(r), { subidos: 1, modificados: 0, vistos: 2, activos: 2 });
});

test("MockActivity genera eventos de 30 días y registra nuevos", async () => {
  const m = new MockActivity([{ correo: "a@x.cl", rol: "Ingeniero", proyectos: ["PRY01"] }], ahora);
  assert.ok((await m.eventos()).length > 0);
  await m.registrar({ usuario: "b@x.cl", accion: ACCIONES.VER });
  assert.equal(resumirActividad(await m.eventos()).get("b@x.cl").vistos, 1);
});
