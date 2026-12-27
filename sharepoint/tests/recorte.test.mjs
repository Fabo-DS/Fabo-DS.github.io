import test from "node:test";
import assert from "node:assert/strict";
import { snipName, photoName } from "../agregar.js";
import { rectDe, moverRect, estirarRect } from "../recorte.js";

const d = new Date(2026, 11, 6, 9, 5, 3);
test("nombre: fecha, hora, iniciales de la persona y del proyecto", () => {
  assert.equal(snipName(d, "FD", "TO"), "RECORTE_2026-12-06_09-05-03_FD_TO.png");
  assert.equal(snipName(d, "FD", "ñu/ 1"), "RECORTE_2026-12-06_09-05-03_FD_NU1.png");
  assert.equal(snipName(d, "FD"), "RECORTE_2026-12-06_09-05-03_FD.png");
  assert.equal(photoName(d, "FD"), "FOTO_2026-12-06_09-05-03_FD.jpg");
});
test("la zona se marca en cualquier sentido y no sale de la imagen", () => {
  assert.deepEqual(rectDe({ x: 50, y: 40 }, { x: 10, y: -20 }, 100, 80), { x: 10, y: 0, w: 40, h: 40 });
  assert.deepEqual(moverRect({ x: 10, y: 10, w: 40, h: 40 }, 500, -500, 100, 80), { x: 60, y: 0, w: 40, h: 40 });
  assert.deepEqual(estirarRect({ x: 10, y: 10, w: 40, h: 40 }, "nw", { x: 20, y: 5 }, 100, 80), { x: 20, y: 5, w: 30, h: 45 });
});
