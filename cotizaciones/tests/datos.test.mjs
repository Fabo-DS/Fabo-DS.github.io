import { test } from "node:test";
import assert from "node:assert/strict";
import {
  ESTADOS, calcular, fmtMonto, siguienteNumero, validar, alertas, resumen, nuevaDesdePlantilla, plantillaVacia,
  plazoHitos, permisosCot, puedeEditar, puedeVer, clientesVisibles, unirClientes, validarCliente, porCategoria, sumarDias, vencimiento, textoSeccion,
} from "../datos.js";
import { datosDemo } from "../demo.js";

const hoy = "2026-12-01";

test("calcular: opcionales fuera del total hasta incluirlos, descuento e IVA", () => {
  const c = { moneda: "UF", ivaPct: 19, descuentoPct: 10, items: [
    { cantidad: 2, precio: 100 }, { cantidad: 1, precio: 50, opcional: true, incluido: false }, { cantidad: 1, precio: 30.555, opcional: true, incluido: true }] };
  const t = calcular(c);
  assert.equal(t.subtotal, 230.56); assert.equal(t.opcionales, 50); assert.equal(t.descuento, 23.06);
  assert.equal(t.neto, 207.5); assert.equal(t.iva, 39.43); assert.equal(t.total, 246.93);
  assert.equal(calcular({ ...c, moneda: "CLP", items: [{ cantidad: 3, precio: 333.4 }], descuentoPct: 0 }).subtotal, 1000);
});

test("fmtMonto según la moneda", () => {
  assert.equal(fmtMonto(1234.5, "UF"), "1.234,50 UF");
  assert.equal(fmtMonto(1120000, "CLP"), "$ 1.120.000");
  assert.equal(fmtMonto(10, "USD"), "US$ 10,00");
});

test("siguienteNumero: mayor + 1, nunca bajo el inicial", () => {
  assert.equal(siguienteNumero([], 6927), "6927");
  assert.equal(siguienteNumero([{ numero: "6930" }, { numero: "6928" }], 6927), "6931");
  assert.equal(siguienteNumero([{ numero: "12" }], 6927), "6927");
});

test("validar exige lo obligatorio", () => {
  const c = nuevaDesdePlantilla(plantillaVacia(), { hoy });
  const f = validar(c);
  assert.ok(f.some((x) => /título/.test(x)));
  assert.ok(f.some((x) => /cliente/.test(x)));
  assert.ok(f.some((x) => /Antecedentes/.test(x)));
  assert.ok(f.some((x) => /precio/.test(x)));
  const d = datosDemo(hoy).cotizaciones[0];
  assert.deepEqual(validar(d), []);
  assert.ok(validar({ ...d, hitos: [{ nombre: "A", duracion: 1, pago: 50 }] }).some((x) => /100%/.test(x)));
  // una sección opcional vacía no bloquea
  assert.deepEqual(validar({ ...d, secciones: [...d.secciones, { titulo: "Extra", texto: "", obligatoria: false }] }), []);
});

test("alertas: seguimiento, validez, sin respuesta, borrador y recordatorios", () => {
  const { cotizaciones } = datosDemo(hoy);
  const a = alertas(cotizaciones, hoy);
  const tipos = (n) => a.filter((x) => x.numero === n).map((x) => x.tipo).sort();
  assert.deepEqual(tipos("6926"), ["seguimiento", "validez"]);
  assert.deepEqual(tipos("6927"), ["sin-respuesta"]);
  assert.deepEqual(tipos("6929"), ["borrador"]);
  assert.deepEqual(tipos("6933"), ["recordatorio"]);
  assert.equal(tipos("6930").length, 0); // ganada: sin alertas
  assert.equal(a[0].nivel, "vencida");
  assert.ok(a.findIndex((x) => x.nivel === "hoy") < a.findIndex((x) => x.nivel === "proxima"));
  assert.equal(alertas([{ ...cotizaciones[7], alertas: [{ fecha: hoy, nota: "x", hecha: true }] }], hoy).length, 0);
});

test("resumen: abiertas, en curso por moneda y tasa de éxito", () => {
  const r = resumen(datosDemo(hoy).cotizaciones, { hoy });
  assert.equal(r.abiertas, 5); assert.equal(r.ganadas, 2); assert.equal(r.perdidas, 1);
  assert.equal(Math.round(r.tasaExito * 100), 67);
  assert.deepEqual(Object.keys(r.abiertoPorMoneda), ["UF"]);
});

test("plantilla a cotización: opcionales sin incluir, hitos y plazo", () => {
  const { plantillas } = datosDemo(hoy);
  const c = nuevaDesdePlantilla(plantillas[0], { numero: "7000", hoy, responsable: { email: "a@x.cl", name: "A" } });
  assert.equal(c.estado, ESTADOS.BORRADOR);
  assert.equal(c.items.filter((i) => !i.incluido).length, 1);
  assert.equal(plazoHitos(c.hitos), 11);
  assert.equal(vencimiento(c), sumarDias(hoy, 30));
  assert.equal(porCategoria(c).Equipos, 434.03);
});

test("textoSeccion reemplaza {cliente} y {proyecto}", () => {
  assert.equal(textoSeccion("Para {cliente}: “{proyecto}”", { clienteNombre: "Pucobre", titulo: "TT-120" }), "Para Pucobre: “TT-120”");
});

test("permisos: acceso desde Gestión de usuarios, clientes asignados y privadas", () => {
  const eq = [{ correo: "jefe@x.cl", clientes: [] }, { correo: "jefe2@x.cl", clientes: ["c2"] }, { correo: "ing@x.cl", clientes: ["c1"] }, { correo: "vis@x.cl", clientes: ["c1"] }];
  const admin = permisosCot({ role: "Administrador", email: "z@x.cl" }, []);
  const jefe = permisosCot({ role: "Jefe de proyecto", email: "JEFE@x.cl" }, eq);
  const jefe2 = permisosCot({ role: "Jefe de proyecto", email: "jefe2@x.cl" }, eq);
  const ing = permisosCot({ role: "Ingeniero", email: "ing@x.cl" }, eq);
  assert.ok(admin.acceso && admin.privadaPorDefecto && admin.clientes === null);
  assert.ok(jefe.acceso && jefe.plantillas && jefe.editarTodas && jefe.privadaPorDefecto && jefe.clientes === null);
  assert.ok(ing.acceso && !ing.plantillas && !ing.editarTodas && !ing.privadaPorDefecto);
  // sin fila en el equipo, o rol sin acceso (Visita), no entra
  assert.equal(permisosCot({ role: "Ingeniero", email: "otro@x.cl" }, eq).acceso, false);
  assert.equal(permisosCot({ role: "Jefe de proyecto", email: "otro@x.cl" }, eq).acceso, false);
  assert.equal(permisosCot({ role: "Visita", email: "vis@x.cl" }, eq).acceso, false);

  const c1 = { clienteId: "c1", responsable: "otro@x.cl" }, c2 = { clienteId: "c2", responsable: "otro@x.cl" };
  assert.equal(puedeVer(ing, c1), true);
  assert.equal(puedeVer(ing, c2), false);
  assert.equal(puedeVer(ing, { clienteId: "c2", responsable: "ing@x.cl" }), true, "las suyas siempre");
  assert.equal(puedeVer(jefe2, c1), false);
  assert.equal(puedeVer(jefe, c2), true);
  assert.equal(puedeEditar(ing, c1), false);
  assert.equal(puedeEditar(ing, { clienteId: "c1", responsable: "ing@x.cl" }), true);
  assert.equal(puedeEditar(jefe, c1), true);
  // privada: sólo quien la creó y los administradores
  const priv = { clienteId: "c1", responsable: "jefe@x.cl", privada: true };
  assert.equal(puedeVer(jefe, priv), true);
  assert.equal(puedeVer(ing, priv), false);
  assert.equal(puedeVer(jefe2, { ...priv, clienteId: "c2" }), false);
  assert.equal(puedeVer(admin, priv), true);

  const clientes = [{ id: "c1", nombre: "A" }, { id: "c2", nombre: "B" }, { id: "", nombre: "Sin guardar" }];
  assert.deepEqual(clientesVisibles(ing, clientes).map((c) => c.id), ["c1"]);
  assert.equal(clientesVisibles(jefe, clientes).length, 3);
});

test("demo: cada usuario ve lo suyo", () => {
  const d = datosDemo(hoy);
  const ver = (role, email) => { const p = permisosCot({ role, email }, d.equipo); return d.cotizaciones.filter((c) => puedeVer(p, c)).map((c) => c.numero); };
  assert.equal(ver("Administrador", "admin@absolute.example").length, d.cotizaciones.length);
  assert.equal(ver("Jefe de proyecto", "jorge.diaz@absolute.example").length, d.cotizaciones.length, "jefe sin clientes = todos");
  const ana = ver("Ingeniero", "ana.perez@absolute.example");
  assert.deepEqual(ana.sort(), ["6926", "6929", "6932"], "sólo Pucobre");
  const carlos = ver("Ingeniero", "carlos.ruiz@absolute.example");
  assert.deepEqual(carlos.sort(), ["6930", "6932", "6933"], "Tovaku sin la privada, más la suya de Pucobre");
  assert.deepEqual(ver("Visita", "visita@cliente.example"), []);
});

test("clientes: une los de los proyectos y valida iniciales repetidas", () => {
  const l = unirClientes([{ id: "1", nombre: "Pucobre", iniciales: "PU", contactos: [] }], [{ codigo: "PU", nombre: "Pucobre" }, { codigo: "OX", nombre: "Oxiquim" }]);
  assert.deepEqual(l.map((c) => [c.nombre, c.id]), [["Oxiquim", ""], ["Pucobre", "1"]]);
  assert.throws(() => validarCliente({ nombre: "Otro", iniciales: "pu" }, l), /PU/);
  assert.throws(() => validarCliente({ nombre: "X", iniciales: "P1" }, l), /2 letras/);
  assert.throws(() => validarCliente({ nombre: "X", contactos: [{ correo: "malo" }] }, l), /Correo/);
  assert.equal(validarCliente({ nombre: " Nuevo ", iniciales: "nu" }, l).iniciales, "NU");
});

test("rutaArchivo: carpeta por cliente y oferta, sin caracteres no válidos", async () => {
  const { rutaArchivo } = await import("../datos.js");
  assert.equal(rutaArchivo({ numero: "6926", revision: 1, titulo: "Filtros: línea B/C", clienteNombre: "Pucobre" }, "Oferta.docx"),
    "Ofertas/Pucobre/6926 Rev1 - Filtros línea B C/Oferta.docx");
  assert.equal(rutaArchivo({ titulo: "" }, "x.docx"), "Ofertas/Sin cliente/sin-numero Rev0 - sin título/x.docx");
});
