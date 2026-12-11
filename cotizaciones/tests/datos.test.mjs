import { test } from "node:test";
import assert from "node:assert/strict";
import {
  ESTADOS, calcular, fmtMonto, siguienteCorrelativo, asignarNumero, partesNumero, ordenarTipos, numeroProvisorio, registro, vigencia, textoVigencia,
  centroDesdeCot, validarCentro, codigoProyecto, carpetaProyecto, CFG_DEFAULTS, validar, alertas, resumen, nuevaDesdePlantilla, plantillaVacia,
  plazoHitos, permisosCot, puedeEditar, puedeVer, clientesVisibles, unirClientes, validarCliente, porCategoria, sumarDias, vencimiento, textoSeccion,
  CotStore,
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

test("numeración: correlativo del año + año + tipos, pegado", () => {
  const cfg = { ...CFG_DEFAULTS, numeracion: { inicial: { "26": 70 } } };
  assert.equal(ordenarTipos("epv"), "VPE");
  assert.equal(ordenarTipos("MMx"), "M");
  // la N°6926 antigua se lee como la 69 del 2026; la siguiente es la 70
  assert.deepEqual(partesNumero({ numero: "6926", fechaEmision: "2026-11-20" }), { correlativo: 69, anio: "26", tipos: "" });
  assert.equal(partesNumero({ numero: "6927", fechaEmision: "2026-12-01" }), null, "6927 del 2026 no es del año 27");
  assert.equal(siguienteCorrelativo([], "26", cfg), 70);
  assert.equal(siguienteCorrelativo([{ correlativo: 71, anio: "26" }, { correlativo: 3, anio: "27" }], "26", cfg), 72);
  assert.equal(siguienteCorrelativo([{ correlativo: 71, anio: "26" }], "27", cfg), 1, "vuelve a 1 el año nuevo");
  const c = asignarNumero({ fechaEmision: "2026-12-01", tipos: "PV" }, [{ correlativo: 70, anio: "26", id: "x" }], cfg);
  assert.equal(c.numero, "7126VP");
  assert.equal(asignarNumero({ fechaEmision: "2027-01-03", tipos: "E" }, [], cfg).numero, "0127E");
  assert.equal(asignarNumero({ correlativo: 105, anio: "26", tipos: "M" }).numero, "10526M");
  // cambiar el tipo sólo cambia las letras
  assert.equal(asignarNumero({ ...c, tipos: "M" }).numero, "7126M");
  assert.equal(numeroProvisorio({ fechaEmision: "2026-12-01", tipos: "V" }, [], cfg), "7026V");
  assert.ok(validar({ titulo: "x" }).some((x) => /tipo de proyecto/.test(x)));
});

test("registro: última revisión, vigencia y totales por moneda", () => {
  const demo = datosDemo(hoy).cotizaciones;
  const rev1 = { ...demo[1], id: "r1", revision: 1 };
  const r = registro([...demo, rev1], { hoy, cfg: CFG_DEFAULTS });
  assert.equal(r.filas.length, demo.length, "una fila por oferta");
  assert.equal(r.filas.find((f) => f.c.numero === "6226P").c.revision, 1);
  assert.deepEqual(r.filas.map((f) => f.c.numero).slice(0, 2), ["6826E", "6726VP"], "más nuevas primero");
  assert.ok(r.total.UF > 0 && r.total.CLP > 0);
  assert.equal(registro(demo, { hoy, filtro: { tipo: "V" } }).filas.map((f) => f.c.numero).join(), "6726VP,6326VM");
  assert.equal(registro(demo, { hoy, filtro: { estado: ESTADOS.GANADA } }).nGanadas, 2);
  assert.equal(vigencia({ estado: ESTADOS.ENVIADA, fechaEmision: "2026-11-01", validezDias: 30 }, hoy).nivel, "proxima");
  assert.equal(textoVigencia(vigencia({ estado: ESTADOS.ENVIADA, fechaEmision: "2026-10-01", validezDias: 30 }, hoy)), "Vencida hace 31 días");
  assert.equal(vigencia({ estado: ESTADOS.GANADA, fechaEmision: "2026-10-01" }, hoy).nivel, "cerrada");
});

test("centro de costo desde una oferta ganada", () => {
  const c = datosDemo(hoy).cotizaciones.find((x) => x.estado === ESTADOS.GANADA && !x.centroCosto);
  const cc = centroDesdeCot(c, { hoy });
  assert.equal(cc.codigo, `CC-${c.numero}`);
  assert.equal(cc.monto, calcular(c).neto);
  assert.equal(cc.presupuesto.reduce((s, x) => s + x.monto, 0).toFixed(2), calcular(c).subtotal.toFixed(2));
  assert.throws(() => validarCentro({ ...cc, codigo: "CC-70-26" }), /CC-/);
  assert.throws(() => validarCentro(cc, [{ id: "z", codigo: cc.codigo, nombre: "Otro" }]), /Ya existe/);
  assert.equal(codigoProyecto(cc), c.numero);
  assert.equal(carpetaProyecto({ codigo: "CC-7026VP", nombre: "Filtros: línea B" }), "Proyectos/CC-7026VP - Filtros línea B");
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
  assert.deepEqual(tipos("6126PM"), ["seguimiento", "validez"]);
  assert.deepEqual(tipos("6226P"), ["sin-respuesta"]);
  assert.deepEqual(tipos("6426M"), ["borrador"]);
  assert.deepEqual(tipos("6826E"), ["recordatorio"]);
  assert.equal(tipos("6526P").length, 0); // ganada: sin alertas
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
  assert.deepEqual(ana.sort(), ["6126PM", "6426M", "6726VP"], "sólo Pucobre");
  const carlos = ver("Ingeniero", "carlos.ruiz@absolute.example");
  assert.deepEqual(carlos.sort(), ["6526P", "6726VP", "6826E"], "Tovaku sin la privada, más la suya de Pucobre");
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

test("estado: pide el sitio una sola vez y revisa las listas en paralelo", async () => {
  const llamadas = [];
  let enCurso = 0, maxEnCurso = 0;
  const graph = async (url) => {
    llamadas.push(url); enCurso++; maxEnCurso = Math.max(maxEnCurso, enCurso);
    await new Promise((r) => setTimeout(r, 5));
    enCurso--;
    if (/\/columns/.test(url)) return { value: ["Title", "Iniciales", "Rut", "Direccion", "Datos", "Logo", "Descripcion", "Numero", "Correlativo", "Anio", "Tipo", "Revision", "Cliente", "Estado", "Moneda", "Total", "Responsable", "FechaEmision", "FechaVencimiento", "FechaSeguimiento", "CentroCosto", "Correo", "Telefono", "Clientes", "Codigo", "Cotizacion", "Monto", "JefeProyecto", "OrdenCompra", "FechaInicio", "Proyecto"].map((name) => ({ name })) };
    if (/\/lists\//.test(url)) return { id: "lista-" + url.split("/lists/")[1].split("?")[0] };
    return { id: "sitio-1" };
  };
  const store = new CotStore(graph, { ...CFG_DEFAULTS });
  const estado = await store.estado();
  assert.deepEqual(Object.keys(estado), ["clientes", "plantillas", "cotizaciones", "equipo", "centros"]);
  assert.ok(Object.values(estado).every((v) => v === "ok"));
  assert.equal(llamadas.filter((u) => /^\/sites\/[^/]+:\//.test(u)).length, 1);
  assert.equal(llamadas.length, 11); // 1 sitio + 5 listas + 5 revisiones de columnas
  assert.ok(maxEnCurso >= 5);
});

test("faltan(): CentrosCosto sin permiso (404) no cuenta para quien no la necesita", async () => {
  const graph = async (url) => {
    if (/\/columns/.test(url)) return { value: [] };
    if (/\/lists\/CentrosCosto/.test(url)) { const e = new Error("itemNotFound"); e.status = 404; throw e; }
    if (/\/lists\//.test(url)) return { id: "lista-" + url.split("/lists/")[1].split("?")[0] };
    return { id: "sitio-1" };
  };
  const store = new CotStore(graph, { ...CFG_DEFAULTS });
  const estado = await store.estado();
  assert.equal(estado.centros, "missing");
  assert.deepEqual(store.faltan(), ["CentrosCosto"]);
  assert.deepEqual(store.faltan(["centros"]), []);
});

test("secciones con tabla o imágenes: validación y copia desde la plantilla", async () => {
  const { seccionConContenido, nuevaSeccion, normalizarSeccion, nuevaDesdePlantilla, plantillaVacia } = await import("../datos.js");
  const t = nuevaSeccion("tabla");
  assert.equal(t.tipo, "tabla");
  assert.equal(seccionConContenido({ ...t, obligatoria: true }), false);
  t.tabla.filas[0][0] = "PLC";
  assert.equal(seccionConContenido(t), true);
  const im = nuevaSeccion("imagen");
  assert.deepEqual(im.imagenes, []);
  im.imagenes.push({ archivo: "x" });
  assert.equal(seccionConContenido(im), true);
  // filas desparejas se ajustan a las columnas
  assert.deepEqual(normalizarSeccion({ tipo: "tabla", tabla: { columnas: ["A", "B"], filas: [["1"], ["2", "3", "4"]] } }).tabla.filas, [["1", ""], ["2", "3"]]);
  // la cotización no comparte la tabla con la plantilla
  const pl = { ...plantillaVacia(), secciones: [t] };
  const c = nuevaDesdePlantilla(pl);
  c.secciones[0].tabla.filas[0][0] = "cambiado";
  assert.equal(t.tabla.filas[0][0], "PLC");
});
