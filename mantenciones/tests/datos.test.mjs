import { test } from "node:test";
import assert from "node:assert/strict";
import {
  mantencionesConfig, permisosMantenciones, etiquetaPeriodo, validarContrato, validarRegistro, buscarRegistros, areasDe, aniosDe, claveInforme,
  informeDeArchivo, siguienteInforme, siguientePeriodo, registroPorInforme, resumenContrato, contratoDeItem, contratoACampos, registroDeItem,
  registroACampos, MockMantencionesStore,
} from "../datos.js";
import { bitacoraDeHoja, bitacoraDeLibro, prepararImportacion, periodoDe } from "../importar.js";
import { datosDemo } from "../demo.js";

const D = datosDemo();

test("config: sitios propios, nunca Tovaku ni Administración por defecto", () => {
  globalThis.window = { ABSOLUTE_MANTENCIONES: { sitios: ["/sites/MantA", " /sites/MantB "], listas: { bitacora: "Bitacora" } } };
  const c = mantencionesConfig();
  assert.deepEqual(c.sitios, ["/sites/MantA", "/sites/MantB"]);
  assert.deepEqual(c.listas, { contratos: "ContratosMantencion", bitacora: "Bitacora" });
  globalThis.window = {};
  assert.deepEqual(mantencionesConfig().sitios, ["/sites/Mantenciones"]);
  delete globalThis.window;
});

test("permisos: el cliente invitado (no registrado) y la visita sólo consultan", () => {
  assert.equal(permisosMantenciones({ role: "Visita", registered: false }).editar, false);
  assert.equal(permisosMantenciones({ role: "Visita", registered: true }).editar, false);
  assert.equal(permisosMantenciones(null).ver, true);
  assert.deepEqual(permisosMantenciones({ role: "Ingeniero", registered: true }), { ver: true, editar: true, eliminar: false, crearListas: false, interno: true });
  assert.equal(permisosMantenciones({ role: "Jefe de proyecto", registered: true }).eliminar, true);
  assert.equal(permisosMantenciones({ role: "Administrador", registered: true }).crearListas, true);
  // Un rol por defecto sin registro (p. ej. lista ilegible) no edita.
  assert.equal(permisosMantenciones({ role: "Administrador", registered: false }).editar, false);
});

test("periodos e informes", () => {
  assert.equal(etiquetaPeriodo("2025-01"), "Enero 2025");
  assert.equal(siguientePeriodo("2025-12"), "2026-01");
  assert.equal(informeDeArchivo("042401_INFMAN_021 REV.1.pdf"), "042401_INFMAN_021 REV.1");
  assert.equal(informeDeArchivo("042401-INFMAN-019_rev1.pdf"), "042401-INFMAN-019 REV.1");
  assert.equal(informeDeArchivo("foto.pdf"), "");
  assert.equal(claveInforme("042401_INFMAN_021 REV.1 "), claveInforme("042401-infman-021"));
  const regs = [{ contrato: "C", periodo: "2025-01", informe: "042401_INFMAN_009 REV.1" }, { contrato: "C", periodo: "2025-02", informe: "042401_INFMAN_010 REV.1" }];
  assert.equal(siguienteInforme(regs, "C"), "042401_INFMAN_011 REV.1");
  assert.equal(siguienteInforme(regs, "X"), "");
  assert.equal(registroPorInforme(regs, "C", "042401_INFMAN_010 REV.2.pdf").periodo, "2025-02");
});

test("validarContrato y validarRegistro", () => {
  assert.throws(() => validarContrato({ codigo: "", cliente: "x" }), /código/);
  assert.throws(() => validarContrato({ codigo: "a/b", cliente: "x" }), /no puede llevar/);
  assert.throws(() => validarContrato({ codigo: "cnt-demo-001", cliente: "x" }, D.contratos), /Ya existe/);
  assert.equal(validarContrato({ codigo: " cnt-9 ", cliente: " Minera " }).codigo, "CNT-9");
  assert.throws(() => validarRegistro({ contrato: "CNT-DEMO-001", periodo: "2025-01", palabras: "x" }, D.registros), /Ya hay un registro de Enero 2025/);
  assert.throws(() => validarRegistro({ contrato: "CNT-DEMO-001", periodo: "2027-01", informe: "100_INFMAN_002 REV.0", palabras: "x" }, D.registros), /ya está en Febrero 2025/);
  assert.throws(() => validarRegistro({ contrato: "C", periodo: "2027-01" }, []), /Agrega palabras clave/);
  const r = validarRegistro({ contrato: "C", periodo: "2027-01", palabras: "OPC UA\nOPC UA\n S7-1500 ", trabajos: [{ area: "A", descripcion: " x " }, { area: "B", descripcion: "" }], enlaces: "support.example.com" }, []);
  assert.deepEqual(r.palabras, ["OPC UA", "S7-1500"]);
  assert.deepEqual(r.trabajos, [{ area: "A", descripcion: "x" }]);
  assert.deepEqual(r.enlaces, ["https://support.example.com"]);
});

test("búsqueda: todas las palabras, sin tildes, con filtros de contrato, año y área", () => {
  const ids = (res) => res.map((x) => x.registro.id);
  assert.deepEqual(ids(buscarRegistros(D.registros, { q: "opc ua" })), ["r7", "r6"]); // del más nuevo al más antiguo
  assert.deepEqual(ids(buscarRegistros(D.registros, { q: "valvula descarga" })), ["r3"]);
  assert.deepEqual(ids(buscarRegistros(D.registros, { q: "matrikon certificados" })), ["r7"]);
  assert.deepEqual(ids(buscarRegistros(D.registros, { q: "100_INFMAN_004" })), ["r4"]);
  assert.deepEqual(ids(buscarRegistros(D.registros, { q: "abril" })), ["r4"]);
  assert.deepEqual(ids(buscarRegistros(D.registros, { contrato: "CNT-DEMO-002" })), ["r21", "r20"]);
  assert.equal(buscarRegistros(D.registros, { anio: "2025", contrato: "CNT-DEMO-001" }).length, 11);
  assert.deepEqual(ids(buscarRegistros(D.registros, { area: "FILTROS", q: "S7-1200" })), ["r2"]);
  assert.ok(ids(buscarRegistros(D.registros, { area: "filtros" })).includes("r4")); // "CHANCADO/FILTROS" cuenta en las dos
  const [x] = buscarRegistros(D.registros, { q: "certificados" });
  assert.deepEqual(x.trabajos, [1]);
  assert.deepEqual(areasDe(D.registros), ["CHANCADO", "FILTROS", "MOLIENDA"]);
  assert.deepEqual(aniosDe(D.registros), ["2025"]);
  assert.deepEqual(resumenContrato(D.registros, "CNT-DEMO-001"), { meses: 11, conPdf: 9, desde: "2025-01", hasta: "2025-12", trabajos: 20 });
});

test("SharePoint: ida y vuelta de contratos y registros", () => {
  const c = D.contratos[0];
  assert.deepEqual(contratoDeItem({ id: c.id, fields: contratoACampos(c) }, c.sitio), c);
  const r = D.registros[6];
  const f = registroACampos(r);
  assert.equal(f.Areas, "FILTROS");
  assert.equal(f.PalabrasClave, "OPC UA Server WinCC; Matrikon; Certificados");
  const v = registroDeItem({ id: r.id, fields: f, lastModifiedDateTime: r.modificado, lastModifiedBy: { user: { displayName: r.modificadoPor } } }, r.sitio);
  assert.deepEqual(v, r);
});

test("MockMantencionesStore guarda y elimina", async () => {
  const s = new MockMantencionesStore(D);
  const g = await s.guardarRegistro({ contrato: "CNT-DEMO-001", sitio: "/sites/Mantenciones", periodo: "2026-01", informe: "", palabras: ["x"], trabajos: [], enlaces: [], archivo: null });
  assert.ok(g.id);
  assert.equal((await s.registros()).length, D.registros.length + 1);
  await s.quitarRegistro(g);
  assert.equal((await s.registros()).length, D.registros.length);
});

// Hoja con el formato de la bitácora (filas → columnas, base 0: B=1 fecha, C=2 palabras, E=4 informe, F/G pre planificación,
// I=8 área, J=9 numeración, K=10 descripción, M=12 enlace).
const serial = (y, m) => (Date.UTC(y, m - 1, 1) - Date.UTC(1899, 11, 30)) / 86400000;
const HOJA = {
  7: { 1: "Modificado por :", 3: "Equipo" },
  8: { 1: "Nombre de servicio :", 3: "Servicio de mantención mensual" },
  9: { 1: "Número de contrato  :", 3: "CNT-0001", 7: "BITACORA TÉCNICA" },
  10: { 1: "Administrador de Contrato  :", 3: "Cliente Demo" },
  11: { 1: "Revisión de documento  :", 3: "A", 7: " PLANTA NORTE - A100" },
  15: { 5: "Pre planificación", 8: "Trabajos realizados" },
  16: { 1: "Fecha", 2: "Palabras claves", 4: "Número de Informe", 5: "Area", 6: "Descripcción", 8: "Area", 9: "Descripcción", 12: "Link de interes" },
  17: { 1: serial(2025, 1), 2: "ET200SP", 4: "100_INFMAN_009 REV.1 ", 6: "1.-", 8: "A100", 9: "1.-", 10: "Se integran ET200SP" },
  18: { 1: serial(2025, 1), 2: "TIMS", 6: "2.-", 10: "y se definen IP" },
  19: { 1: serial(2025, 1), 8: "DLC", 9: "2-", 10: "Lógica de bombas", 12: "https://support.example.com/a" },
  20: { 1: serial(2025, 1) },
  21: { 1: serial(2025, 2), 2: "OPC UA", 4: "100_INFMAN_010 REV.1", 8: "DLC", 10: "Instalación OPC UA sin número" },
  22: { 1: serial(2025, 2), 10: "y prueba con Matrikon" },
  23: { 1: serial(2025, 3) },
};

test("importar: lee meses, palabras, informe y trabajos de la hoja", () => {
  assert.equal(periodoDe(serial(2025, 1)), "2025-01");
  assert.equal(periodoDe("01-03-2026"), "2026-03");
  const b = bitacoraDeHoja(HOJA);
  assert.deepEqual(b.encabezado, { contrato: "CNT-0001", cliente: "Cliente Demo", servicio: "Servicio de mantención mensual", planta: "PLANTA NORTE - A100" });
  assert.equal(b.registros.length, 2); // marzo vacío no entra
  const [ene, feb] = b.registros;
  assert.deepEqual(ene, { periodo: "2025-01", informe: "100_INFMAN_009 REV.1", palabras: ["ET200SP", "TIMS"],
    trabajos: [{ area: "A100", descripcion: "Se integran ET200SP y se definen IP" }, { area: "DLC", descripcion: "Lógica de bombas" }],
    enlaces: ["https://support.example.com/a"] });
  assert.deepEqual(feb.trabajos, [{ area: "DLC", descripcion: "Instalación OPC UA sin número y prueba con Matrikon" }]);
  assert.equal(bitacoraDeHoja({ 1: { 1: "LISTADO DE SEÑALES" } }), null);
  const libro = bitacoraDeLibro([{ nombre: "Base 0", filas: { 1: { 1: "x" } } }, { nombre: "2025", filas: HOJA }]);
  assert.deepEqual(libro.hojas, ["2025"]);
});

test("importar: nuevos, actualizados (conserva el PDF) e iguales; avisa N° repetidos", () => {
  const { registros } = bitacoraDeHoja(HOJA);
  const c = { codigo: "CNT-0001", sitio: "s" };
  const existentes = [
    { id: "1", contrato: "CNT-0001", sitio: "s", ...registros[0], archivo: { itemId: "pdf" } },
    { id: "2", contrato: "CNT-0001", sitio: "s", periodo: "2025-02", informe: "viejo", palabras: [], trabajos: [], enlaces: [], archivo: { itemId: "pdf2" } },
    { id: "3", contrato: "CNT-0001", sitio: "s", periodo: "2024-12", informe: "100_INFMAN_010 REV.0", palabras: [], trabajos: [], enlaces: [] },
  ];
  const p = prepararImportacion(registros, existentes, c);
  assert.equal(p.iguales.length, 1);
  assert.equal(p.actualizar.length, 1);
  assert.equal(p.actualizar[0].archivo.itemId, "pdf2");
  assert.equal(p.actualizar[0].informe, "100_INFMAN_010 REV.1");
  assert.equal(p.actualizar[0].informeRepetido, "2024-12");
  const p2 = prepararImportacion(registros, [], c);
  assert.equal(p2.nuevos.length, 2);
  assert.equal(p2.nuevos[0].sitio, "s");
});

test("búsqueda: por comienzo de palabra (ua no encuentra guardar)", () => {
  const regs = [{ id: "a", contrato: "C", periodo: "2025-01", palabras: [], trabajos: [{ area: "X", descripcion: "guardar horas" }] },
    { id: "b", contrato: "C", periodo: "2025-02", palabras: ["OPC UA"], trabajos: [] },
    { id: "c", contrato: "C", periodo: "2025-03", palabras: ["Correa CV-01"], trabajos: [] }];
  assert.deepEqual(buscarRegistros(regs, { q: "ua" }).map((x) => x.registro.id), ["b"]);
  assert.deepEqual(buscarRegistros(regs, { q: "cv-01" }).map((x) => x.registro.id), ["c"]);
  assert.deepEqual(buscarRegistros(regs, { q: "cv" }).map((x) => x.registro.id), ["c"]);
});

test("historial: meses por año, trabajos por área y filtro de área", async () => {
  const { historial } = await import("../datos.js");
  const h = historial(D.registros, { contrato: "CNT-DEMO-001" });
  assert.deepEqual(h.anios.map((a) => a.anio), ["2025"]);
  assert.equal(h.anios[0].meses.length, 12);
  assert.equal(h.anios[0].meses[6].registro, null); // julio sin registro
  assert.deepEqual(h.totales, { meses: 11, trabajos: 20, informes: 9, areas: 2 });
  assert.deepEqual(h.porArea, [{ area: "CHANCADO", n: 12 }, { area: "FILTROS", n: 9 }]); // abril cuenta en las dos
  assert.equal(h.max, 2);
  const f = historial(D.registros, { contrato: "CNT-DEMO-001", area: "filtros" });
  assert.equal(f.totales.meses, 6);
  assert.equal(f.anios[0].meses[0].registro, null); // enero sólo tuvo trabajos de CHANCADO
});

test("índice del PDF: títulos de las actividades, sin los genéricos", async () => {
  const { temasDeLineas, lineasDeItems } = await import("../indice.js");
  const lineas = ["INFORME MENSUAL", "Contenido",
    "1 Introducción ........................................ 3",
    "2 Actividades realizadas .................................. 3",
    "2.1 Instalación de herramientas OPC UA Server en PC ................................ ............ 3",
    "2.2 Servicio OpcUaServerWinCCPro ................................ 4",
    "3 Pruebas de comunicación Profibus ........ 11",
    "4 Conclusiones ........ 12",
    "Tabla de Ilustraciones",
    "Ilustración 1 Carpeta de herramientas ........ 4"];
  assert.deepEqual(temasDeLineas(lineas), ["Instalación de herramientas OPC UA Server en PC", "Servicio OpcUaServerWinCCPro", "Pruebas de comunicación Profibus"]);
  assert.deepEqual(temasDeLineas(["Informe sin índice", "1 Algo"]), []);
  const items = [{ str: "2.1", transform: [0, 0, 0, 0, 80, 500] }, { str: "Título", transform: [0, 0, 0, 0, 120, 501] }, { str: "Contenido", transform: [0, 0, 0, 0, 70, 700] }];
  assert.deepEqual(lineasDeItems(items), ["Contenido", "2.1 Título"]);
});

test("los temas del informe entran en la búsqueda", () => {
  const ids = buscarRegistros(D.registros, { q: "tunneller" }).map((x) => x.registro.id);
  assert.deepEqual(ids, ["r7"]);
  assert.deepEqual(buscarRegistros(D.registros, { q: "tunneller" })[0].temas, [2]);
  assert.deepEqual(validarRegistro({ contrato: "C", periodo: "2027-02", temas: "A\nB\nA" }, []).temas, ["A", "B"]);
});

test("sugerencias de palabras clave: vocabulario técnico, tags y términos, sin las que ya están", async () => {
  const { sugerirPalabras } = await import("../sugerencias.js");
  const { sinEncabezados } = await import("../indice.js");
  const texto = `Se instala WinCC RT Profesional V16 con OPC UA Server. La conexión OPC UA se prueba con Matrikon.
    Se aceptan los certificados del servidor OPC UA. Matrikon Explorer lee el tag. El servicio OpcUaServerWinCCPro queda corriendo.
    OpcUaServerWinCCPro en servicios. Se revisa la válvula 740-HV-007 y la 740-HV-007 queda con interlock. Interlock probado.
    Correa CV-01 detenida. Documento 042401_INFMAN_021 REV.1. ABSolute Control SPA, electricidad e instrumentación.`;
  const s = sugerirPalabras(texto, { temas: ["Habilitación de Matrikon en Windows"], existentes: ["Certificados"] });
  const p = s.map((x) => x.palabra);
  assert.equal(p[0], "Matrikon"); // en los títulos del índice pesa más
  for (const w of ["OPC UA", "740-HV-007", "Interlock", "OpcUaServerWinCCPro", "CV-01"]) assert.ok(p.includes(w), w);
  assert.ok(!p.includes("Certificados")); // ya estaba
  assert.ok(!p.includes("Instrumentación")); // una sola mención en la introducción
  assert.ok(!p.some((x) => /INFMAN|042401/.test(x)));
  // Encabezados repetidos en cada página no cuentan.
  assert.deepEqual(sinEncabezados([["TÍTULO", "a"], ["TÍTULO", "b"], ["TÍTULO", "c"]]), [["a"], ["b"], ["c"]]);
});
