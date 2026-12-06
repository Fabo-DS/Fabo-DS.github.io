// Datos simulados para /proveedores/?demo=1 (y para las pruebas). Nombres, RUT y contactos ficticios.
// Los proveedores coinciden con los de los gastos de demostración de Centros de costo, para que su historial
// muestre también esos gastos.
import { sumarDias, hoyISO } from "../cotizaciones/datos.js";

export function datosDemo(hoy = hoyISO()) {
  const d = (n) => sumarDias(hoy, n);
  const k = (nombre, cargo, correo, telefono, principal = false) => ({ nombre, cargo, correo, telefono, principal });
  const proveedores = [
    { id: "p1", nombre: "Ferretería Industrial Norte", rut: "76.111.222-8", giro: "Venta de artículos de ferretería", direccion: "Av. Industrial 1200", ciudad: "Antofagasta",
      web: "ferreteria-norte.example", rubros: ["Cables", "Ferretería", "Eléctricos"], notas: "Despacho a faena los martes y jueves.",
      contactos: [k("Ventas empresas", "Ejecutivo comercial", "ventas@ferreteria-norte.example", "+56 9 1111 1111", true), k("Bodega", "Despacho", "bodega@ferreteria-norte.example", "")] },
    { id: "p2", nombre: "Distribuidora Industrial Sur", rut: "76.333.444-9", giro: "Distribución de equipos de automatización", direccion: "Los Alerces 455", ciudad: "Santiago",
      web: "", rubros: ["Automatización", "Equipos"], notas: "", contactos: [k("Mesa de ventas", "Ventas", "ventas@dis-sur.example", "+56 2 2222 2222", true)] },
    { id: "p3", nombre: "Electro Distribuidora Sur", rut: "77.555.666-8", giro: "Material eléctrico", direccion: "Camino Lo Boza 88", ciudad: "Pudahuel",
      web: "", rubros: ["Eléctricos", "Variadores"], notas: "", contactos: [] },
    { id: "p4", nombre: "Aceros del Pacífico", rut: "96.777.888-5", giro: "Perfiles y estructuras de acero", direccion: "", ciudad: "Talcahuano",
      web: "", rubros: ["Acero", "Escalerillas"], notas: "", contactos: [k("Oficina comercial", "", "comercial@aceros-pacifico.example", "+56 41 333 3333", true)] },
    { id: "p5", nombre: "Montajes RyR", rut: "78.999.000-K", giro: "Montajes industriales", direccion: "", ciudad: "Quintero", web: "", rubros: ["Subcontratos", "Montaje"], notas: "", contactos: [] },
  ];
  const c = (id, proveedorId, dias, documento, items, notas = "") => {
    const its = items.map(([material, cantidad, unidad, precio]) => ({ material, cantidad, unidad, precio, total: Math.round(cantidad * precio * 100) / 100 }));
    return { id, proveedorId, proveedor: proveedores.find((p) => p.id === proveedorId).nombre, rut: proveedores.find((p) => p.id === proveedorId).rut,
      fecha: d(dias), documento, moneda: "CLP", items: its, total: its.reduce((s, it) => s + it.total, 0), notas,
      registradoPor: "jorge.diaz@absolute.example", registradoNombre: "Jorge Díaz" };
  };
  const compras = [
    c("k1", "p1", -45, "Factura 5102", [["Cable THHN 12 AWG", 300, "m", 690], ["Prensaestopa PG16", 40, "un", 1350]], "Stock de bodega."),
    c("k2", "p1", -8, "Factura 5590", [["Cable THHN 12 AWG", 200, "m", 720], ["Canaleta ranurada 40x60", 30, "m", 2900]]),
    c("k3", "p3", -30, "Factura 77002", [["Contactor 25 A 220 V", 6, "un", 38900], ["Cable THHN 12 AWG", 100, "m", 650]]),
    c("k4", "p4", -70, "Guía 1203", [["Perfil C 100x50x3", 24, "un", 21500]]),
  ];
  return { proveedores, compras };
}
