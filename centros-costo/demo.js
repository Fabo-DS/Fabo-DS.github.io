// Datos simulados para /centros-costo/?demo=1 (y para las pruebas). Parte de las cotizaciones de demostración
// de /cotizaciones/ y agrega centros de costo y gastos. Fechas relativas a hoy; montos y nombres ficticios.
import { datosDemo as cotDemo } from "../cotizaciones/demo.js";
import { centroDesdeCot, sumarDias, hoyISO } from "../cotizaciones/datos.js";
import { convertirGasto } from "./datos.js";

export const VALORES_DEMO = { UF: 39650.12, USD: 948.35, EUR: 1003.2 };

export function datosDemo(hoy = hoyISO()) {
  const base = cotDemo(hoy);
  const d = (n) => sumarDias(hoy, n);
  const cots = base.cotizaciones;
  const q65 = cots.find((c) => c.id === "q65"), q67 = cots.find((c) => c.id === "q67");
  const carpeta = (cc) => ({ codigo: cc.numero, carpetaUrl: `https://demo.sharepoint.com/sites/Cotizaciones/Documentos/Proyectos/${encodeURIComponent(`${cc.codigo} - ${cc.nombre}`)}` });

  const cc1 = { ...base.centros[0], oc: "OC 4500123987", jefe: "jorge.diaz@absolute.example", jefeNombre: "Jorge Díaz", fechaInicio: d(-20) };
  cc1.proyecto = carpeta(cc1);
  q65.archivoWord = { url: "https://demo.sharepoint.com/sites/Cotizaciones/Documentos/Ofertas/Tovaku/6526P%20Rev0.docx", ruta: "Ofertas/Tovaku/6526P Rev0 - Ampliación sistema SCADA/Oferta.docx" };
  const cc2 = { ...centroDesdeCot(q67, { hoy: d(-10) }), id: "cc2", monto: 660, oc: "OC 7781", jefe: "carlos.ruiz@absolute.example", jefeNombre: "Carlos Ruiz" };
  cc2.proyecto = carpeta(cc2);
  q67.centroCosto = { id: cc2.id, codigo: cc2.codigo, proyecto: cc2.proyecto.codigo, carpetaUrl: cc2.proyecto.carpetaUrl };
  // Un proyecto antiguo en pesos, ya cerrado (su oferta es de antes de la app, por eso no está en la lista).
  const cc3 = { id: "cc3", codigo: "CC-4126M", nombre: "Canalización sala de bombas", cotId: "", numero: "4126M", revision: 1, clienteId: "c3", clienteNombre: "Oxiquim",
    moneda: "CLP", cotizado: 19800000, monto: 18500000, presupuesto: [{ categoria: "Servicios", monto: 11000000 }, { categoria: "Materiales", monto: 7500000 }],
    jefe: "ana.perez@absolute.example", jefeNombre: "Ana Pérez", oc: "OC 99120", fechaInicio: d(-150), estado: "Cerrado", fechaCierre: d(-30), proyecto: null };

  const v = VALORES_DEMO;
  const g = (id, cc, dias, categoria, descripcion, proveedor, documento, moneda, monto) => {
    const valorMoneda = moneda === "CLP" ? 1 : v[moneda];
    return convertirGasto({ id, centroId: cc.id, centro: cc.codigo, fecha: d(dias), categoria, descripcion, proveedor, documento, moneda, monto, valorMoneda,
      fuenteCambio: "Banco Central de Chile (demo)", respaldo: documento ? { nombre: `${documento}.pdf`, url: "https://demo.sharepoint.com/respaldo.pdf" } : null,
      registradoPor: "jorge.diaz@absolute.example", registradoNombre: "Jorge Díaz" }, cc, v[cc.moneda] || 1);
  };
  const gastos = [
    g("g1", cc1, -18, "Equipos", "Servidor SCADA y licencias", "Distribuidora Industrial Sur", "Factura 18233", "USD", 9800),
    g("g2", cc1, -15, "Materiales", "Cables de red y conectores", "Ferretería Industrial Norte", "Factura 5521", "CLP", 1850000),
    g("g3", cc1, -11, "Mano de obra", "Programación de pantallas, semana 1", "Interno", "", "UF", 62),
    g("g4", cc1, -6, "Viáticos y traslados", "Traslado y alojamiento visita a terreno", "Varios", "Boleta 9921", "CLP", 420000),
    g("g5", cc1, -2, "Mano de obra", "Programación de pantallas, semana 2", "Interno", "", "UF", 58),
    g("g6", cc2, -9, "Equipos", "Variadores 75 kW (2)", "Electro Distribuidora Sur", "Factura 77120", "CLP", 16900000),
    g("g7", cc2, -7, "Subcontratos", "Montaje del tablero", "Montajes RyR", "OC 0412", "CLP", 6200000),
    g("g8", cc2, -3, "Mano de obra", "Programación y pruebas", "Interno", "", "UF", 70),
    g("g9", cc3, -140, "Materiales", "Escalerillas y soportes", "Aceros del Pacífico", "Factura 3310", "CLP", 8100000),
    g("g10", cc3, -100, "Subcontratos", "Cuadrilla de montaje", "Montajes RyR", "Factura 2201", "CLP", 9400000),
    g("g11", cc3, -60, "Otros", "Arriendo de alzahombre", "Arriendos Quintero", "Factura 812", "CLP", 1700000),
  ];
  return { cotizaciones: cots, centros: [cc1, cc2, cc3], gastos, clientes: base.clientes };
}
