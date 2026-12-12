// Datos simulados para /finanzas/?demo=1 (y para las pruebas). Parte de los centros de costo de demostración de
// /centros-costo/ y agrega facturas por estado de pago y pagos. Fechas relativas a hoy; montos y nombres ficticios.
import { datosDemo as ccDemo, VALORES_DEMO } from "../centros-costo/demo.js";
import { sumarDias, hoyISO } from "../cotizaciones/datos.js";
import { facturasDesdeEstadosPago, montosFactura, vencimientoFactura, CONFIG_VACIA } from "./datos.js";

export { VALORES_DEMO };

export function datosDemo(hoy = hoyISO()) {
  const base = ccDemo(hoy);
  const d = (n) => sumarDias(hoy, n);
  const [cc1, cc2, cc3] = base.centros;
  const cot = (cc) => base.cotizaciones.find((c) => c.id === cc.cotId) || null;
  // Una oferta enviada cuya validez venció ayer, para ver el aviso de cotizaciones.
  const q63 = base.cotizaciones.find((c) => c.id === "q63");
  if (q63) Object.assign(q63, { fechaEmision: d(-31), fechaEnvio: d(-31), validezDias: 30 });

  let n = 0, folio = 1180;
  const emitir = (f, cc, diasEmision, plazo = 30) => {
    const valor = cc.moneda === "CLP" ? 1 : VALORES_DEMO[cc.moneda];
    const m = montosFactura(Math.round(f.netoCentro * valor));
    const fechaEmision = d(diasEmision);
    return { ...f, folio: String(++folio), fechaEmision, plazoDias: plazo, fechaVencimiento: vencimientoFactura(fechaEmision, plazo), valorMoneda: valor, ivaPct: 19, ...m };
  };
  const plan = (cc) => facturasDesdeEstadosPago(cc, cot(cc)).map((f) => ({ ...f, id: `f${++n}` }));
  const [a1, a2, a3, a4] = plan(cc1);
  const [b1, ...bResto] = plan(cc2);
  const [c1] = plan(cc3);
  const facturas = [
    emitir(a1, cc1, -40),            // pagada
    emitir(a2, cc1, -38),            // vencida hace 8 días, con un abono
    a3, a4,                          // por emitir
    emitir(b1, cc2, -27),            // vence en 3 días
    ...bResto,
    emitir(c1, cc3, -60),            // proyecto completo, vencida hace 30 días
  ];
  // Del histórico (Excel), sin centro: varias vencidas hace más de un año, para probar las acciones avanzadas.
  const hist = (folio, dias, neto, porRevisar = true) => { const fechaEmision = d(dias), m = montosFactura(neto);
    return { id: `h${folio}`, origen: "Histórico", folio: String(folio), cliente: "Minera Demo", estadoPago: `EDP ${folio}`, fechaEmision, plazoDias: 30,
      fechaVencimiento: vencimientoFactura(fechaEmision, 30), moneda: "CLP", ivaPct: 19, porRevisar, ...m }; };
  facturas.push(hist(1012, -520, 8400000), hist(1018, -480, 12600000), hist(1025, -430, 5300000), hist(1090, -150, 3100000, false));
  const quien = { confirmadoPor: "ana.perez@absolute.example", confirmadoNombre: "Ana Pérez" };
  const pagos = [
    { id: "p1", facturaId: facturas[0].id, folio: facturas[0].folio, centroId: cc1.id, centro: cc1.codigo, fecha: d(-12), monto: facturas[0].total, medio: "Transferencia", referencia: "004512338", ...quien, fechaConfirmacion: d(-12) },
    { id: "p2", facturaId: facturas[1].id, folio: facturas[1].folio, centroId: cc1.id, centro: cc1.codigo, fecha: d(-3), monto: Math.round(facturas[1].total / 2), medio: "Transferencia", referencia: "004519020", ...quien, fechaConfirmacion: d(-3) },
  ];
  const config = { ...CONFIG_VACIA, id: "cfg", destinatarios: ["finanzas@absolute.example"], acceso: ["admin@absolute.example", "ana.perez@absolute.example"] };
  return { ...base, facturas, pagos, config };
}
