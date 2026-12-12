// Cálculos de las herramientas flotantes de Cotizaciones (calculadora de utilidad y de importaciones).
// Parte pura, sin DOM (se prueba con node --test en tests/calculos-precio.test.mjs).
//
// Son simuladores: no guardan nada en SharePoint. Si algún día se guardan montos, van en /sites/Administracion
// (regla de CLAUDE.md: todo dato de dinero en el sitio de administración).

// Lee números escritos a la chilena ("1.500.000", "12,5") o con punto decimal ("12.5").
export function leerNumero(v) {
  if (typeof v === "number") return Number.isFinite(v) ? v : 0;
  let s = String(v ?? "").replace(/[\s$%]|US|UF|€/g, "");
  if (s.includes(",")) s = s.replace(/\./g, "").replace(",", ".");
  else if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
  const x = Number(s);
  return Number.isFinite(x) ? x : 0;
}
const n = leerNumero;

// ---------- utilidad ----------
// costo: costo unitario neto; gastosPct: gastos generales / imprevistos sobre el costo.
// fijo: cuál de los tres valores manda ("margen" % sobre la venta, "markup" % sobre el costo, o "precio" unitario neto).
// Devuelve los tres valores coherentes y los totales (venta neta, utilidad, IVA, total con IVA).
export function utilidad({ costo = 0, gastosPct = 0, cantidad = 1, fijo = "margen", margen = 0, markup = 0, precio = 0, ivaPct = 19 } = {}) {
  const costoUnit = n(costo) * (1 + n(gastosPct) / 100);
  let p;
  if (fijo === "precio") p = n(precio);
  else if (fijo === "markup") p = costoUnit * (1 + n(markup) / 100);
  else {
    const m = n(margen);
    p = m >= 100 ? NaN : costoUnit / (1 - m / 100); // margen de 100 % o más no tiene precio posible
  }
  const valido = Number.isFinite(p);
  const precioUnit = valido ? p : 0;
  const utilUnit = precioUnit - costoUnit;
  const cant = n(cantidad) || 0;
  const venta = precioUnit * cant;
  const iva = venta * n(ivaPct) / 100;
  return {
    valido,
    costoUnit,
    precio: precioUnit,
    margen: precioUnit ? (utilUnit / precioUnit) * 100 : 0,
    markup: costoUnit ? (utilUnit / costoUnit) * 100 : 0,
    utilidadUnit: utilUnit,
    costoTotal: costoUnit * cant,
    venta,
    utilidad: utilUnit * cant,
    iva,
    totalConIva: venta + iva,
  };
}

// ---------- importaciones (Chile) ----------
// Montos de compra (fob, flete, seguro) en la moneda de compra; tc = pesos por unidad de esa moneda.
// CIF = FOB + flete + seguro. Sin póliza, el seguro se estima como seguroPct (2 %) de FOB + flete.
// Arancel ad valorem sobre el CIF (6 % general; 0 % con certificado de origen de un tratado).
// IVA de importación sobre CIF + arancel: se paga en el despacho pero es crédito fiscal, por eso no suma al costo.
// Gastos locales (agente de aduana, despacho, transporte, almacenaje…) en pesos y netos de IVA.
export function importacion({ fob = 0, flete = 0, seguro = 0, seguroPresunto = true, seguroPct = 2, arancelPct = 6, ivaPct = 19,
  tc = 0, gastos = [], cantidad = 1 } = {}) {
  const t = n(tc);
  const seg = seguroPresunto ? (n(fob) + n(flete)) * n(seguroPct) / 100 : n(seguro);
  const cif = n(fob) + n(flete) + seg;
  const cifCLP = cif * t;
  const arancel = cifCLP * n(arancelPct) / 100;
  const iva = (cifCLP + arancel) * n(ivaPct) / 100;
  const gastosCLP = (gastos || []).reduce((s, g) => s + n(g), 0);
  const costo = cifCLP + arancel + gastosCLP;
  const cant = n(cantidad) || 1;
  return {
    seguro: seg, cif, cifCLP, arancel, iva, gastosCLP,
    costo,                          // costo puesto en bodega, sin IVA (lo que va a la calculadora de utilidad)
    unitario: costo / cant,
    desembolso: costo + iva,        // lo que sale de caja al internar (IVA incluido)
    factor: n(fob) && t ? costo / (n(fob) * t) : 0, // costo final / FOB en pesos (p. ej. 1,18 = 18 % sobre el FOB)
  };
}

// Convierte un monto entre monedas con valores en pesos por unidad ({ CLP: 1, USD: 948, UF: 39650 }).
// null si falta el valor de alguna de las dos.
export function convertir(monto, de, a, valores) {
  if (de === a) return n(monto);
  const vd = de === "CLP" ? 1 : n(valores?.[de]), va = a === "CLP" ? 1 : n(valores?.[a]);
  if (!vd || !va) return null;
  return (n(monto) * vd) / va;
}

// Redondeo a los decimales de la moneda (para pasar un precio a la cotización).
export const redondear = (v, dec = 0) => Number(`${Math.round(Number(`${n(v)}e${dec}`))}e-${dec}`);
