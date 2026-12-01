// Centros de costo: gastos por proyecto y utilidad contra lo cotizado y lo adjudicado.
//
// Parte pura (se prueba con `node --test centros-costo/tests/*.test.mjs`):
//   CATEGORIAS_GASTO, grupoPresupuesto, convertirGasto, validarGasto, resumenCentro, nivelMargen, tablero.
// Parte SharePoint:
//   CentrosStore (listas CentrosCosto y Cotizaciones del sitio Cotizaciones, más la lista nueva GastosCC)
//   MockCentrosStore (modo ?demo=1)
//
// Reglas acordadas con Ignacio (2026-12-01):
//   - Utilidad = monto adjudicado − gastado (no se ingresa un costo estimado).
//   - Cada centro lleva la moneda en que se cotizó (UF, USD o pesos). Un gasto se ingresa en pesos o en otra
//     moneda y se pasa a la del centro con el valor del día del gasto (Banco Central). Siempre se muestra
//     también la equivalencia en pesos chilenos.
//   - Por ahora todos los usuarios de la plataforma ven la utilidad y registran gastos.

import { CotStore, Lista, calcular, fmtMonto, cotConfig, hoyISO, carpetaProyecto, CFG_DEFAULTS as COT_DEFAULTS } from "../cotizaciones/datos.js";

export const CFG_DEFAULTS = {
  ...COT_DEFAULTS,
  listas: { ...COT_DEFAULTS.listas, gastos: "GastosCC" },
  centrosCosto: {
    margenAviso: 15,            // % de margen bajo el cual la utilidad se marca en amarillo (bajo 0, en rojo)
    carpetaRespaldos: "Gastos", // subcarpeta de la carpeta del proyecto donde se suben facturas y boletas
    tipoCambio: { fuente: "https://mindicador.cl/api" },
  },
};
export function centrosConfig() {
  const w = (typeof window !== "undefined" && window.ABSOLUTE_COTIZACIONES) || {};
  const base = cotConfig();
  return { ...base, listas: { ...CFG_DEFAULTS.listas, ...base.listas },
    centrosCosto: { ...CFG_DEFAULTS.centrosCosto, ...(w.centrosCosto || {}),
      tipoCambio: { ...CFG_DEFAULTS.centrosCosto.tipoCambio, ...(w.centrosCosto?.tipoCambio || {}) } } };
}

export const ESTADOS_CC = { ACTIVO: "Activo", CERRADO: "Cerrado" };
export const CATEGORIAS_GASTO = ["Equipos", "Materiales", "Mano de obra", "Subcontratos", "Viáticos y traslados", "Otros"];
// El presupuesto del centro viene de las categorías de los ítems de la oferta (Servicios, Materiales, Equipos):
// equipos y materiales se comparan con lo suyo y el resto de los gastos con Servicios.
export const grupoPresupuesto = (cat) => (cat === "Equipos" || cat === "Materiales" ? cat : "Servicios");

const decimales = (moneda, cfg) => (cfg.monedas.find((m) => m.codigo === moneda)?.decimales ?? 2);
export const redondear = (n, dec = 2) => Number(`${Math.round(Number(`${Number(n) || 0}e${dec}`))}e-${dec}`);
export const fmt = (n, moneda, cfg = CFG_DEFAULTS) => fmtMonto(n, moneda, cfg);
export const fmtCLP = (n, cfg = CFG_DEFAULTS) => fmtMonto(Math.round(Number(n) || 0), "CLP", cfg);
export const fmtPct = (x) => (x === null || !Number.isFinite(x) ? "—" : `${new Intl.NumberFormat("es-CL", { minimumFractionDigits: 1, maximumFractionDigits: 1 }).format(x * 100)} %`);

// Completa un gasto con su equivalencia en pesos y en la moneda del centro.
//   g.moneda / g.monto: lo que se ingresó; g.valorMoneda: pesos por unidad de esa moneda el día del gasto.
//   valorCentro: pesos por unidad de la moneda del centro el día del gasto.
export function convertirGasto(g, cc, valorCentro, cfg = CFG_DEFAULTS) {
  const monto = Number(g.monto) || 0;
  const valorMoneda = g.moneda === "CLP" ? 1 : Number(g.valorMoneda) || 0;
  const vCentro = cc.moneda === "CLP" ? 1 : g.moneda === cc.moneda ? valorMoneda : Number(valorCentro) || 0;
  const montoCLP = Math.round(monto * valorMoneda);
  const montoCentro = g.moneda === cc.moneda ? redondear(monto, decimales(cc.moneda, cfg))
    : vCentro ? redondear(montoCLP / vCentro, decimales(cc.moneda, cfg)) : 0;
  return { ...g, monto, valorMoneda, monedaCentro: cc.moneda, valorCentro: vCentro, montoCLP, montoCentro };
}

export function validarGasto(g) {
  if (!g.centroId) throw new Error("Falta el centro de costo.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(g.fecha || "")) throw new Error("Falta la fecha del gasto.");
  if (!CATEGORIAS_GASTO.includes(g.categoria)) throw new Error("Elige una categoría.");
  if (!String(g.descripcion || "").trim()) throw new Error("Falta la descripción del gasto.");
  if (!(Number(g.monto) > 0)) throw new Error("El monto debe ser mayor que cero.");
  if (g.moneda !== "CLP" && !(Number(g.valorMoneda) > 0)) throw new Error(`Falta el valor del ${g.moneda} del día (pesos por unidad).`);
  if (g.monedaCentro !== g.moneda && g.monedaCentro !== "CLP" && !(Number(g.valorCentro) > 0)) throw new Error(`Falta el valor del ${g.monedaCentro} del día para pasarlo a la moneda del centro.`);
  return { ...g, descripcion: g.descripcion.trim(), proveedor: String(g.proveedor || "").trim(), documento: String(g.documento || "").trim() };
}

export function nivelMargen(margen, cfg = CFG_DEFAULTS) {
  if (margen === null || !Number.isFinite(margen)) return "off";
  const aviso = (Number(cfg.centrosCosto?.margenAviso ?? 15) || 0) / 100;
  return margen < 0 ? "bad" : margen < aviso ? "warn" : "ok";
}

// Cotizado: neto de la revisión de la oferta que se ganó (o el guardado en el centro si la oferta no se lee).
export function cotizadoDe(cc, cot, cfg = CFG_DEFAULTS) {
  if (cot) return calcular(cot, cfg).neto;
  return Number(cc.cotizado ?? cc.monto) || 0;
}

// Cifras de un centro con sus gastos, en la moneda del centro.
export function resumenCentro(cc, gastos = [], cot = null, cfg = CFG_DEFAULTS) {
  const dec = decimales(cc.moneda, cfg);
  const propios = gastos.filter((g) => g.centroId === cc.id);
  const adjudicado = Number(cc.monto) || 0;
  const cotizado = cotizadoDe(cc, cot, cfg);
  const gastado = redondear(propios.reduce((s, g) => s + (Number(g.montoCentro) || 0), 0), dec);
  const gastadoCLP = propios.reduce((s, g) => s + (Number(g.montoCLP) || 0), 0);
  const utilidad = redondear(adjudicado - gastado, dec);
  const margen = adjudicado > 0 ? utilidad / adjudicado : null;
  const presupuesto = Object.fromEntries((cc.presupuesto || []).map((p) => [p.categoria, Number(p.monto) || 0]));
  const grupos = ["Equipos", "Materiales", "Servicios"].filter((k) => presupuesto[k] || propios.some((g) => grupoPresupuesto(g.categoria) === k));
  const porGrupo = grupos.map((k) => {
    const gast = redondear(propios.filter((g) => grupoPresupuesto(g.categoria) === k).reduce((s, g) => s + (Number(g.montoCentro) || 0), 0), dec);
    return { grupo: k, presupuesto: presupuesto[k] || 0, gastado: gast, uso: presupuesto[k] ? gast / presupuesto[k] : null };
  });
  const porCategoria = CATEGORIAS_GASTO.map((k) => ({ categoria: k,
    gastado: redondear(propios.filter((g) => g.categoria === k).reduce((s, g) => s + (Number(g.montoCentro) || 0), 0), dec) })).filter((x) => x.gastado);
  return {
    moneda: cc.moneda, cotizado, adjudicado, descuento: redondear(cotizado - adjudicado, dec), descuentoPct: cotizado > 0 ? (cotizado - adjudicado) / cotizado : null,
    gastado, gastadoCLP, utilidad, margen, nivel: nivelMargen(margen, cfg), consumo: adjudicado > 0 ? gastado / adjudicado : null,
    nGastos: propios.length, porGrupo, porCategoria,
  };
}

// Lista de centros con su resumen, filtrada, y totales por moneda.
//   filtro: { estado: "Activo" | "Cerrado" | "", cliente, jefe, q }
export function tablero(centros, gastos, cots = [], { filtro = {}, cfg = CFG_DEFAULTS } = {}) {
  const q = String(filtro.q || "").trim().toLowerCase();
  const filas = centros
    .filter((cc) => !filtro.estado || (cc.estado || ESTADOS_CC.ACTIVO) === filtro.estado)
    .filter((cc) => !filtro.cliente || cc.clienteNombre === filtro.cliente)
    .filter((cc) => !filtro.jefe || cc.jefe === filtro.jefe)
    .filter((cc) => !q || [cc.codigo, cc.nombre, cc.clienteNombre, cc.oc].some((x) => String(x || "").toLowerCase().includes(q)))
    .map((cc) => ({ cc, r: resumenCentro(cc, gastos, cots.find((c) => c.id === cc.cotId) || null, cfg) }))
    .sort((a, b) => String(b.cc.fechaInicio || "").localeCompare(String(a.cc.fechaInicio || "")) || a.cc.codigo.localeCompare(b.cc.codigo));
  const totales = {};
  for (const { cc, r } of filas) {
    const t = (totales[cc.moneda] ||= { cotizado: 0, adjudicado: 0, gastado: 0, utilidad: 0, n: 0 });
    t.cotizado += r.cotizado; t.adjudicado += r.adjudicado; t.gastado += r.gastado; t.utilidad += r.utilidad; t.n++;
  }
  for (const [m, t] of Object.entries(totales)) {
    const dec = decimales(m, cfg);
    for (const k of ["cotizado", "adjudicado", "gastado", "utilidad"]) t[k] = redondear(t[k], dec);
    t.margen = t.adjudicado > 0 ? t.utilidad / t.adjudicado : null;
  }
  return { filas, totales };
}

// Ruta del respaldo de un gasto: <carpeta del proyecto>/Gastos/<AAAA-MM-DD> <archivo>.
const limpiar = (x) => String(x || "").replace(/["*:<>?/\\|#%~&{}]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+/, "").slice(0, 100);
export function rutaRespaldo(cc, fecha, nombreArchivo, cfg = CFG_DEFAULTS) {
  return `${carpetaProyecto(cc, cfg)}/${limpiar(cfg.centrosCosto?.carpetaRespaldos || "Gastos")}/${limpiar(`${fecha} ${nombreArchivo}`)}`;
}

// ---------- SharePoint ----------
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };
const COLS_GASTOS = ["CentroId", "Centro", "Fecha", "Categoria", "Proveedor", "Documento", "Moneda", "Monto", "MontoCLP", "MontoCentro", "Respaldo", "RegistradoPor", { name: "Datos", multi: true }];
const gastoDeItem = (it) => { const f = it.fields || {};
  return { ...parse(f.Datos, {}), id: it.id, descripcion: f.Title || "", centroId: f.CentroId || "", centro: f.Centro || "", fecha: f.Fecha || "",
    categoria: f.Categoria || "Otros", creado: it.createdDateTime || "" }; };
export const gastoACampos = (g) => { const { id, creado, ...datos } = g;
  return { Title: g.descripcion, CentroId: String(g.centroId || ""), Centro: g.centro || "", Fecha: g.fecha || "", Categoria: g.categoria || "",
    Proveedor: g.proveedor || "", Documento: g.documento || "", Moneda: g.moneda || "", Monto: String(g.monto ?? ""), MontoCLP: String(g.montoCLP ?? ""),
    MontoCentro: String(g.montoCentro ?? ""), Respaldo: g.respaldo?.url || "", RegistradoPor: g.registradoPor || "", Datos: JSON.stringify(datos) }; };

export class CentrosStore {
  constructor(graph, cfg = centrosConfig()) {
    this.cfg = cfg;
    this.cot = new CotStore(graph, cfg);
    this.gastosL = new Lista(graph, cfg, cfg.listas.gastos, COLS_GASTOS);
    this.location = this.cot.location;
  }
  // { centros, cotizaciones, gastos: "ok" | "missing" | "error" }
  async estado() {
    const out = {};
    const listas = { centros: this.cot.l.centros, cotizaciones: this.cot.l.cotizaciones, gastos: this.gastosL };
    // En paralelo: antes se revisaban de a una.
    await Promise.all(Object.entries(listas).map(async ([k, l]) => {
      try {
        await l.list(); out[k] = l.status;
        if (l.status === "ok" && k !== "cotizaciones") await l.asegurarColumnas().catch((e) => console.warn(e));
      } catch (e) {
        out[k] = "error";
        l.error = e.status === 404 && !l.siteId ? `no encontré el sitio ${this.location}` : e.status === 403 ? `sin permiso en el sitio ${this.location}` : e.message;
      }
    }));
    this.listas = listas;
    return out;
  }
  error(k) { return this.listas?.[k]?.error || ""; }
  columnasFaltan() { return [this.cot.l.centros, this.gastosL].filter((l) => l.colsFaltan?.length).map((l) => ({ lista: l.name, columnas: l.colsFaltan })); }
  async crearListaGastos() { await this.gastosL.create(); }

  centros() { return this.cot.centros(); }
  guardarCentro(cc) { return this.cot.guardarCentro(cc); }
  cotizaciones() { return this.cot.cotizaciones(); }
  async gastos() { return this.gastosL.items(gastoDeItem); }
  async guardarGasto(g) {
    const f = gastoACampos(g);
    if (g.id) { await this.gastosL.patch(g.id, f); return g; }
    const r = await this.gastosL.add(f); return { ...g, id: r.id, creado: r.createdDateTime || new Date().toISOString() };
  }
  async quitarGasto(id) { await this.gastosL.remove(id); }
  crearCarpeta(ruta) { return this.cot.crearCarpeta(ruta); }
  subirArchivo(ruta, archivo) { return this.cot.guardarArchivo(ruta, archivo); }
}

export class MockCentrosStore {
  constructor({ centros = [], cotizaciones = [], gastos = [] } = {}) {
    this.location = "demo";
    this.d = structuredClone({ centros, cotizaciones, gastos });
    let n = 500; this._id = () => String(++n);
  }
  async estado() { return { centros: "ok", cotizaciones: "ok", gastos: "ok" }; }
  error() { return ""; }
  columnasFaltan() { return []; }
  async crearListaGastos() {}
  _put(k, x) { const v = { ...structuredClone(x), id: x.id || this._id() }; this.d[k] = this.d[k].filter((y) => y.id !== v.id).concat(v); return structuredClone(v); }
  async centros() { return structuredClone(this.d.centros); }
  async guardarCentro(cc) { return this._put("centros", cc); }
  async cotizaciones() { return structuredClone(this.d.cotizaciones); }
  async gastos() { return structuredClone(this.d.gastos); }
  async guardarGasto(g) { return this._put("gastos", { creado: new Date().toISOString(), ...g }); }
  async quitarGasto(id) { this.d.gastos = this.d.gastos.filter((g) => g.id !== id); }
  async crearCarpeta(ruta) { return { webUrl: `https://demo.sharepoint.com/sites/Cotizaciones/Documentos/${encodeURI(ruta)}`, id: "carpeta-demo" }; }
  async subirArchivo(ruta) { return { webUrl: `https://demo.sharepoint.com/sites/Cotizaciones/Documentos/${encodeURI(ruta)}`, id: "demo" }; }
}

export { hoyISO, carpetaProyecto };
