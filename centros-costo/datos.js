// Centros de costo: gastos por proyecto y utilidad contra lo cotizado y lo adjudicado.
//
// Parte pura (se prueba con `node --test centros-costo/tests/*.test.mjs`):
//   CATEGORIAS_GASTO, grupoPresupuesto, convertirGasto, validarGasto, resumenCentro, nivelMargen, tablero.
// Parte SharePoint:
//   CentrosStore: CentrosCosto y GastosCC en el sitio de ADMINISTRACIÓN (regla del repo, CLAUDE.md: los datos de
//   dinero no van en Tovaku y se guardan en el sitio más privado); Cotizaciones sigue en su sitio. Los respaldos
//   (facturas, boletas) se suben a la biblioteca del sitio de administración.
//   Hasta el 2026-12-01 CentrosCosto y GastosCC estaban en el sitio Cotizaciones: migrar() los copia (no borra nada).
//   MockCentrosStore (modo ?demo=1)
//
// Reglas acordadas con Ignacio (2026-12-01):
//   - Utilidad = monto adjudicado − gastado (no se ingresa un costo estimado).
//   - Cada centro lleva la moneda en que se cotizó (UF, USD o pesos). Un gasto se ingresa en pesos o en otra
//     moneda y se pasa a la del centro con el valor del día del gasto (Banco Central). Siempre se muestra
//     también la equivalencia en pesos chilenos.
//   - Por ahora todos los usuarios de la plataforma ven la utilidad y registran gastos.

import { CotStore, Lista, calcular, fmtMonto, cotConfig, hoyISO, carpetaProyecto, cotACampos, CFG_DEFAULTS as COT_DEFAULTS } from "../cotizaciones/datos.js";

export const CFG_DEFAULTS = {
  ...COT_DEFAULTS,
  listas: { ...COT_DEFAULTS.listas, gastos: "GastosCC" },
  centrosCosto: {
    margenAviso: 15,            // % de margen bajo el cual la utilidad se marca en amarillo (bajo 0, en rojo)
    carpetaSitio: "Centros de costo", // carpeta de la biblioteca del sitio de administración con una subcarpeta por centro
    carpetaRespaldos: "Gastos", // subcarpeta de cada centro donde se suben facturas y boletas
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

// Ruta del respaldo de un gasto en la biblioteca del sitio de administración:
//   Centros de costo/<CC-código - nombre>/Gastos/<AAAA-MM-DD> <archivo>.
// (La carpeta del proyecto, con sus documentos técnicos, sigue en el sitio Cotizaciones.)
const limpiar = (x) => String(x || "").replace(/["*:<>?/\\|#%~&{}]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+/, "").slice(0, 100);
export function rutaRespaldo(cc, fecha, nombreArchivo, cfg = CFG_DEFAULTS) {
  const c = cfg.centrosCosto || {};
  return [c.carpetaSitio || "Centros de costo", `${cc.codigo} - ${cc.nombre}`, c.carpetaRespaldos || "Gastos", `${fecha} ${nombreArchivo}`].map(limpiar).filter(Boolean).join("/");
}

// ---------- migración desde el sitio Cotizaciones ----------
// Clave de un gasto para no copiarlo dos veces (el id cambia al copiarlo de sitio).
export const claveGasto = (f) => JSON.stringify(["Title", "Centro", "Fecha", "Monto", "Moneda", "Documento", "RegistradoPor"].map((c) => String(f?.[c] ?? "").trim()));
// Campos de una fila de CentrosCosto/GastosCC copiada al sitio nuevo: mismas columnas; en un gasto, el centro con su id nuevo.
export function filaCopiada(f, cols, idsCentro = {}) {
  const out = { Title: f.Title ?? "" };
  for (const c of cols) if (f[c] != null && f[c] !== "") out[c] = String(f[c]);
  if (f.CentroId != null && idsCentro[f.CentroId]) {
    out.CentroId = idsCentro[f.CentroId];
    if (out.Datos) { const d = parse(out.Datos, null); if (d && "centroId" in d) out.Datos = JSON.stringify({ ...d, centroId: idsCentro[f.CentroId] }); }
  }
  return out;
}
// Enlace de compartir de Graph para leer un archivo por su URL (https://learn.microsoft.com/graph/api/shares-get).
export const shareId = (url) => "u!" + btoa(unescape(encodeURIComponent(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");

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

const COLS_CENTROS = ["Codigo", "Cotizacion", "Numero", "Cliente", "Moneda", "Monto", "JefeProyecto", "OrdenCompra", "FechaInicio", "Estado", "Proyecto", { name: "Datos", multi: true }];
const nombres = (cols) => cols.map((c) => c.name || c);

// Todas las filas de una lista con todos sus campos.
async function filas(lista) {
  const list = await lista.list();
  if (!list) return [];
  const site = await lista.site(), out = [];
  let url = `/sites/${site}/lists/${list}/items?$expand=fields&$top=500`;
  while (url) { const page = await lista.graph(url); out.push(...(page.value || []).map((it) => ({ id: it.id, ...(it.fields || {}) }))); url = page["@odata.nextLink"] || null; }
  return out;
}

export class CentrosStore {
  constructor(graph, cfg = centrosConfig()) {
    this.cfg = cfg;
    this.graph = graph;
    this.cot = new CotStore(graph, cfg);
    this.gastosL = new Lista(graph, cfg, cfg.listas.gastos, COLS_GASTOS, cfg.sitioCentros);
    this.location = this.gastosL.location;
    // Donde estaban antes (sitio Cotizaciones), para copiar los datos.
    this.anterior = cfg.sitioCentros && cfg.sitioCentros !== cfg.sitio
      ? { centros: new Lista(graph, cfg, cfg.listas.centros, COLS_CENTROS, cfg.sitio), gastos: new Lista(graph, cfg, cfg.listas.gastos, COLS_GASTOS, cfg.sitio) }
      : null;
  }
  // Cuántas filas quedan en el sitio Cotizaciones que aún no están en el de administración.
  // { centros, gastos, sitioAnterior } o null si no hay nada que copiar. No lanza.
  async pendientesMigracion() {
    if (!this.anterior) return null;
    try {
      const [vc, vg, nc, ng] = await Promise.all([filas(this.anterior.centros), filas(this.anterior.gastos), filas(this.cot.l.centros).catch(() => []), filas(this.gastosL).catch(() => [])]);
      const codigos = new Set(nc.map((f) => String(f.Codigo || "")));
      const claves = new Set(ng.map(claveGasto));
      const r = { centros: vc.filter((f) => !codigos.has(String(f.Codigo || ""))).length, gastos: vg.filter((f) => !claves.has(claveGasto(f))).length,
        sitioAnterior: this.anterior.centros.location };
      return r.centros || r.gastos ? r : null;
    } catch (e) { console.warn("No se pudo revisar el sitio anterior de centros de costo", e); return null; }
  }
  // Copia CentrosCosto y GastosCC del sitio Cotizaciones al de administración, con sus facturas, y actualiza el
  // enlace de cada cotización ganada a su centro. No borra nada en el sitio anterior. Se puede repetir: lo que
  // ya está copiado se salta. progreso(texto). Devuelve { centros, gastos, archivos, yaEstaban, errores: [] }.
  async migrar(progreso = () => {}) {
    if (!this.anterior) throw new Error("Los centros de costo ya están en el sitio de administración.");
    const res = { centros: 0, gastos: 0, archivos: 0, yaEstaban: 0, errores: [] };
    const destC = this.cot.l.centros, destG = this.gastosL;
    progreso("Creando las listas en el sitio de administración…");
    await destC.create(); await destC.asegurarColumnas();
    await destG.create(); await destG.asegurarColumnas();

    // 1. Centros: mismo código = mismo centro. Guarda id viejo → id nuevo.
    const [viejos, nuevos] = await Promise.all([filas(this.anterior.centros), filas(destC)]);
    const porCodigo = new Map(nuevos.map((f) => [String(f.Codigo || ""), f.id]));
    const ids = {};
    for (const f of viejos) {
      const ya = porCodigo.get(String(f.Codigo || ""));
      if (ya) { ids[f.id] = ya; res.yaEstaban++; continue; }
      progreso(`Copiando centro ${f.Codigo || f.Title}…`);
      const r = await destC.add(filaCopiada(f, nombres(COLS_CENTROS)));
      ids[f.id] = r.id; porCodigo.set(String(f.Codigo || ""), r.id); res.centros++;
    }

    // 2. Cotizaciones ganadas: su enlace al centro (centroCosto.id) pasa al id nuevo.
    progreso("Actualizando los enlaces de las cotizaciones…");
    for (const c of await this.cot.cotizaciones()) {
      const nuevo = c.centroCosto?.id && ids[c.centroCosto.id];
      if (!nuevo || nuevo === c.centroCosto.id) continue;
      try { await this.cot.l.cotizaciones.patch(c.id, { Datos: cotACampos({ ...c, centroCosto: { ...c.centroCosto, id: nuevo } }, this.cfg).Datos }); }
      catch (e) { res.errores.push(`Cotización ${c.numero}: ${e.message}`); }
    }

    // 3. Gastos, con su respaldo copiado a la biblioteca del sitio de administración.
    const [gv, gn] = await Promise.all([filas(this.anterior.gastos), filas(destG)]);
    const claves = new Set(gn.map(claveGasto));
    const centrosPorId = Object.fromEntries(viejos.map((f) => [f.id, f]));
    for (const f of gv) {
      if (claves.has(claveGasto(f))) { res.yaEstaban++; continue; }
      progreso(`Copiando gastos… (${res.gastos + 1} de ${gv.length})`);
      const campos = filaCopiada(f, nombres(COLS_GASTOS), ids);
      if (f.Respaldo) {
        try {
          const datos = parse(campos.Datos, {});
          const cc = centrosPorId[f.CentroId] || { codigo: f.Centro, nombre: "" };
          const nombre = datos.respaldo?.nombre || decodeURIComponent(String(f.Respaldo).split("/").pop() || "respaldo").replace(/^\d{4}-\d{2}-\d{2} /, "");
          const sub = await this._copiarArchivo(f.Respaldo, rutaRespaldo({ codigo: cc.Codigo || cc.codigo, nombre: cc.Title || cc.nombre }, f.Fecha || "", nombre, this.cfg));
          campos.Respaldo = sub.webUrl;
          campos.Datos = JSON.stringify({ ...datos, respaldo: { ...(datos.respaldo || {}), nombre, url: sub.webUrl, anterior: f.Respaldo } });
          res.archivos++;
        } catch (e) { res.errores.push(`Respaldo de "${f.Title}": ${e.message} (el gasto se copió con el enlace anterior)`); }
      }
      await destG.add(campos);
      claves.add(claveGasto(f)); res.gastos++;
    }
    return res;
  }
  // Descarga un archivo por su URL de SharePoint y lo sube a la biblioteca del sitio de administración.
  async _copiarArchivo(url, ruta) {
    const it = await this.graph(`/shares/${shareId(url)}/driveItem?$select=id,name,@microsoft.graph.downloadUrl`);
    const dl = it["@microsoft.graph.downloadUrl"];
    if (!dl) throw new Error("no se pudo leer el archivo");
    const r = await fetch(dl);
    if (!r.ok) throw new Error(`descarga ${r.status}`);
    return this.cot.guardarArchivo(ruta, await r.blob(), this.gastosL);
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
  // Facturas y boletas: a la biblioteca del sitio de administración (no a la carpeta del proyecto).
  subirArchivo(ruta, archivo) { return this.cot.guardarArchivo(ruta, archivo, this.gastosL); }
}

export class MockCentrosStore {
  constructor({ centros = [], cotizaciones = [], gastos = [] } = {}) {
    this.location = "demo";
    this.d = structuredClone({ centros, cotizaciones, gastos });
    let n = 500; this._id = () => String(++n);
  }
  async estado() { return { centros: "ok", cotizaciones: "ok", gastos: "ok" }; }
  error() { return ""; }
  async pendientesMigracion() { return null; }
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
  async subirArchivo(ruta) { return { webUrl: `https://demo.sharepoint.com/sites/Administracion/Documentos/${encodeURI(ruta)}`, id: "demo" }; }
}

export { hoyISO, carpetaProyecto };
