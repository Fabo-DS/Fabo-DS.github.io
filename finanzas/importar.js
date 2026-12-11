// Finanzas: carga inicial del histórico de facturas emitidas desde la planilla Excel que se usaba antes.
//
// Alternativa B elegida por Ignacio (2026-12-10): todas las facturas del Excel entran a FacturasCC con origen
// "Histórico" y cada fecha de recepción del pago crea un pago en PagosCC. El Excel NO se modifica: se lee en el
// navegador. El estado no se importa (se recalcula con la fecha y los pagos, como el resto de Finanzas).
//
// Parte pura (node --test finanzas/tests/importar.test.mjs):
//   leerLibro (bytes .xlsx → filas, con JSZip), celdasDeHoja, textosCompartidos, registrosHistorico, parseFecha,
//   prepararImportacion, buscarCliente.
//
// Supuestos mientras no se confirmen (están en el PR):
//   - "MONTO TOTAL" incluye IVA (factura tipo 33): neto = total / 1,19.
//   - "MONTO CON RETENCION" (Ignacio, 2026-12-10): el mandante retiene un % según sus condiciones. La diferencia con el
//     total queda como retención de la factura (no es exigible al vencimiento) y el pago histórico es por el monto
//     con retención, que es lo que llegó al banco.
//   - Sin fecha de corte (Ignacio, 2026-12-10): se carga todo lo que trae la planilla y se puede volver a importar a
//     diario mientras se siga usando. No duplica (folio único): agrega las facturas nuevas y, en las del histórico ya
//     cargadas que aún no tienen pagos en Finanzas, el pago que se haya anotado después en el Excel.
//   - Las vencidas se concilian a mano (Ignacio, 2026-12-10): las emitidas desde 2026 son deuda a cobrar y entran al
//     correo diario; las anteriores quedan "por revisar", sin aviso, mientras finanzas busca esos pagos
//     (opts.revisarAntesDe, por defecto "2026-01-01").

import { normNombre } from "../clientes/datos.js";
import { estadoFactura, vencimientoFactura, ESTADOS_FACT, FIN_DEFAULTS } from "./datos.js";

export const ORIGEN_HISTORICO = "Histórico";
export const MEDIO_HISTORICO = "Carga histórica";
// Vencidas emitidas antes de esta fecha: "por revisar" y sin aviso por correo (hay que buscar esos pagos).
export const REVISAR_ANTES_DE = "2026-01-01";

// ---------- lectura del .xlsx ----------
const ent = (s) => String(s).replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-f]+);/gi, (m, e) => {
  const k = e.toLowerCase();
  if (k === "lt") return "<"; if (k === "gt") return ">"; if (k === "amp") return "&"; if (k === "quot") return '"'; if (k === "apos") return "'";
  return String.fromCodePoint(k[1] === "x" ? parseInt(k.slice(2), 16) : parseInt(k.slice(1), 10));
});
const textoDe = (xml) => [...String(xml).matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map((m) => ent(m[1])).join("");

// sharedStrings.xml → ["texto", …]
export function textosCompartidos(xml = "") {
  return [...String(xml).matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => textoDe(m[1]));
}
const colNum = (letras) => [...letras].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
export const colLetra = (i) => { let s = ""; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s; return s; };

// sheetN.xml → { [fila]: { [col]: valor } } con el valor ya calculado (para fórmulas, el último valor guardado por Excel).
export function celdasDeHoja(xml = "", compartidos = []) {
  const filas = {};
  for (const m of String(xml).matchAll(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const attrs = m[1], cuerpo = m[2] || "";
    const ref = /\br="([A-Z]+)(\d+)"/.exec(attrs); if (!ref) continue;
    const t = (/\bt="([^"]+)"/.exec(attrs) || [])[1] || "n";
    const v = /<v>([\s\S]*?)<\/v>/.exec(cuerpo);
    let valor = null;
    if (t === "inlineStr") valor = textoDe(cuerpo);
    else if (v) {
      const s = ent(v[1]);
      valor = t === "s" ? compartidos[Number(s)] ?? "" : t === "str" || t === "e" ? s : t === "b" ? s === "1" : Number(s);
      if (t === "e") valor = { error: s };
    }
    if (valor === null || valor === "") continue;
    (filas[Number(ref[2])] ||= {})[colNum(ref[1])] = valor;
  }
  return filas;
}

// Bytes de un .xlsx → { hoja, filas } de la hoja de facturas (la que se llama "FACTURAS…", o la primera).
//   JSZip: la clase (en el navegador, cargarJSZip(); en node, la dependencia que haya).
export async function leerLibro(bytes, JSZip) {
  const zip = await JSZip.loadAsync(bytes);
  const leer = async (p) => (zip.file(p) ? zip.file(p).async("string") : "");
  const wb = await leer("xl/workbook.xml");
  if (!wb) throw new Error("El archivo no es un libro de Excel (.xlsx).");
  const rels = await leer("xl/_rels/workbook.xml.rels");
  const destino = Object.fromEntries([...rels.matchAll(/<Relationship\s[^>]*>/g)].map((m) => [(/Id="([^"]+)"/.exec(m[0]) || [])[1], (/Target="([^"]+)"/.exec(m[0]) || [])[1]]));
  const hojas = [...wb.matchAll(/<sheet\s[^>]*>/g)].map((m) => ({ nombre: ent((/name="([^"]*)"/.exec(m[0]) || [])[1] || ""), rid: (/r:id="([^"]+)"/.exec(m[0]) || [])[1] }));
  if (!hojas.length) throw new Error("El libro no tiene hojas.");
  const h = hojas.find((x) => /factura/i.test(x.nombre)) || hojas[0];
  let ruta = String(destino[h.rid] || "worksheets/sheet1.xml").replace(/^\/?xl\//, "").replace(/^\//, "");
  const compartidos = textosCompartidos(await leer("xl/sharedStrings.xml"));
  return { hoja: h.nombre.trim(), hojas: hojas.map((x) => x.nombre.trim()), filas: celdasDeHoja(await leer(`xl/${ruta}`), compartidos) };
}

// ---------- registros ----------
const normCab = (s) => String(s || "").toUpperCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/N°|Nº/g, "N").replace(/[^A-Z0-9 ]+/g, " ").replace(/\s+/g, " ").trim();
// Encabezado normalizado → campo. El orden importa: "FECHA DE RECEPCION DEL PAGO" antes que "ESTADO DE PAGO".
const CAMPOS = [
  [/^RUT$/, "rut"], [/^GUION$|^DV$/, "dv"], [/RAZON SOCIAL|^CLIENTE$/, "cliente"], [/^FACTURA$|TIPO DOC/, "tipoDTE"], [/^FOLIO$/, "folio"],
  [/FECHA DE EMISION|^EMISION$/, "emision"], [/FECHA DE VENCIMIENTO|^VENCIMIENTO$/, "vencimiento"], [/MONTO CON RETENCION/, "conRetencion"],
  [/MONTO TOTAL|^TOTAL$/, "total"], [/TIPO DE SERVICIO/, "tipoServicio"], [/^DETALLE$/, "detalle"], [/COTIZACION/, "cotizacion"], [/^OC$|ORDEN DE COMPRA/, "oc"],
  [/RECEPCION DEL PAGO|FECHA DE PAGO/, "fechaPago"], [/ESTADO/, "estadoExcel"], [/DIAS DE ATRASO/, "diasAtraso"],
];
// Filas de la hoja → [{ fila, cliente, folio, emision, total, fechaPago, estadoExcel, … }] (valores tal como vienen).
export function registrosHistorico(filas) {
  const nums = Object.keys(filas).map(Number).sort((a, b) => a - b);
  let cab = null, mapa = null;
  for (const n of nums) {
    const m = {};
    for (const [c, v] of Object.entries(filas[n])) {
      const k = normCab(v), campo = CAMPOS.find(([re]) => re.test(k))?.[1];
      if (campo && !(campo in m)) m[campo] = Number(c);
    }
    if ("folio" in m && "cliente" in m && "total" in m) { cab = n; mapa = m; break; }
  }
  if (!cab) throw new Error("No encontré la fila de encabezados (FOLIO, RAZON SOCIAL, MONTO TOTAL).");
  const out = [];
  for (const n of nums) {
    if (n <= cab) continue;
    const f = filas[n], r = { fila: n };
    for (const [campo, c] of Object.entries(mapa)) if (f[c] !== undefined) r[campo] = f[c];
    if (r.folio === undefined && r.cliente === undefined && r.total === undefined) continue;
    out.push(r);
  }
  return { encabezado: cab, columnas: Object.fromEntries(Object.entries(mapa).map(([k, c]) => [k, colLetra(c)])), registros: out };
}

// ---------- fechas ----------
const MESES = { enero: 1, febrero: 2, marzo: 3, abril: 4, mayo: 5, junio: 6, julio: 7, agosto: 8, septiembre: 9, setiembre: 9, octubre: 10, noviembre: 11, diciembre: 12 };
const iso = (y, m, d) => {
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
  return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
};
// Valor de una celda de fecha → { iso, texto (venía escrita como texto), sugerencia (fecha probable si venía mal) }.
export function parseFecha(v) {
  if (v === null || v === undefined || v === "") return { iso: "" };
  if (typeof v === "number" && v > 59 && v < 100000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
    return { iso: d.toISOString().slice(0, 10) };
  }
  const s = String(v).trim().toLowerCase();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m) return { iso: iso(+m[1], +m[2], +m[3]) || null, texto: true };
  m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/.exec(s);
  if (m) {
    const [d, mes, a] = [+m[1], +m[2], m[3]];
    if (a.length === 4) return { iso: iso(+a, mes, d), texto: true };
    if (a.length === 2) return { iso: iso(2000 + +a, mes, d), texto: true };
    // Año de 3 cifras ("206"): lo más probable es que falte un 2 ("2026").
    const sug = /^20\d$/.test(a) ? iso(+`202${a[2]}`, mes, d) : null;
    return { iso: null, texto: true, sugerencia: sug };
  }
  m = /(\d{1,2})\s+de\s+([a-záéíóú]+)\s+(?:de|del)\s+(\d{4})/.exec(s.normalize("NFD").replace(/[̀-ͯ]/g, ""));
  if (m && MESES[m[2]]) return { iso: iso(+m[3], MESES[m[2]], +m[1]), texto: true };
  return { iso: null, texto: true };
}
export const fechaCorta = (x) => { const [y, m, d] = String(x || "").split("-"); return y && d ? `${d}-${m}-${y}` : ""; };

// ---------- clientes ----------
const RUIDO = /\b(s ?a|spa|sociedad|soc|ltda|limitada|eirl|cia|compania|y|de|la|el)\b/g;
const claveCliente = (s) => normNombre(s).replace(/[^a-z0-9 ]+/g, " ").replace(RUIDO, " ").replace(/\s+/g, " ").trim();
// Cliente de la cartera que corresponde a una razón social del Excel (o null).
export function buscarCliente(nombre, clientes = []) {
  const k = claveCliente(nombre); if (!k) return null;
  return clientes.find((c) => claveCliente(c.nombre) === k)
    || clientes.find((c) => { const kc = claveCliente(c.nombre); return kc.length >= 4 && (k.startsWith(kc + " ") || kc.startsWith(k + " ")); })
    || null;
}

// ---------- centros de costo ----------
// La OC sin espacios, guiones ni la palabra "OC" ("OCE - 000009089" → "OCE000009089"); y sus dígitos sin ceros a la izquierda.
const claveOC = (s) => String(s || "").toUpperCase().replace(/\bOC\b|N°|Nº/g, "").replace(/[^A-Z0-9]/g, "");
const digitosOC = (s) => (/(\d{4,})/.exec(claveOC(s))?.[1] || "").replace(/^0+/, "");
// Números de cotización escritos en un texto ("7026P", "6926VPE_INTEGRACIÓN…", "0526P_M4TS") → ["7026", "6926", "0526"].
export function numerosCotizacion(...textos) {
  const out = new Set();
  for (const t of textos) for (const m of String(t || "").toUpperCase().matchAll(/(?<![0-9A-Z])(\d{3,4})([VPME]{1,4})(?![A-Z])/g)) out.add(m[1].padStart(4, "0"));
  return [...out];
}
const digitosNumero = (n) => (/^(\d{3,4})/.exec(String(n || "").trim())?.[1] || "").padStart(4, "0");
// Centro de costo probable de una factura del histórico: por la OC del centro, o por el número de la cotización
// ganada (escrito en la columna de cotización, el detalle o la OC). Si calza más de uno, se prefiere el del mismo
// cliente; si sigue habiendo más de uno, no se sugiere. → { centro, por: "OC" | "cotización" } | null
export function sugerirCentro({ oc, cotizacion, detalle, tipoServicio, clienteId, cliente } = {}, centros = [], cots = []) {
  const elegir = (lista, por) => {
    if (lista.length > 1) { const mismo = lista.filter((c) => (clienteId && c.clienteId === clienteId) || (cliente && normNombre(c.clienteNombre) === normNombre(cliente))); if (mismo.length) lista = mismo; }
    return lista.length === 1 ? { centro: lista[0], por } : null;
  };
  const k = claveOC(oc), d = digitosOC(oc);
  if (k) {
    const r = elegir(centros.filter((c) => c.oc && (claveOC(c.oc) === k || (d && d.length >= 4 && digitosOC(c.oc) === d))), "OC");
    if (r) return r;
  }
  const nums = numerosCotizacion(cotizacion, detalle, oc, tipoServicio);
  if (nums.length) {
    const numeroDe = (c) => c.numero || cots.find((q) => q.id === c.cotId)?.numero || String(c.codigo || "").replace(/^CC-/i, "");
    return elegir(centros.filter((c) => nums.includes(digitosNumero(numeroDe(c)))), "cotización");
  }
  return null;
}
export const datosCentro = (cc) => (cc ? { centroId: cc.id, centro: cc.codigo || "", centroNombre: cc.nombre || "", jefe: cc.jefe || "" } : { centroId: "", centro: "", centroNombre: "", jefe: "" });

// ---------- preparación ----------
const fmtPesos = (n) => "$ " + new Intl.NumberFormat("es-CL").format(Math.round(n));
const limpiaTexto = (v, max = 200) => String(v ?? "").replace(/["“”]/g, "").replace(/\s+/g, " ").trim().slice(0, max);
const entero = (v) => (typeof v === "number" ? v : Number(String(v ?? "").replace(/[$.\s]/g, "").replace(",", ".")));

// Registros del Excel → lo que se cargaría, con los problemas de cada fila y el cuadre contra el Excel.
//   opts: { hoy, plazoDias, iva, clientes (cartera), asignar ({ razón social → id de cliente | "" }),
//           existentes (facturas ya en Finanzas), pagos (pagos ya en Finanzas), correcciones ({ fila: { emision, fechaPago } }), quien ({ email, name }),
//           centros, cots (para sugerir el centro de costo), centroElegido ({ fila: id de centro | "" }: lo que eligieron a mano) }
// → { filas: [{ fila, folio, cliente, clienteId, emision, total, fechaPago, estado, accion, problemas, factura, pago }], cuadre, clientes }
//   accion: "cargar" | "pagar" (factura del histórico ya cargada a la que se le agrega el pago) | "error" | "existe"
//   En "pagar", factura es la que ya está en Finanzas y pago trae su facturaId.
export function prepararImportacion(registros, opts = {}) {
  const hoy = opts.hoy, plazo = Number(opts.plazoDias ?? FIN_DEFAULTS.plazoPagoDias), iva = Number(opts.iva ?? FIN_DEFAULTS.iva);
  const asignar = opts.asignar || {}, correcciones = opts.correcciones || {}, clientes = opts.clientes || [];
  const existentes = new Map((opts.existentes || []).filter((f) => !f.anulada && f.folio).map((f) => [String(f.folio), f]));
  const conPagos = new Set((opts.pagos || []).map((p) => p.facturaId));
  const vistos = {};
  for (const r of registros) { const k = String(r.folio ?? "").trim(); if (k) vistos[k] = (vistos[k] || 0) + 1; }
  const porNombre = {};
  const filas = registros.map((r) => {
    const p = [], err = (msg) => p.push({ nivel: "error", msg }), aviso = (msg) => p.push({ nivel: "aviso", msg });
    const corr = correcciones[r.fila] || {};
    const folio = Number.isInteger(entero(r.folio)) && entero(r.folio) > 0 ? String(entero(r.folio)) : "";
    if (!folio) err("Folio vacío o no numérico.");
    else if (vistos[folio] > 1) err(`El folio ${folio} aparece ${vistos[folio]} veces en el archivo.`);
    const cliente = limpiaTexto(r.cliente, 120);
    if (!cliente) err("Falta la razón social.");
    const total = Math.round(entero(r.total));
    if (!(total > 0)) err("El monto total no es un número mayor que cero.");

    const fe = corr.emision ? { iso: corr.emision } : parseFecha(r.emision);
    if (!fe.iso) err(fe.sugerencia ? `Fecha de emisión «${r.emision}» no válida (¿${fechaCorta(fe.sugerencia)}?).` : `Fecha de emisión «${r.emision ?? ""}» no válida.`);
    else if (fe.texto && !corr.emision) aviso(`Fecha de emisión escrita como texto: se leyó ${fechaCorta(fe.iso)}.`);
    const fp = corr.fechaPago !== undefined ? { iso: corr.fechaPago } : parseFecha(r.fechaPago);
    let fechaPago = fp.iso || "";
    if (fp.iso === null && fp.sugerencia) { fechaPago = fp.sugerencia; aviso(`Fecha de pago «${r.fechaPago}»: se usó ${fechaCorta(fp.sugerencia)}. Corrígela si no corresponde.`); }
    else if (fp.iso === null) err(`Fecha de pago «${r.fechaPago}» no válida.`);
    if (fe.iso && hoy && fe.iso > hoy) err(`La fecha de emisión ${fechaCorta(fe.iso)} es futura.`);
    if (fe.iso && fechaPago && fechaPago < fe.iso) err(`El pago (${fechaCorta(fechaPago)}) es anterior a la emisión (${fechaCorta(fe.iso)}).`);
    if (fechaPago && hoy && fechaPago > hoy) err(`La fecha de pago ${fechaCorta(fechaPago)} es futura.`);

    // Cliente de la cartera: el elegido a mano, o el que calza por nombre.
    let cli = null;
    if (cliente in asignar) cli = clientes.find((c) => c.id === asignar[cliente]) || null;
    else cli = buscarCliente(cliente, clientes);
    if (cliente) porNombre[cliente] ||= { nombre: cliente, clienteId: cli?.id || "", sugerido: buscarCliente(cliente, clientes)?.id || "", n: 0, total: 0 };
    if (cliente) { porNombre[cliente].n++; porNombre[cliente].total += total > 0 ? total : 0; }

    const neto = Math.round(total / (1 + iva / 100));
    const conRet = Math.round(entero(r.conRetencion));
    const detalle = limpiaTexto(r.detalle), tipoServicio = limpiaTexto(r.tipoServicio, 80);
    const factura = {
      origen: ORIGEN_HISTORICO, centroId: "", centro: "", centroNombre: "", cliente: cli?.nombre || cliente, clienteId: cli?.id || "", razonSocialExcel: cliente,
      numeroEP: 0, estadoPago: limpiaTexto(detalle || tipoServicio || "Factura", 120), porcentaje: "", moneda: "CLP", netoCentro: neto,
      folio, fechaEmision: fe.iso || "", plazoDias: plazo, fechaVencimiento: fe.iso ? vencimientoFactura(fe.iso, plazo) : "", ivaPct: iva, neto, iva: total - neto, total,
      oc: limpiaTexto(r.oc, 60).replace(/\s*-\s*/g, "-"), cotizacion: limpiaTexto(r.cotizacion, 80), tipoServicio, detalle,
      tipoDTE: r.tipoDTE ? String(r.tipoDTE) : "", filaExcel: r.fila,
      ...(conRet > 0 && conRet < total ? { montoConRetencion: conRet, retencion: total - conRet, retencionPct: Math.round((total - conRet) / neto * 1000) / 10 } : {}),
      ...(opts.quien ? { importadoPor: opts.quien.email, importadoNombre: opts.quien.name } : {}),
    };
    // Centro de costo: el elegido a mano, o el sugerido por OC o número de cotización.
    const sug = sugerirCentro({ oc: r.oc, cotizacion: r.cotizacion, detalle: r.detalle, tipoServicio: r.tipoServicio, clienteId: cli?.id, cliente }, opts.centros || [], opts.cots || []);
    const elegido = opts.centroElegido && r.fila in opts.centroElegido ? (opts.centros || []).find((c) => c.id === opts.centroElegido[r.fila]) || null : sug?.centro || null;
    Object.assign(factura, datosCentro(elegido));
    const pago = fechaPago ? { folio, centroId: factura.centroId, centro: factura.centro, fecha: fechaPago, monto: factura.retencion ? total - factura.retencion : total, medio: MEDIO_HISTORICO, referencia: `Excel histórico, fila ${r.fila}`,
      verificado: true, historico: true, ...(opts.quien ? { confirmadoPor: opts.quien.email, confirmadoNombre: opts.quien.name } : {}) } : null;

    const e = fe.iso && total > 0 ? estadoFactura({ ...factura, id: "x" }, pago ? [{ ...pago, facturaId: "x" }] : [], hoy) : null;
    if (e?.estado === ESTADOS_FACT.VENCIDA) {
      if (fe.iso < (opts.revisarAntesDe || REVISAR_ANTES_DE)) { factura.porRevisar = true; aviso(`Vencida hace ${e.diasVencida} días: queda «por revisar», sin aviso por correo, hasta encontrar el pago.`); }
      else aviso(`Vencida hace ${e.diasVencida} días: entra en el correo diario de avisos.`);
    }
    const estExcel = String(r.estadoExcel || "").trim().toUpperCase();
    const estApp = !e ? "" : e.estado === ESTADOS_FACT.PAGADA ? "PAGADA" : e.estado === ESTADOS_FACT.VENCIDA ? "VENCIDA" : "PENDIENTE";
    if (estExcel && estApp && estExcel !== estApp) aviso(`En el Excel dice ${estExcel}; con las fechas queda ${estApp}.`);
    if (conRet > 0 && conRet < total) aviso(`Retención del mandante de ${fmtPesos(total - conRet)} (${factura.retencionPct} % del neto): queda por cobrar aparte.`);
    else if (conRet >= total && total > 0) aviso("El monto con retención no es menor que el total: no se toma como retención.");

    let accion = p.some((x) => x.nivel === "error") ? "error" : "cargar";
    let fact = factura, pg = pago;
    const ya = folio ? existentes.get(folio) : null;
    if (ya) {
      // Ya está en Finanzas. Si es del histórico, no tiene pagos registrados y el Excel ya trae la fecha de pago, se agrega.
      if (ya.origen === ORIGEN_HISTORICO && pago && !conPagos.has(ya.id) && accion !== "error" && Math.round(Number(ya.total)) === total) {
        accion = "pagar"; fact = ya; pg = { ...pago, facturaId: ya.id, centroId: ya.centroId || "", centro: ya.centro || "" };
        p.length = 0; aviso(`Ya está en Finanzas: se le agrega el pago del ${fechaCorta(fechaPago)}.`);
      } else { accion = "existe"; p.length = 0; }
    }
    return { fila: r.fila, folio, cliente, clienteId: cli?.id || "", centroId: factura.centroId, sugerido: sug ? { id: sug.centro.id, por: sug.por } : null, emision: fe.iso || "", emisionTexto: fe.iso ? "" : String(r.emision ?? ""), total: total > 0 ? total : 0,
      retencion: e?.retencion || 0, fechaPagoTexto: fp.iso === null ? String(r.fechaPago ?? "") : "",
      fechaPago, estadoExcel: estExcel, estado: e?.estado || "", diasVencida: e?.diasVencida || 0, accion, problemas: p, factura: fact, pago: pg };
  });

  // Cuadre: lo que dice el Excel (columna de estado) contra lo que calcula Finanzas con las fechas.
  const suma = (lista) => lista.reduce((s, x) => s + x.total, 0);
  const excel = { n: filas.length, facturado: suma(filas), pagada: suma(filas.filter((x) => x.estadoExcel === "PAGADA")),
    pendiente: suma(filas.filter((x) => x.estadoExcel === "PENDIENTE")), vencida: suma(filas.filter((x) => x.estadoExcel === "VENCIDA")) };
  const ok = filas.filter((x) => x.estado);
  const app = { n: ok.length, facturado: suma(ok), pagada: suma(ok.filter((x) => x.estado === ESTADOS_FACT.PAGADA)),
    pendiente: suma(ok.filter((x) => x.estado === ESTADOS_FACT.EMITIDA)), vencida: suma(ok.filter((x) => x.estado === ESTADOS_FACT.VENCIDA)),
    retencion: ok.reduce((s, x) => s + x.retencion, 0) };
  const cuenta = (a) => filas.filter((x) => x.accion === a).length;
  return { filas, cuadre: { excel, app }, conteo: { cargar: cuenta("cargar"), pagar: cuenta("pagar"), error: cuenta("error"), existe: cuenta("existe"),
    avisos: filas.filter((x) => x.accion === "cargar" && x.problemas.length).length }, clientes: Object.values(porNombre).sort((a, b) => b.total - a.total) };
}

// Folios que faltan en la secuencia (pueden ser notas de crédito, anuladas o facturas no anotadas).
export function foliosFaltantes(filas) {
  const s = new Set(filas.map((x) => Number(x.folio)).filter(Boolean));
  if (!s.size) return [];
  const min = Math.min(...s), max = Math.max(...s), out = [];
  for (let i = min; i <= max; i++) if (!s.has(i)) out.push(i);
  return out;
}
