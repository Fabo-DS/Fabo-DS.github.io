// Gestión de cotizaciones: modelo de datos, cálculos, alertas y acceso a SharePoint.
//
// Parte pura (se prueba con `node --test cotizaciones/tests/datos.test.mjs`):
//   ESTADOS, calcular, fmtMonto, numeración (siguienteCorrelativo, asignarNumero), validar, alertas, resumen,
//   registro, nuevaDesdePlantilla, centroDesdeCot, plazoHitos, permisosCot, puedeEditar, unirClientes.
// Parte SharePoint:
//   CotStore (cuatro listas del sitio, ver /config/cotizaciones.js)   MockCotStore (modo ?demo=1)
//
// Cada lista guarda unas pocas columnas de texto para filtrar y ver en SharePoint, y el resto
// del registro como JSON en la columna de varias líneas "Datos".

import { SpList, normEmail, ROLES } from "../sharepoint/roles.js";
import { ProjectRegistry } from "../sharepoint/proyectos.js";
import { clientesConfig, COLS_CLIENTES, clienteDeItem, clienteACampos, validarCliente, unirClientes } from "../clientes/datos.js";
// La cartera de clientes es una sola para toda la plataforma (/clientes/, pedido de Fabian 2026-12-06).
export { validarCliente, unirClientes };

export const CFG_DEFAULTS = {
  hostname: "abscontrolcl.sharepoint.com", sitio: "/sites/Cotizaciones",
  listas: { clientes: "Clientes", plantillas: "PlantillasCotizacion", cotizaciones: "Cotizaciones", equipo: "CotizacionesEquipo", centros: "CentrosCosto" },
  // Correlativo con que parte cada año (dos dígitos del año → número). Sin dato, el año parte en 1.
  numeracion: { inicial: {} },
  // Carpeta donde se crea el proyecto de Control documental al ganar una oferta (biblioteca del sitio Cotizaciones).
  proyectos: { carpeta: "Proyectos" },
  monedas: [
    { codigo: "CLP", nombre: "Pesos chilenos", simbolo: "$", decimales: 0 },
    { codigo: "UF", nombre: "Unidades de fomento", simbolo: "UF", decimales: 2 },
    { codigo: "USD", nombre: "Dólares", simbolo: "US$", decimales: 2 },
  ],
  monedaPorDefecto: "UF", iva: 19, validezDias: 30,
  alertas: { sinRespuestaDias: 7, validezAvisoDias: 5, borradorAntiguoDias: 14 },
  empresa: { nombre: "Absolute Control", razonSocial: "Absolute Control Spa", rut: "", direccion: "", giro: "" },
  plantillaWord: "/cotizaciones/plantilla-absolute.docx",
  carpetaDocumentos: "Ofertas",
  // Imágenes de las secciones con imágenes: biblioteca del sitio Cotizaciones, <carpetaImagenes>/<AAAA-MM>/.
  carpetaImagenes: "Ofertas/Imagenes",
};
// Sitio donde van las listas con montos de los proyectos ganados (CentrosCosto y GastosCC): el de administración,
// por la regla del repo (CLAUDE.md). Se lee de /config/sitio-admin.js; sin ese archivo queda vacío y las listas
// avisan del error en vez de usar otro sitio.
export const sitioAdmin = () => (typeof window !== "undefined" && window.ABSOLUTE_SITIO_ADMIN?.sitio) || "";
export function cotConfig() {
  const w = (typeof window !== "undefined" && window.ABSOLUTE_COTIZACIONES) || {};
  return { ...CFG_DEFAULTS, sitioCentros: sitioAdmin(), ...w, listas: { ...CFG_DEFAULTS.listas, ...(w.listas || {}) },
    numeracion: { ...CFG_DEFAULTS.numeracion, ...(w.numeracion || {}) }, proyectos: { ...CFG_DEFAULTS.proyectos, ...(w.proyectos || {}) },
    alertas: { ...CFG_DEFAULTS.alertas, ...(w.alertas || {}) }, empresa: { ...CFG_DEFAULTS.empresa, ...(w.empresa || {}) } };
}

// ---------- estados ----------
export const ESTADOS = { BORRADOR: "Borrador", ENVIADA: "Enviada", NEGOCIACION: "En negociación", GANADA: "Ganada", PERDIDA: "Perdida", DESISTIDA: "Desistida" };
export const ESTADO_LIST = Object.values(ESTADOS);
export const ABIERTAS = [ESTADOS.BORRADOR, ESTADOS.ENVIADA, ESTADOS.NEGOCIACION];
export const esAbierta = (c) => ABIERTAS.includes(c.estado);
// Acceso a Cotizaciones (se asigna en Gestión de usuarios, lista CotizacionesEquipo):
//   Administrador     ve y edita todo, también las privadas de otros.
//   Jefe de proyecto  con acceso: ve las de sus clientes asignados (sin clientes = todos), edita las que ve,
//                     crea clientes y plantillas.
//   Ingeniero         con acceso: sólo ve las de sus clientes asignados y las suyas; edita sólo las suyas.
//   Sin acceso        no ve la aplicación.
// Una cotización privada sólo la ven quien la creó (responsable) y los administradores.
export const ROLES_COTIZAN = [ROLES.INGENIERO, ROLES.JEFE];
export const ACCESO_INFO = {
  [ROLES.INGENIERO]: "Ve sólo las cotizaciones de los clientes asignados y las suyas; edita sólo las suyas.",
  [ROLES.JEFE]: "Ve las cotizaciones de los clientes asignados (ninguno marcado = todos) y las puede editar; crea clientes y plantillas.",
  [ROLES.ADMIN]: "Siempre tiene acceso: ve y edita todas, también las privadas.",
};

// ---------- fechas (texto AAAA-MM-DD, hora local) ----------
export const hoyISO = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const aFecha = (s) => { const [y, m, d] = String(s).slice(0, 10).split("-").map(Number); return new Date(y, (m || 1) - 1, d || 1); };
export function sumarDias(iso, n) { const d = aFecha(iso); d.setDate(d.getDate() + Number(n || 0)); return hoyISO(d); }
export function diasEntre(desde, hasta) { return Math.round((aFecha(hasta) - aFecha(desde)) / 86400000); }
export const vencimiento = (c) => (c.fechaEmision ? sumarDias(c.fechaEmision, c.validezDias ?? 30) : "");

// ---------- montos ----------
export const monedaDe = (codigo, cfg = CFG_DEFAULTS) => cfg.monedas.find((m) => m.codigo === codigo) || { codigo, simbolo: codigo, decimales: 2 };
export function fmtMonto(n, codigo, cfg = CFG_DEFAULTS, { simbolo = true } = {}) {
  const m = monedaDe(codigo, cfg);
  const txt = new Intl.NumberFormat("es-CL", { minimumFractionDigits: m.decimales, maximumFractionDigits: m.decimales }).format(Number(n) || 0);
  if (!simbolo) return txt;
  return m.simbolo === "$" || m.simbolo === "US$" || m.simbolo === "€" ? `${m.simbolo} ${txt}` : `${txt} ${m.simbolo}`;
}
// Redondeo decimal sin el error de coma flotante (39.425 → 39.43).
const redondear = (n, dec) => Number(`${Math.round(Number(`${Number(n) || 0}e${dec}`))}e-${dec}`);
export const totalItem = (it) => (Number(it.cantidad) || 0) * (Number(it.precio) || 0);
export const itemCuenta = (it) => !it.opcional || it.incluido;

// Subtotal de los ítems que cuentan (los opcionales sólo si se incluyeron), descuento, IVA y total.
export function calcular(c, cfg = CFG_DEFAULTS) {
  const dec = monedaDe(c.moneda, cfg).decimales;
  const items = c.items || [];
  const subtotal = redondear(items.filter(itemCuenta).reduce((s, it) => s + totalItem(it), 0), dec);
  const opcionales = redondear(items.filter((it) => !itemCuenta(it)).reduce((s, it) => s + totalItem(it), 0), dec);
  const descuento = redondear(subtotal * (Number(c.descuentoPct) || 0) / 100, dec);
  const neto = redondear(subtotal - descuento, dec);
  const iva = redondear(neto * (Number(c.ivaPct ?? cfg.iva) || 0) / 100, dec);
  return { subtotal, descuento, neto, iva, total: redondear(neto + iva, dec), opcionales };
}

// ---------- hitos ----------
// hitos: [{ nombre, inicio (semana, desde 1), duracion (semanas), pago (%) , obligatorio }]
export function plazoHitos(hitos = []) {
  return hitos.reduce((m, h) => Math.max(m, (Number(h.inicio) || 1) - 1 + (Number(h.duracion) || 0)), 0);
}
export const pagosHitos = (hitos = []) => hitos.reduce((s, h) => s + (Number(h.pago) || 0), 0);

// ---------- numeración ----------
// N° de oferta = correlativo del año (2 dígitos o más) + 2 dígitos del año + letras del tipo de proyecto,
// pegado: 7026VP es la oferta 70 del 2026, de venta de suministro y programación. El correlativo vuelve
// a 1 cada año. Cada cotización lleva además su revisión (0, 1, 2…), que no cambia el número.
export const TIPOS = [
  { letra: "V", nombre: "Venta de suministro" },
  { letra: "P", nombre: "Servicio de programación" },
  { letra: "M", nombre: "Servicio de montaje y electricidad" },
  { letra: "E", nombre: "Servicio de ingeniería y asesoría" },
];
// Letras sin repetir y siempre en el orden V, P, M, E.
export const ordenarTipos = (t) => TIPOS.map((x) => x.letra).filter((l) => String(t || "").toUpperCase().includes(l)).join("");
export const anioDe = (iso) => String(iso || hoyISO()).slice(2, 4);
export const armarNumero = ({ correlativo, anio, tipos }) => (Number(correlativo) > 0 ? `${String(Number(correlativo)).padStart(2, "0")}${anio}${ordenarTipos(tipos)}` : "");
// { correlativo, anio, tipos } de una cotización. Las antiguas sólo tienen "numero" (ej. 6926): se lee
// como correlativo + año sólo si el año coincide con la fecha de emisión; si no, no cuenta (null).
export function partesNumero(c) {
  if (Number(c.correlativo) > 0) return { correlativo: Number(c.correlativo), anio: String(c.anio || anioDe(c.fechaEmision)), tipos: ordenarTipos(c.tipos) };
  const m = /^(\d+)(\d{2})([A-Z]*)$/.exec(String(c.numero || "").trim().toUpperCase());
  if (!m || (c.fechaEmision && m[2] !== anioDe(c.fechaEmision))) return null;
  return { correlativo: Number(m[1]), anio: m[2], tipos: ordenarTipos(c.tipos ?? m[3]) };
}
export const mismaOferta = (a, b) => { const x = partesNumero(a), y = partesNumero(b);
  return x && y ? x.correlativo === y.correlativo && x.anio === y.anio : String(a.numero || "") === String(b.numero || "") && !!a.numero; };
// Siguiente correlativo libre del año: el mayor usado + 1, nunca bajo el inicial configurado para ese año.
export function siguienteCorrelativo(cots, anio, cfg = CFG_DEFAULTS) {
  const max = cots.reduce((m, c) => { const p = partesNumero(c); return p && p.anio === anio ? Math.max(m, p.correlativo) : m; }, 0);
  return Math.max(max + 1, Number(cfg.numeracion?.inicial?.[anio]) || 1);
}
// Completa correlativo, año y número de una cotización. Una nueva sin correlativo toma el siguiente libre.
export function asignarNumero(c, cots = [], cfg = CFG_DEFAULTS) {
  const p = partesNumero(c);
  // Una ya guardada con un número que no sigue la regla (de antes) lo conserva: no se renumera sola.
  if (!p && c.id && c.numero) { c.tipos = ordenarTipos(c.tipos); return c; }
  // Una antigua cargada a mano conserva el N° tal como se envió (los tipos no le cambian las letras).
  if (c.antigua && c.numero) { c.tipos = ordenarTipos(c.tipos); return c; }
  const anio = p?.anio || anioDe(c.fechaEmision);
  const correlativo = p?.correlativo || siguienteCorrelativo(cots.filter((x) => x.id !== c.id), anio, cfg);
  const tipos = ordenarTipos(c.tipos ?? p?.tipos);
  return Object.assign(c, { correlativo, anio, tipos, numero: armarNumero({ correlativo, anio, tipos }) });
}
// Número para mostrar mientras una nueva aún no se guarda (el definitivo se toma al guardar).
export function numeroProvisorio(c, cots = [], cfg = CFG_DEFAULTS) {
  if (c.numero && partesNumero(c)) return armarNumero({ ...partesNumero(c), tipos: c.tipos ?? partesNumero(c).tipos });
  const anio = anioDe(c.fechaEmision);
  return armarNumero({ correlativo: siguienteCorrelativo(cots, anio, cfg), anio, tipos: c.tipos });
}
export const numeroCompleto = (c) => `N°${c.numero || "—"} Rev.${c.revision ?? 0}`;

// Categorías de los ítems: se suman por separado en la "Vista general de pago" del Word.
export const CATEGORIAS = ["Servicios", "Materiales", "Equipos"];
export function porCategoria(c) {
  const out = Object.fromEntries(CATEGORIAS.map((k) => [k, 0]));
  for (const it of c.items || []) if (itemCuenta(it)) out[CATEGORIAS.includes(it.categoria) ? it.categoria : "Servicios"] += totalItem(it);
  return out;
}

// ---------- tipos de sección ----------
// Una sección es de texto (por defecto), con tabla o con imágenes. Las dos últimas también llevan texto, que va antes.
//   tabla: { numerar: true, columnas: ["Descripción", …], filas: [["…", …], …] }   (numerar agrega la columna N°)
//   imagenes: [{ id, archivo (id del archivo en SharePoint), ruta, nombre, ancho, alto (px), titulo, anchoCm, borde }]
export const TIPOS_SECCION = [
  { tipo: "texto", nombre: "Texto" },
  { tipo: "tabla", nombre: "Con tabla" },
  { tipo: "imagen", nombre: "Con imágenes" },
];
export const IMG_ANCHO = { min: 3, max: 16, defecto: 12 };
export const tipoSeccion = (s) => (s?.tipo === "tabla" || s?.tipo === "imagen" ? s.tipo : "texto");
export const tablaVacia = () => ({ numerar: true, columnas: ["Descripción", "Cantidad"], filas: [["", ""]] });
// Deja la sección con la estructura de su tipo (sin borrar lo que ya tenía de otro tipo).
export function normalizarSeccion(s) {
  const t = tipoSeccion(s);
  if (t === "tabla") {
    const tb = s.tabla && Array.isArray(s.tabla.columnas) && s.tabla.columnas.length ? s.tabla : (s.tabla = tablaVacia());
    tb.filas = (Array.isArray(tb.filas) ? tb.filas : []).map((f) => tb.columnas.map((_, j) => String((f || [])[j] ?? "")));
    tb.numerar = tb.numerar !== false;
  }
  if (t === "imagen" && !Array.isArray(s.imagenes)) s.imagenes = [];
  return s;
}
export function nuevaSeccion(tipo = "texto") {
  const s = { id: uid("s"), titulo: "Nueva sección", texto: "", obligatoria: false, incluida: true };
  if (tipo !== "texto") s.tipo = tipo;
  return normalizarSeccion(s);
}
// Filas con algo escrito (las vacías no salen en el Word).
export const filasConTexto = (tb) => (tb?.filas || []).filter((f) => f.some((x) => String(x || "").trim()));
export function seccionConContenido(s) {
  if (String(s.texto || "").trim()) return true;
  const t = tipoSeccion(s);
  if (t === "tabla") return filasConTexto(s.tabla).length > 0;
  if (t === "imagen") return (s.imagenes || []).some((im) => im.archivo);
  return false;
}
// Ruta de una imagen nueva en la biblioteca del sitio Cotizaciones.
export const rutaImagen = (nombre, cfg = CFG_DEFAULTS, hoy = hoyISO()) =>
  [cfg.carpetaImagenes || "Ofertas/Imagenes", hoy.slice(0, 7)].join("/") + "/" + String(nombre).replace(/[^A-Za-z0-9_.-]+/g, "_");

// ---------- validación ----------
// Lo obligatorio para descargar el Word o enviar: cliente, título, contacto, al menos un ítem con precio,
// todas las secciones obligatorias con texto y los hitos obligatorios con duración.
export function validar(c) {
  const f = [];
  if (!String(c.titulo || "").trim()) f.push("Falta el título de la cotización.");
  if (!c.clienteId && !String(c.clienteNombre || "").trim()) f.push("Falta el cliente.");
  if (!ordenarTipos(c.tipos)) f.push("Falta el tipo de proyecto (V, P, M o E).");
  if (!String(c.contacto?.nombre || "").trim()) f.push("Falta la persona de contacto del cliente.");
  if (!(c.items || []).some((it) => itemCuenta(it) && totalItem(it) > 0)) f.push("La tabla de precios no tiene ítems con precio.");
  for (const it of c.items || []) if (itemCuenta(it) && !String(it.descripcion || "").trim()) { f.push("Hay ítems de precio sin descripción."); break; }
  for (const s of c.secciones || []) {
    if (s.obligatoria && !seccionConContenido(s)) f.push(`La sección obligatoria "${s.titulo}" está vacía.`);
  }
  for (const h of c.hitos || []) {
    if (h.obligatorio && !(Number(h.duracion) > 0)) f.push(`El hito obligatorio "${h.nombre}" no tiene duración.`);
  }
  const pagos = pagosHitos(c.hitos);
  if ((c.hitos || []).some((h) => Number(h.pago)) && Math.abs(pagos - 100) > 0.01) f.push(`Los pagos por hito suman ${pagos}% (deben sumar 100%).`);
  return f;
}

// ---------- alertas ----------
// Devuelve [{ tipo, nivel: "vencida" | "hoy" | "proxima", fecha, cotId, numero, texto }], las más urgentes primero.
export function alertas(cots, hoy = hoyISO(), cfg = CFG_DEFAULTS, { horizonte = 14 } = {}) {
  const a = cfg.alertas || CFG_DEFAULTS.alertas, out = [];
  const nivel = (fecha) => { const d = diasEntre(hoy, fecha); return d < 0 ? "vencida" : d === 0 ? "hoy" : "proxima"; };
  const push = (c, tipo, fecha, texto) => {
    const d = diasEntre(hoy, fecha);
    if (d > horizonte) return;
    out.push({ tipo, nivel: nivel(fecha), fecha, dias: d, cotId: c.id, numero: c.numero, cliente: c.clienteNombre, texto });
  };
  for (const c of cots) {
    for (const r of c.alertas || []) if (!r.hecha && r.fecha) push(c, "recordatorio", r.fecha, r.nota || "Recordatorio");
    if (!esAbierta(c)) continue;
    if (c.fechaSeguimiento) push(c, "seguimiento", c.fechaSeguimiento, "Seguimiento con el cliente");
    if (c.estado !== ESTADOS.BORRADOR && c.fechaEmision) {
      const v = vencimiento(c), d = diasEntre(hoy, v);
      if (d < 0) push(c, "validez", v, "Venció la validez de la oferta");
      else if (d <= a.validezAvisoDias) push(c, "validez", v, d === 0 ? "La validez vence hoy" : `La validez vence en ${d} día${d === 1 ? "" : "s"}`);
    }
    if (c.estado === ESTADOS.ENVIADA && c.fechaEnvio && !(c.fechaSeguimiento && c.fechaSeguimiento >= hoy)) {
      const d = diasEntre(c.fechaEnvio, hoy);
      if (d > a.sinRespuestaDias) push(c, "sin-respuesta", sumarDias(c.fechaEnvio, a.sinRespuestaDias), `Enviada hace ${d} días sin seguimiento`);
    }
    if (c.estado === ESTADOS.BORRADOR && c.creado) {
      const d = diasEntre(String(c.creado).slice(0, 10), hoy);
      if (d > a.borradorAntiguoDias) push(c, "borrador", sumarDias(String(c.creado).slice(0, 10), a.borradorAntiguoDias), `Borrador sin enviar hace ${d} días`);
    }
  }
  const peso = { vencida: 0, hoy: 1, proxima: 2 };
  return out.sort((x, y) => peso[x.nivel] - peso[y.nivel] || x.fecha.localeCompare(y.fecha) || String(x.numero).localeCompare(String(y.numero)));
}

// ---------- resumen (dashboard) ----------
// Cifras del año en curso (o de "desde") y montos abiertos agrupados por moneda.
export function resumen(cots, { hoy = hoyISO(), desde = `${hoy.slice(0, 4)}-01-01`, cfg = CFG_DEFAULTS } = {}) {
  const porEstado = Object.fromEntries(ESTADO_LIST.map((e) => [e, 0]));
  const abiertoPorMoneda = {}, ganadoPorMoneda = {};
  let ganadas = 0, perdidas = 0, emitidas = 0;
  for (const c of cots) {
    porEstado[c.estado] = (porEstado[c.estado] || 0) + 1;
    const total = calcular(c, cfg).neto;
    if (esAbierta(c) && c.estado !== ESTADOS.BORRADOR) abiertoPorMoneda[c.moneda] = (abiertoPorMoneda[c.moneda] || 0) + total;
    const f = c.fechaCierre || c.fechaEmision || String(c.creado || "").slice(0, 10);
    if (c.fechaEmision && c.fechaEmision >= desde && c.estado !== ESTADOS.BORRADOR) emitidas++;
    if (f >= desde) {
      if (c.estado === ESTADOS.GANADA) { ganadas++; ganadoPorMoneda[c.moneda] = (ganadoPorMoneda[c.moneda] || 0) + total; }
      if (c.estado === ESTADOS.PERDIDA) perdidas++;
    }
  }
  const abiertas = ABIERTAS.reduce((s, e) => s + porEstado[e], 0);
  return { porEstado, abiertas, emitidas, ganadas, perdidas, tasaExito: ganadas + perdidas ? ganadas / (ganadas + perdidas) : null, abiertoPorMoneda, ganadoPorMoneda };
}

// ---------- plantillas ----------
let nId = 0;
export const uid = (p = "x") => `${p}${Date.now().toString(36)}${(nId++).toString(36)}${Math.random().toString(36).slice(2, 6)}`;

// Textos de una oferta técnico-económica de Absolute (tomados de la oferta N°6926, 2026-10-27).
// {cliente} y {proyecto} se reemplazan al generar el Word.
export const TEXTOS_BASE = {
  introduccion: "Absolute Control es una empresa nacional que posee profesionales con más de 10 años de experiencia en el área de electricidad, instrumentación y programación de PLC de renombradas marcas a nivel industrial.\n\nContamos con certificación SEC clase A y con una sólida trayectoria en proyectos industriales y mineros a gran escala, por lo cual garantizamos que la entrega de productos y servicios a nuestros clientes será de calidad sólida y bajo normativas de clase mundial.\n\nLa presente oferta técnico-económica responde a la solicitud de cotización por parte de {cliente}, por los servicios de “{proyecto}”.",
  alcances: "La presente oferta considera la ejecución de los siguientes servicios, de acuerdo con lo solicitado por el cliente:",
  responsabilidades: "El cliente será responsable de proporcionar todas las condiciones necesarias para la correcta ejecución de los servicios ofertados, incluyendo, pero no limitándose a:\n- Acceso oportuno y seguro a las instalaciones donde se ejecutarán los trabajos.\n- Entrega de información técnica veraz, completa y actualizada relacionada con las instalaciones, equipos y sistemas intervenidos.\n- Obtención de permisos internos, autorizaciones y coordinaciones necesarias para la ejecución de los trabajos.\n- Disponibilidad de energía eléctrica, puntos de conexión y condiciones operativas adecuadas cuando el servicio así lo requiera.\n- Designación de un representante técnico o contraparte para coordinación y toma de decisiones durante la ejecución del servicio.\n\nCualquier retraso, sobrecosto o imposibilidad de ejecución derivada del incumplimiento de estas responsabilidades podrá impactar en los plazos y valores originalmente ofertados.",
  exclusiones: "Se excluye todo suministro o servicio no especificado en la presente oferta dentro de los cuales se considera la exclusión de:\n- Dispositivos, equipos o materiales no descritos en la oferta.\n- Servicios adicionales no especificados en los alcances definidos.",
};

// ---------- registro ----------
// Vigencia de una oferta: { nivel: "ok" | "proxima" | "vencida" | "cerrada", dias, vence }.
// "proxima" = vence en avisoDias días o menos.
export function vigencia(c, hoy = hoyISO(), avisoDias = 7) {
  const vence = vencimiento(c);
  if (!esAbierta(c)) return { nivel: "cerrada", dias: null, vence };
  if (!vence) return { nivel: "ok", dias: null, vence };
  const dias = diasEntre(hoy, vence);
  return { nivel: dias < 0 ? "vencida" : dias <= avisoDias ? "proxima" : "ok", dias, vence };
}
export const textoVigencia = (v) => v.nivel === "cerrada" ? "Cerrada" : v.dias === null ? "—" : v.dias < -1 ? `Vencida hace ${-v.dias} días`
  : v.dias === -1 ? "Venció ayer" : v.dias === 0 ? "Vence hoy" : v.dias === 1 ? "Mañana" : `${v.dias} días`;
// Filas del registro (una por oferta, la última revisión) con totales por moneda.
// filtro: { anio: "26" | "", tipo: "V" | "", estado: "" | "abiertas" | estado, cliente: "" }
export function registro(cots, { hoy = hoyISO(), cfg = CFG_DEFAULTS, filtro = {}, avisoDias = 7 } = {}) {
  const ultima = new Map();
  for (const c of cots) {
    const p = partesNumero(c), k = p ? `${p.anio}-${p.correlativo}` : `n-${c.numero || c.id}`;
    const prev = ultima.get(k);
    if (!prev || Number(c.revision ?? 0) > Number(prev.revision ?? 0)) ultima.set(k, c);
  }
  const filas = [...ultima.values()].map((c) => ({ c, p: partesNumero(c), v: vigencia(c, hoy, avisoDias), neto: calcular(c, cfg).neto }))
    .filter(({ c, p }) => (!filtro.anio || (p?.anio || anioDe(c.fechaEmision)) === filtro.anio)
      && (!filtro.tipo || ordenarTipos(c.tipos ?? p?.tipos).includes(filtro.tipo))
      && (!filtro.cliente || c.clienteId === filtro.cliente || c.clienteNombre === filtro.cliente)
      && (!filtro.estado || (filtro.estado === "abiertas" ? esAbierta(c) : c.estado === filtro.estado)))
    .sort((a, b) => String(b.p?.anio || "").localeCompare(String(a.p?.anio || "")) || (b.p?.correlativo || 0) - (a.p?.correlativo || 0)
      || String(b.c.fechaEmision).localeCompare(String(a.c.fechaEmision)));
  const suma = (lista) => lista.reduce((m, f) => ({ ...m, [f.c.moneda]: (m[f.c.moneda] || 0) + f.neto }), {});
  return {
    filas,
    total: suma(filas),
    enCurso: suma(filas.filter((f) => esAbierta(f.c))), nEnCurso: filas.filter((f) => esAbierta(f.c)).length,
    ganado: suma(filas.filter((f) => f.c.estado === ESTADOS.GANADA)), nGanadas: filas.filter((f) => f.c.estado === ESTADOS.GANADA).length,
    porVencer: filas.filter((f) => f.v.nivel === "proxima").length, vencidas: filas.filter((f) => f.v.nivel === "vencida").length,
  };
}

// ---------- centros de costo ----------
// Al ganar una oferta se crea su centro de costo (CC-<N° oferta>) con el monto y el presupuesto por categoría.
export const codigoCentro = (c) => `CC-${c.numero || ""}`;
export function centroDesdeCot(c, { hoy = hoyISO(), cfg = CFG_DEFAULTS } = {}) {
  const t = calcular(c, cfg), cat = porCategoria(c);
  return {
    codigo: codigoCentro(c), nombre: c.titulo || "", cotId: c.id || "", numero: c.numero || "", revision: c.revision ?? 0,
    clienteId: c.clienteId || "", clienteNombre: c.clienteNombre || "", moneda: c.moneda, monto: t.neto, cotizado: t.neto,
    presupuesto: CATEGORIAS.map((k) => ({ categoria: k, monto: cat[k] })).filter((x) => x.monto),
    jefe: c.responsable || "", jefeNombre: c.responsableNombre || "", oc: "", fechaInicio: hoy, estado: "Activo", proyecto: null,
  };
}
export function validarCentro(cc, centros = []) {
  if (!/^CC-[0-9A-Z]+$/.test(cc.codigo || "")) throw new Error("El código del centro de costo debe ser CC- y el N° de la oferta (ej. CC-7026VP).");
  const otro = centros.find((x) => x.id !== cc.id && x.codigo === cc.codigo);
  if (otro) throw new Error(`Ya existe el centro de costo ${cc.codigo} (${otro.nombre}).`);
  if (!(Number(cc.monto) > 0)) throw new Error("El monto adjudicado debe ser mayor que cero.");
  return cc;
}
// Código del proyecto en Control documental: el N° de la oferta (sin "CC-", porque el código de los
// documentos separa sus partes con guiones: ABS-7026VP-ELE-PL-0001).
export const codigoProyecto = (cc) => String(cc.numero || cc.codigo.replace(/^CC-/, "")).replace(/[^A-Za-z0-9_]/g, "");
export const carpetaProyecto = (cc, cfg = CFG_DEFAULTS) => [cfg.proyectos?.carpeta || "Proyectos", `${cc.codigo} - ${cc.nombre}`].map(limpiarRuta).filter(Boolean).join("/");

// ---------- cotizaciones antiguas ya ganadas ----------
// Ofertas enviadas y ganadas antes de usar la app (Word o PDF hecho a mano): se registran con su N° de siempre,
// el monto adjudicado por categoría y el archivo original, para crearles el centro de costo y ordenar sus facturas.

// N°, revisión y proyecto que se pueden leer del nombre del archivo: "N°6926 Rev.1 - Proyecto.pdf",
// "Oferta_7026VP_Rev2_Proyecto.docx", "6925 REV 0 Tablero.pdf". Lo que no se reconoce queda vacío.
export function leerNombreOferta(nombre) {
  let s = String(nombre || "").replace(/\.[a-z0-9]{2,5}$/i, "").replace(/_/g, " ").trim();
  const out = { numero: "", revision: null, titulo: "" };
  const r = /\brev\.?\s*(\d{1,2})\b/i.exec(s);
  if (r) { out.revision = Number(r[1]); s = s.replace(r[0], " "); }
  const n = /(?:^|[\s(\-])(?:N[°º.]?\s*)?(\d{3,5}[A-Z]{0,4})(?=$|[\s)\-])/i.exec(s);
  if (n) { out.numero = n[1].toUpperCase(); s = s.replace(n[0], " "); }
  out.titulo = s.replace(/^\s*(oferta|cotizaci[oó]n)\b/i, " ").replace(/^[\s\-–—·.,]+|[\s\-–—·.,]+$/g, "").replace(/\s+/g, " ").trim();
  return out;
}

// Datos del formulario → cotización Ganada lista para guardar. Lanza un Error con lo que falta.
//   a: { numero, revision, tipos, clienteId, clienteNombre, titulo, fechaEmision, fechaCierre, moneda,
//        montos: { Servicios, Materiales, Equipos }, responsable, responsableNombre, oc, nota, archivo }
//   cots: todas las cotizaciones (para no repetir un N° y Rev. que ya existe).
export function cotizacionAntigua(a, { cots = [], cfg = CFG_DEFAULTS, usuario = "", ahora = new Date().toISOString() } = {}) {
  const numero = String(a.numero || "").trim().toUpperCase().replace(/^N[°º.]?\s*/, "");
  const revision = Number(a.revision) || 0;
  const montos = CATEGORIAS.map((k) => [k, Math.round((Number(a.montos?.[k]) || 0) * 100) / 100]).filter(([, v]) => v > 0);
  const falta = [];
  if (!numero) falta.push("el N° de la oferta");
  else if (!/^[0-9A-Z][0-9A-Z-]*$/.test(numero)) falta.push("un N° de oferta con sólo números y letras (ej. 6925 o 7026VP)");
  if (!a.clienteId && !String(a.clienteNombre || "").trim()) falta.push("el cliente");
  if (!String(a.titulo || "").trim()) falta.push("el nombre del proyecto");
  if (!a.fechaEmision) falta.push("la fecha de emisión");
  if (!montos.length) falta.push("el monto adjudicado neto");
  if (falta.length) throw new Error(`Falta ${falta.join(", ")}.`);
  if (a.fechaCierre && a.fechaCierre < a.fechaEmision) throw new Error("La fecha en que se ganó no puede ser anterior a la emisión.");
  const c = {
    numero, revision, tipos: ordenarTipos(a.tipos ?? numero.replace(/^\d+/, "")), titulo: String(a.titulo).trim(),
    estado: ESTADOS.GANADA, privada: false, antigua: true, plantillaId: "", plantillaNombre: "",
    clienteId: a.clienteId || "", clienteNombre: String(a.clienteNombre || "").trim(), contacto: { nombre: "", cargo: "", correo: "", telefono: "" },
    moneda: a.moneda || cfg.monedaPorDefecto, ivaPct: cfg.iva, descuentoPct: 0, validezDias: cfg.validezDias,
    fechaEmision: a.fechaEmision, fechaEnvio: a.fechaEmision, fechaSeguimiento: "", fechaCierre: a.fechaCierre || a.fechaEmision, motivoCierre: "",
    responsable: a.responsable || "", responsableNombre: a.responsableNombre || "", aprobador: "", aprobadorNombre: "",
    secciones: [], hitos: [], condiciones: "", condicionesPago: "", duracionTexto: "", alertas: [],
    items: montos.map(([categoria, precio]) => ({ id: uid("i"), descripcion: `${categoria} (monto adjudicado, oferta antigua)`, detalle: "", categoria, unidad: "gl", cantidad: 1, precio, opcional: false, incluido: true })),
    observaciones: String(a.nota || "").trim(), ocCliente: String(a.oc || "").trim(),
    archivoWord: a.archivo || null,
    historial: [{ fecha: ahora, usuario, texto: `Cotización antigua cargada como Ganada${a.archivo?.ruta ? ` (archivo: ${a.archivo.ruta})` : ""}` }],
  };
  // Si el N° sigue la regla (correlativo + año + tipos) cuenta para la numeración de su año; si no, se guarda tal cual.
  const p = partesNumero(c);
  if (p) Object.assign(c, { correlativo: p.correlativo, anio: p.anio });
  else Object.assign(c, { correlativo: 0, anio: "" });
  const dup = cots.find((x) => (p ? mismaOferta(x, c) : String(x.numero || "").toUpperCase() === numero) && Number(x.revision ?? 0) === revision);
  if (dup) throw new Error(`Ya existe la oferta N°${dup.numero} Rev.${dup.revision ?? 0} (${dup.titulo || "sin título"}) con estado ${dup.estado}.`);
  return c;
}

export function plantillaVacia(cfg = CFG_DEFAULTS) {
  return {
    nombre: "", descripcion: "", moneda: cfg.monedaPorDefecto, validezDias: cfg.validezDias, ivaPct: cfg.iva,
    secciones: [
      { id: uid("s"), titulo: "Introducción", texto: TEXTOS_BASE.introduccion, obligatoria: true },
      { id: uid("s"), titulo: "Antecedentes", texto: "", obligatoria: true },
      { id: uid("s"), titulo: "Alcances del servicio", texto: TEXTOS_BASE.alcances, obligatoria: true },
      { id: uid("s"), titulo: "Responsabilidades del cliente", texto: TEXTOS_BASE.responsabilidades, obligatoria: false },
      { id: uid("s"), titulo: "Exclusiones", texto: TEXTOS_BASE.exclusiones, obligatoria: true },
    ],
    items: [{ id: uid("i"), descripcion: "", detalle: "", categoria: "Servicios", unidad: "gl", cantidad: 1, precio: 0, opcional: false }],
    hitos: [{ id: uid("h"), nombre: "Inicio y levantamiento", inicio: 1, duracion: 1, pago: 0, obligatorio: true }],
    condiciones: "", condicionesPago: "30 días.",
  };
}

// Copia una plantilla en una cotización nueva. Las secciones opcionales quedan incluidas
// (se pueden quitar); las obligatorias no se pueden quitar.
export function nuevaDesdePlantilla(pl, { numero = "", responsable = null, hoy = hoyISO(), cfg = CFG_DEFAULTS } = {}) {
  const p = pl || plantillaVacia(cfg);
  return {
    numero, correlativo: 0, anio: "", tipos: ordenarTipos(p.tipos), revision: 0, titulo: "", estado: ESTADOS.BORRADOR, privada: false, plantillaId: pl?.id || "", plantillaNombre: pl?.nombre || "",
    clienteId: "", clienteNombre: "", contacto: { nombre: "", cargo: "", correo: "", telefono: "" },
    moneda: p.moneda || cfg.monedaPorDefecto, ivaPct: p.ivaPct ?? cfg.iva, descuentoPct: 0,
    validezDias: p.validezDias ?? cfg.validezDias, fechaEmision: hoy, fechaEnvio: "", fechaSeguimiento: "", fechaCierre: "", motivoCierre: "",
    responsable: responsable?.email || "", responsableNombre: responsable?.name || "", aprobador: "", aprobadorNombre: "",
    secciones: (p.secciones || []).map((s) => ({ ...structuredClone(s), id: uid("s"), incluida: true })),
    items: (p.items || []).map((it) => ({ categoria: "Servicios", detalle: "", ...it, id: uid("i"), incluido: !it.opcional })),
    hitos: (p.hitos || []).map((h) => ({ ...h, id: uid("h") })),
    condiciones: p.condiciones || "", condicionesPago: p.condicionesPago ?? "30 días.", observaciones: "", duracionTexto: "",
    alertas: [], historial: [{ fecha: new Date().toISOString(), usuario: responsable?.name || "", texto: `Creada${pl ? ` desde la plantilla "${pl.nombre}"` : ""}` }],
  };
}

// Texto de una sección con {cliente} y {proyecto} reemplazados.
export const textoSeccion = (txt, c) => String(txt || "").replace(/\{cliente\}/gi, c.clienteNombre || "el cliente").replace(/\{proyecto\}/gi, c.titulo || "");

// ---------- permisos ----------
// me: usuario de la plataforma (resolveUser de /sharepoint/roles.js). equipo: filas de CotizacionesEquipo.
export function permisosCot(me, equipo = []) {
  const correo = normEmail(me?.email);
  const admin = me?.role === ROLES.ADMIN;
  const jefe = me?.role === ROLES.JEFE;
  const fila = equipo.find((e) => normEmail(e.correo) === correo);
  const acceso = admin || (!!fila && ROLES_COTIZAN.includes(me?.role));
  // null = todos los clientes
  const clientes = admin ? null : jefe && !(fila?.clientes || []).length ? null : new Set(fila?.clientes || []);
  return {
    correo, admin, jefe, acceso, ver: acceso, crear: acceso, clientes,
    permiso: !acceso ? null : admin ? "Administrador" : jefe ? "Jefe de proyecto" : "Ingeniero",
    editarTodas: acceso && (admin || jefe), plantillas: acceso && (admin || jefe), clientesNuevos: acceso && (admin || jefe),
    privadaPorDefecto: admin || jefe,
  };
}
const esMia = (cot, correo) => !cot.responsable || normEmail(cot.responsable) === normEmail(correo);
export function puedeVer(perm, cot) {
  if (!perm.acceso) return false;
  if (perm.admin) return true;
  if (esMia(cot, perm.correo)) return true;
  if (cot.privada) return false;
  return perm.clientes === null || perm.clientes.has(cot.clienteId);
}
export const puedeEditar = (perm, cot, correo = perm.correo) => puedeVer(perm, cot) && (esMia(cot, correo) || perm.editarTodas);
// Clientes con los que la persona puede trabajar (para la lista y el selector).
export const clientesVisibles = (perm, clientes) => (perm.clientes === null ? clientes : clientes.filter((c) => c.id && perm.clientes.has(c.id)));

// ---------- clientes ----------
// unirClientes y validarCliente vienen de la cartera de clientes (/clientes/datos.js).

// Carpeta y nombre del Word en la biblioteca del sitio: Ofertas/<Cliente>/<N° Rev - Proyecto>/<archivo>.
const limpiarRuta = (x) => String(x || "").replace(/["*:<>?/\\|#%~&{}]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+|\.+$/g, "").slice(0, 80);
export function rutaArchivo(c, nombre, cfg = CFG_DEFAULTS) {
  const carpeta = `${c.numero || "sin-numero"} Rev${c.revision ?? 0} - ${c.titulo || "sin título"}`;
  return [cfg.carpetaDocumentos || "Ofertas", c.clienteNombre || "Sin cliente", carpeta].map(limpiarRuta).filter(Boolean).join("/") + "/" + nombre;
}

// ---------- SharePoint ----------
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };

// SpList con columnas de varias líneas (las listas de usuarios sólo usan texto de una línea).
// sitio: ruta del sitio de la lista (por defecto cfg.sitio, el de Cotizaciones).
export class Lista extends SpList {
  constructor(graph, cfg, name, cols, sitio = cfg.sitio) {
    super(graph, cfg.hostname, sitio, name, cols.map((c) => c.name || c));
    this.defs = cols.map((c) => (typeof c === "string" ? { name: c } : c));
    this.location = `${cfg.hostname}${sitio || ""}`;
  }
  async site() {
    if (!this.sitePath) throw new Error(`No sé en qué sitio está la lista "${this.name}": falta /config/sitio-admin.js.`);
    return super.site();
  }
  async create() {
    if (await this.list()) return this.listId;
    const site = await this.site();
    const r = await this.graph(`/sites/${site}/lists`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ displayName: this.name, list: { template: "genericList" },
        columns: this.defs.map((c) => ({ name: c.name, text: c.multi ? { allowMultipleLines: true, linesForEditing: 6, textType: "plain" } : {} })) }),
    });
    this.listId = r.id; this.status = "ok"; this.colsOk = new Set(["Title", ...this.defs.map((c) => c.name)]); this.colsFaltan = [];
    return r.id;
  }
  // Una lista que ya existía puede no tener todas las columnas (por ejemplo, si se creó a mano o con una
  // versión anterior): crea las que falten. Sin permiso para crearlas quedan en colsFaltan.
  async asegurarColumnas() {
    const list = await this.list();
    if (!list) return [];
    const site = await this.site();
    const tiene = new Set(((await this.graph(`/sites/${site}/lists/${list}/columns?$select=name&$top=500`)).value || []).map((c) => c.name));
    this.colsFaltan = [];
    for (const c of this.defs.filter((d) => !tiene.has(d.name))) {
      try {
        await this.graph(`/sites/${site}/lists/${list}/columns`, { method: "POST", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ name: c.name, text: c.multi ? { allowMultipleLines: true, linesForEditing: 6, textType: "plain" } : {} }) });
        tiene.add(c.name);
      } catch (e) { this.colsFaltan.push(c.name); console.warn(`No se pudo crear la columna ${c.name} en ${this.name}`, e); }
    }
    this.colsOk = tiene;
    return this.colsFaltan;
  }
  // Sólo escribe las columnas que existen, para que una columna faltante no impida guardar (todo va también en Datos).
  _campos(fields) {
    if (!this.colsOk) return fields;
    if (this.defs.some((d) => d.name === "Datos") && !this.colsOk.has("Datos")) throw new Error(`A la lista "${this.name}" le falta la columna Datos y no tienes permiso para crearla. Pide a un administrador que entre a Cotizaciones.`);
    return Object.fromEntries(Object.entries(fields).filter(([k]) => k === "Title" || this.colsOk.has(k)));
  }
  add(fields) { return super.add(this._campos(fields)); }
  patch(id, fields) { return super.patch(id, this._campos(fields)); }
}

const COLS = {
  clientes: COLS_CLIENTES,
  plantillas: ["Descripcion", { name: "Datos", multi: true }],
  cotizaciones: ["Numero", "Correlativo", "Anio", "Tipo", "Revision", "Cliente", "Estado", "Moneda", "Total", "Responsable", "FechaEmision", "FechaVencimiento", "FechaSeguimiento", "CentroCosto", { name: "Datos", multi: true }],
  equipo: ["Correo", "Telefono", "Clientes"],
  centros: ["Codigo", "Cotizacion", "Numero", "Cliente", "Moneda", "Monto", "JefeProyecto", "OrdenCompra", "FechaInicio", "Estado", "Proyecto", { name: "Datos", multi: true }],
};

const plantillaDeItem = (it) => { const f = it.fields || {}; return { ...parse(f.Datos, {}), id: it.id, nombre: f.Title || "", descripcion: f.Descripcion || "" }; };
const plantillaACampos = (p) => { const { id, nombre, descripcion, ...resto } = p; return { Title: nombre, Descripcion: descripcion || "", Datos: JSON.stringify(resto) }; };
const cotDeItem = (it) => {
  const f = it.fields || {};
  return { ...parse(f.Datos, {}), id: it.id, titulo: f.Title || "", numero: f.Numero || "", estado: f.Estado || ESTADOS.BORRADOR,
    creado: it.createdDateTime || "", modificado: it.lastModifiedDateTime || "" };
};
export function cotACampos(c, cfg = CFG_DEFAULTS) {
  const { id, creado, modificado, ...datos } = c;
  return { Title: c.titulo, Numero: c.numero, Correlativo: String(c.correlativo || ""), Anio: c.anio || "", Tipo: c.tipos || "", Revision: String(c.revision ?? 0),
    CentroCosto: c.centroCosto?.codigo || "", Cliente: c.clienteNombre || "", Estado: c.estado, Moneda: c.moneda,
    Total: String(calcular(c, cfg).neto), Responsable: c.responsable || "", FechaEmision: c.fechaEmision || "",
    FechaVencimiento: vencimiento(c), FechaSeguimiento: c.fechaSeguimiento || "", Datos: JSON.stringify(datos) };
}
const centroDeItem = (it) => { const f = it.fields || {};
  return { ...parse(f.Datos, {}), id: it.id, nombre: f.Title || "", codigo: f.Codigo || "", estado: f.Estado || "Activo" }; };
const centroACampos = (cc) => { const { id, ...datos } = cc;
  return { Title: cc.nombre, Codigo: cc.codigo, Cotizacion: cc.cotId || "", Numero: cc.numero || "", Cliente: cc.clienteNombre || "", Moneda: cc.moneda || "",
    Monto: String(cc.monto ?? ""), JefeProyecto: cc.jefe || "", OrdenCompra: cc.oc || "", FechaInicio: cc.fechaInicio || "", Estado: cc.estado || "Activo",
    Proyecto: cc.proyecto?.codigo || "", Datos: JSON.stringify(datos) }; };
const equipoDeItem = (it) => { const f = it.fields || {};
  return { id: it.id, nombre: f.Title || "", correo: normEmail(f.Correo), telefono: f.Telefono || "", clientes: String(f.Clientes || "").split(";").map((x) => x.trim()).filter(Boolean) }; };

export class CotStore {
  constructor(graph, cfg = cotConfig()) {
    this.cfg = cfg;
    // CentrosCosto (montos de los proyectos ganados) va en el sitio de administración; el resto, en Cotizaciones.
    // Clientes es la cartera central de la plataforma (/config/clientes.js; hoy en el mismo sitio Cotizaciones).
    const cart = cfg.cartera || clientesConfig();
    this.l = Object.fromEntries(Object.entries(COLS).map(([k, cols]) =>
      [k, k === "clientes" ? new Lista(graph, { ...cfg, hostname: cart.hostname }, cart.lista, cols, cart.sitio)
        : new Lista(graph, cfg, cfg.listas[k], cols, k === "centros" ? cfg.sitioCentros : cfg.sitio)]));
    this.location = `${cfg.hostname}${cfg.sitio}`;
  }
  // { clientes: "ok" | "missing" | "error", ... }
  // Revisa las listas en paralelo (antes iban de a una: unas 15 consultas seguidas antes de mostrar nada).
  async estado() {
    const out = {};
    await Promise.all(Object.entries(this.l).map(async ([k, l]) => {
      try {
        await l.list(); out[k] = l.status;
        if (l.status === "ok") await l.asegurarColumnas().catch((e) => console.warn(e));
      } catch (e) {
        out[k] = "error";
        const donde = l.location || this.location;
        l.error = e.status === 404 && !l.siteId ? `no encontré el sitio ${donde} (revisa /config/cotizaciones.js y /config/sitio-admin.js)`
          : e.status === 403 ? `sin permiso en el sitio ${donde}` : e.message;
      }
    }));
    return Object.fromEntries(Object.keys(this.l).map((k) => [k, out[k]]));
  }
  // excluir: claves de listas que esta persona no necesita (p. ej. "centros" para un ingeniero: CentrosCosto está en
  // /sites/Administracion y sólo la ven jefes y admins; SharePoint responde 404 igual que si no existiera).
  faltan(excluir = []) { return Object.entries(this.l).filter(([k, l]) => !excluir.includes(k) && l.status === "missing").map(([, l]) => l.name); }
  // Columnas que no se pudieron crear: [{ lista, columnas: [...] }].
  columnasFaltan() { return Object.values(this.l).filter((l) => l.colsFaltan?.length).map((l) => ({ lista: l.name, columnas: l.colsFaltan })); }
  async crearListas() { for (const l of Object.values(this.l)) await l.create(); }

  async equipo() { return this.l.equipo.items(equipoDeItem); }
  async guardarMiembro(m) {
    const f = { Title: m.nombre || m.correo, Correo: normEmail(m.correo), Telefono: m.telefono || "", Clientes: (m.clientes || []).join("; ") };
    if (m.id) { await this.l.equipo.patch(m.id, f); return { ...m, ...f }; }
    const r = await this.l.equipo.add(f); return { ...m, id: r.id };
  }
  async quitarMiembro(id) { await this.l.equipo.remove(id); }

  async clientes() { return this.l.clientes.items(clienteDeItem); }
  async guardarCliente(c) {
    const f = clienteACampos(c);
    if (c.id) { await this.l.clientes.patch(c.id, f); return c; }
    const r = await this.l.clientes.add(f); return { ...c, id: r.id };
  }
  async quitarCliente(id) { await this.l.clientes.remove(id); }

  async plantillas() { return this.l.plantillas.items(plantillaDeItem); }
  async guardarPlantilla(p) {
    const f = plantillaACampos(p);
    if (p.id) { await this.l.plantillas.patch(p.id, f); return p; }
    const r = await this.l.plantillas.add(f); return { ...p, id: r.id };
  }
  async quitarPlantilla(id) { await this.l.plantillas.remove(id); }

  async cotizaciones() { return this.l.cotizaciones.items(cotDeItem); }
  async guardarCotizacion(c) {
    const f = cotACampos(c, this.cfg);
    if (c.id) { await this.l.cotizaciones.patch(c.id, f); return { ...c, modificado: new Date().toISOString() }; }
    const r = await this.l.cotizaciones.add(f);
    return { ...c, id: r.id, creado: r.createdDateTime || new Date().toISOString() };
  }
  async quitarCotizacion(id) { await this.l.cotizaciones.remove(id); }

  async centros() { return this.l.centros.items(centroDeItem); }
  async guardarCentro(cc) {
    const f = centroACampos(cc);
    if (cc.id) { await this.l.centros.patch(cc.id, f); return cc; }
    const r = await this.l.centros.add(f); return { ...cc, id: r.id };
  }

  // Crea (si falta) cada carpeta de la ruta en la biblioteca del sitio. Devuelve { webUrl, id } de la última.
  async crearCarpeta(ruta) {
    const site = await this.l.cotizaciones.site(), g = this.l.cotizaciones.graph;
    let padre = "", item = null;
    for (const nombre of ruta.split("/").filter(Boolean)) {
      const camino = padre ? `${padre}/${nombre}` : nombre;
      try { item = await g(`/sites/${site}/drive/root:/${camino.split("/").map(encodeURIComponent).join("/")}?$select=id,webUrl,folder`); }
      catch (e) {
        if (e.status !== 404) throw e;
        const base = padre ? `/sites/${site}/drive/root:/${padre.split("/").map(encodeURIComponent).join("/")}:/children` : `/sites/${site}/drive/root/children`;
        item = await g(base, { method: "POST", headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ name: nombre, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }) });
      }
      padre = camino;
    }
    return { webUrl: item?.webUrl || "", id: item?.id || "" };
  }
  // Registra el proyecto en la lista Proyectos de la plataforma (la que usan el explorador y Control documental).
  async crearProyecto({ codigo, nombre, carpetaUrl, cliente, iniciales }) {
    const reg = new ProjectRegistry(this.l.cotizaciones.graph);
    const todos = await reg.load();
    const ya = todos.find((p) => p.codigo.toLowerCase() === codigo.toLowerCase());
    if (ya) return ya;
    if (reg.status === "missing") throw new Error(`No existe la lista de proyectos (${reg.location}). Créala desde el explorador (⚙ Proyectos).`);
    return reg.save({ codigo, nombre, url: carpetaUrl, cliente, iniciales }, todos, []);
  }

  // Sube un archivo a la biblioteca de documentos del sitio (reemplaza si ya existe). Devuelve { webUrl, id }.
  // lista: cualquier lista del sitio donde va el archivo (por defecto, el sitio Cotizaciones).
  async guardarArchivo(ruta, blob, lista = this.l.cotizaciones) {
    const site = await lista.site();
    const path = ruta.split("/").map(encodeURIComponent).join("/");
    const r = await lista.graph(`/sites/${site}/drive/root:/${path}:/content?@microsoft.graph.conflictBehavior=replace`, {
      method: "PUT", headers: { "Content-Type": blob.type || "application/octet-stream" }, body: blob,
    });
    return { webUrl: r?.webUrl || "", id: r?.id || "" };
  }

  // Imágenes de las secciones: se guardan en la biblioteca del sitio Cotizaciones (no en una lista).
  async subirImagen(blob, nombre) {
    const ruta = rutaImagen(nombre, this.cfg);
    const f = await this.guardarArchivo(ruta, blob);
    return { archivo: f.id, ruta };
  }
  async leerImagen(archivo) {
    const lista = this.l.cotizaciones, site = await lista.site();
    const r = await lista.graph(`/sites/${site}/drive/items/${encodeURIComponent(archivo)}?$select=id,@microsoft.graph.downloadUrl`);
    const url = r?.["@microsoft.graph.downloadUrl"];
    if (!url) throw new Error("No se encontró la imagen en SharePoint.");
    const res = await fetch(url);
    if (!res.ok) throw new Error(`No se pudo bajar la imagen (${res.status}).`);
    return res.blob();
  }
}

// ---------- modo demo ----------
export class MockCotStore {
  constructor(datos) {
    this.location = "demo";
    this.d = { centros: [], ...structuredClone(datos) };
    let n = 100; this._id = () => String(++n);
  }
  async estado() { return { clientes: "ok", plantillas: "ok", cotizaciones: "ok", equipo: "ok", centros: "ok" }; }
  faltan() { return []; }
  columnasFaltan() { return []; }
  async crearListas() {}
  _get(k) { return structuredClone(this.d[k]); }
  _put(k, x) { const v = { ...structuredClone(x), id: x.id || this._id() }; this.d[k] = this.d[k].filter((y) => y.id !== v.id).concat(v); return structuredClone(v); }
  _del(k, id) { this.d[k] = this.d[k].filter((y) => y.id !== id); }
  async equipo() { return this._get("equipo"); }
  async guardarMiembro(m) { return this._put("equipo", { ...m, correo: normEmail(m.correo) }); }
  async quitarMiembro(id) { this._del("equipo", id); }
  async clientes() { return this._get("clientes"); }
  async guardarCliente(c) { return this._put("clientes", c); }
  async quitarCliente(id) { this._del("clientes", id); }
  async plantillas() { return this._get("plantillas"); }
  async guardarPlantilla(p) { return this._put("plantillas", p); }
  async quitarPlantilla(id) { this._del("plantillas", id); }
  async cotizaciones() { return this._get("cotizaciones"); }
  async guardarCotizacion(c) { return this._put("cotizaciones", { creado: new Date().toISOString(), ...c, modificado: new Date().toISOString() }); }
  async quitarCotizacion(id) { this._del("cotizaciones", id); }
  async centros() { return this._get("centros"); }
  async guardarCentro(cc) { return this._put("centros", cc); }
  async crearCarpeta(ruta) { return { webUrl: `https://demo.sharepoint.com/sites/Cotizaciones/Documentos/${encodeURI(ruta)}`, id: "carpeta-demo" }; }
  async crearProyecto(p) { return { ...p, id: this._id(), url: p.carpetaUrl, origen: "lista" }; }
  async guardarArchivo(ruta) { return { webUrl: `https://demo.sharepoint.com/sites/Cotizaciones/Documentos/${encodeURI(ruta)}`, id: "demo" }; }
  async subirImagen(blob, nombre) { (this.imgs ||= new Map()).set(nombre, blob); return { archivo: nombre, ruta: rutaImagen(nombre) }; }
  async leerImagen(archivo) { const b = this.imgs?.get(archivo); if (!b) throw new Error("Imagen no encontrada (demo)."); return b; }
}
