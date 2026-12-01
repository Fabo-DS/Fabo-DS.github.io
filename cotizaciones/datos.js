// Gestión de cotizaciones: modelo de datos, cálculos, alertas y acceso a SharePoint.
//
// Parte pura (se prueba con `node --test cotizaciones/tests/datos.test.mjs`):
//   ESTADOS, calcular, fmtMonto, siguienteNumero, validar, alertas, resumen, nuevaDesdePlantilla,
//   plazoHitos, permisosCot, puedeEditar, unirClientes.
// Parte SharePoint:
//   CotStore (cuatro listas del sitio, ver /config/cotizaciones.js)   MockCotStore (modo ?demo=1)
//
// Cada lista guarda unas pocas columnas de texto para filtrar y ver en SharePoint, y el resto
// del registro como JSON en la columna de varias líneas "Datos".

import { SpList, normEmail, ROLES } from "../sharepoint/roles.js";

export const CFG_DEFAULTS = {
  hostname: "abscontrolcl.sharepoint.com", sitio: "/sites/Cotizaciones",
  listas: { clientes: "Clientes", plantillas: "PlantillasCotizacion", cotizaciones: "Cotizaciones", equipo: "CotizacionesEquipo" },
  numeroInicial: 1,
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
};
export function cotConfig() {
  const w = (typeof window !== "undefined" && window.ABSOLUTE_COTIZACIONES) || {};
  return { ...CFG_DEFAULTS, ...w, listas: { ...CFG_DEFAULTS.listas, ...(w.listas || {}) },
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
// Correlativo simple como en las ofertas de Absolute (N°6926 Rev.0): el mayor número usado + 1,
// nunca menor que numeroInicial. Cada cotización lleva además su revisión (0, 1, 2…).
export function siguienteNumero(cots, numeroInicial = 1) {
  const max = cots.reduce((m, c) => { const n = Number(String(c.numero || "").replace(/\D/g, "")); return Number.isFinite(n) && n ? Math.max(m, n) : m; }, 0);
  return String(Math.max(max + 1, Number(numeroInicial) || 1));
}
export const numeroCompleto = (c) => `N°${c.numero || "—"} Rev.${c.revision ?? 0}`;

// Categorías de los ítems: se suman por separado en la "Vista general de pago" del Word.
export const CATEGORIAS = ["Servicios", "Materiales", "Equipos"];
export function porCategoria(c) {
  const out = Object.fromEntries(CATEGORIAS.map((k) => [k, 0]));
  for (const it of c.items || []) if (itemCuenta(it)) out[CATEGORIAS.includes(it.categoria) ? it.categoria : "Servicios"] += totalItem(it);
  return out;
}

// ---------- validación ----------
// Lo obligatorio para descargar el Word o enviar: cliente, título, contacto, al menos un ítem con precio,
// todas las secciones obligatorias con texto y los hitos obligatorios con duración.
export function validar(c) {
  const f = [];
  if (!String(c.titulo || "").trim()) f.push("Falta el título de la cotización.");
  if (!c.clienteId && !String(c.clienteNombre || "").trim()) f.push("Falta el cliente.");
  if (!String(c.contacto?.nombre || "").trim()) f.push("Falta la persona de contacto del cliente.");
  if (!(c.items || []).some((it) => itemCuenta(it) && totalItem(it) > 0)) f.push("La tabla de precios no tiene ítems con precio.");
  for (const it of c.items || []) if (itemCuenta(it) && !String(it.descripcion || "").trim()) { f.push("Hay ítems de precio sin descripción."); break; }
  for (const s of c.secciones || []) {
    if (s.obligatoria && !String(s.texto || "").trim()) f.push(`La sección obligatoria "${s.titulo}" está vacía.`);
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
    numero, revision: 0, titulo: "", estado: ESTADOS.BORRADOR, privada: false, plantillaId: pl?.id || "", plantillaNombre: pl?.nombre || "",
    clienteId: "", clienteNombre: "", contacto: { nombre: "", cargo: "", correo: "", telefono: "" },
    moneda: p.moneda || cfg.monedaPorDefecto, ivaPct: p.ivaPct ?? cfg.iva, descuentoPct: 0,
    validezDias: p.validezDias ?? cfg.validezDias, fechaEmision: hoy, fechaEnvio: "", fechaSeguimiento: "", fechaCierre: "", motivoCierre: "",
    responsable: responsable?.email || "", responsableNombre: responsable?.name || "", aprobador: "", aprobadorNombre: "",
    secciones: (p.secciones || []).map((s) => ({ ...s, id: uid("s"), incluida: true })),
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
// Une los clientes de la lista Clientes con los conocidos por los proyectos ({ codigo, nombre }).
// Los conocidos que no están en la lista aparecen con sus iniciales y sin datos (id vacío).
const norm = (x) => String(x || "").trim().toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
export function unirClientes(lista = [], conocidos = []) {
  const out = [...lista];
  for (const k of conocidos) {
    if (out.some((c) => (c.iniciales && c.iniciales === k.codigo) || norm(c.nombre) === norm(k.nombre))) continue;
    out.push({ id: "", nombre: k.nombre, iniciales: k.codigo, rut: "", giro: "", direccion: "", ciudad: "", web: "", logo: "", contactos: [], notas: "", origen: "proyectos" });
  }
  return out.sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
}
export function validarCliente(c, todos = []) {
  if (!String(c.nombre || "").trim()) throw new Error("Falta el nombre del cliente.");
  const ini = String(c.iniciales || "").trim().toUpperCase();
  if (ini && !/^[A-Z]{2}$/.test(ini)) throw new Error("Las iniciales deben ser 2 letras (las mismas del código de documentos, ej. TO).");
  const otro = todos.find((x) => x.id !== c.id && x.id && ((ini && x.iniciales === ini) || norm(x.nombre) === norm(c.nombre)));
  if (otro) throw new Error(otro.iniciales === ini && ini ? `Las iniciales ${ini} ya son de ${otro.nombre}.` : `Ya existe el cliente ${otro.nombre}.`);
  for (const k of c.contactos || []) if (k.correo && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(k.correo)) throw new Error(`Correo no válido: ${k.correo}`);
  return { ...c, nombre: c.nombre.trim(), iniciales: ini };
}

// Carpeta y nombre del Word en la biblioteca del sitio: Ofertas/<Cliente>/<N° Rev - Proyecto>/<archivo>.
const limpiarRuta = (x) => String(x || "").replace(/["*:<>?/\\|#%~&{}]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+|\.+$/g, "").slice(0, 80);
export function rutaArchivo(c, nombre, cfg = CFG_DEFAULTS) {
  const carpeta = `${c.numero || "sin-numero"} Rev${c.revision ?? 0} - ${c.titulo || "sin título"}`;
  return [cfg.carpetaDocumentos || "Ofertas", c.clienteNombre || "Sin cliente", carpeta].map(limpiarRuta).filter(Boolean).join("/") + "/" + nombre;
}

// ---------- SharePoint ----------
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };

// SpList con columnas de varias líneas (las listas de usuarios sólo usan texto de una línea).
class Lista extends SpList {
  constructor(graph, cfg, name, cols) {
    super(graph, cfg.hostname, cfg.sitio, name, cols.map((c) => c.name || c));
    this.defs = cols.map((c) => (typeof c === "string" ? { name: c } : c));
  }
  async create() {
    if (await this.list()) return this.listId;
    const site = await this.site();
    const r = await this.graph(`/sites/${site}/lists`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ displayName: this.name, list: { template: "genericList" },
        columns: this.defs.map((c) => ({ name: c.name, text: c.multi ? { allowMultipleLines: true, linesForEditing: 6, textType: "plain" } : {} })) }),
    });
    this.listId = r.id; this.status = "ok";
    return r.id;
  }
}

const COLS = {
  clientes: ["Iniciales", "Rut", "Direccion", { name: "Datos", multi: true }, { name: "Logo", multi: true }],
  plantillas: ["Descripcion", { name: "Datos", multi: true }],
  cotizaciones: ["Numero", "Cliente", "Estado", "Moneda", "Total", "Responsable", "FechaEmision", "FechaVencimiento", "FechaSeguimiento", { name: "Datos", multi: true }],
  equipo: ["Correo", "Telefono", "Clientes"],
};

const clienteDeItem = (it) => {
  const f = it.fields || {}, d = parse(f.Datos, {});
  return { id: it.id, nombre: f.Title || "", iniciales: String(f.Iniciales || "").toUpperCase(), rut: f.Rut || "", direccion: f.Direccion || "",
    giro: d.giro || "", ciudad: d.ciudad || "", web: d.web || "", contactos: d.contactos || [], notas: d.notas || "", logo: f.Logo || "" };
};
const clienteACampos = (c) => ({ Title: c.nombre, Iniciales: c.iniciales || "", Rut: c.rut || "", Direccion: c.direccion || "",
  Datos: JSON.stringify({ giro: c.giro || "", ciudad: c.ciudad || "", web: c.web || "", contactos: c.contactos || [], notas: c.notas || "" }), Logo: c.logo || "" });
const plantillaDeItem = (it) => { const f = it.fields || {}; return { ...parse(f.Datos, {}), id: it.id, nombre: f.Title || "", descripcion: f.Descripcion || "" }; };
const plantillaACampos = (p) => { const { id, nombre, descripcion, ...resto } = p; return { Title: nombre, Descripcion: descripcion || "", Datos: JSON.stringify(resto) }; };
const cotDeItem = (it) => {
  const f = it.fields || {};
  return { ...parse(f.Datos, {}), id: it.id, titulo: f.Title || "", numero: f.Numero || "", estado: f.Estado || ESTADOS.BORRADOR,
    creado: it.createdDateTime || "", modificado: it.lastModifiedDateTime || "" };
};
export function cotACampos(c, cfg = CFG_DEFAULTS) {
  const { id, creado, modificado, ...datos } = c;
  return { Title: c.titulo, Numero: c.numero, Cliente: c.clienteNombre || "", Estado: c.estado, Moneda: c.moneda,
    Total: String(calcular(c, cfg).neto), Responsable: c.responsable || "", FechaEmision: c.fechaEmision || "",
    FechaVencimiento: vencimiento(c), FechaSeguimiento: c.fechaSeguimiento || "", Datos: JSON.stringify(datos) };
}
const equipoDeItem = (it) => { const f = it.fields || {};
  return { id: it.id, nombre: f.Title || "", correo: normEmail(f.Correo), telefono: f.Telefono || "", clientes: String(f.Clientes || "").split(";").map((x) => x.trim()).filter(Boolean) }; };

export class CotStore {
  constructor(graph, cfg = cotConfig()) {
    this.cfg = cfg;
    this.l = Object.fromEntries(Object.entries(COLS).map(([k, cols]) => [k, new Lista(graph, cfg, cfg.listas[k], cols)]));
    this.location = `${cfg.hostname}${cfg.sitio}`;
  }
  // { clientes: "ok" | "missing" | "error", ... }
  async estado() {
    const out = {};
    for (const [k, l] of Object.entries(this.l)) {
      try { await l.list(); out[k] = l.status; } catch (e) {
        out[k] = "error";
        l.error = e.status === 404 && !l.siteId ? `no encontré el sitio ${this.location} (revisa "sitio" en /config/cotizaciones.js)`
          : e.status === 403 ? `sin permiso en el sitio ${this.location}` : e.message;
      }
    }
    return out;
  }
  faltan() { return Object.values(this.l).filter((l) => l.status === "missing").map((l) => l.name); }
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

  // Sube un archivo a la biblioteca de documentos del sitio (reemplaza si ya existe). Devuelve { webUrl, id }.
  async guardarArchivo(ruta, blob) {
    const site = await this.l.cotizaciones.site();
    const path = ruta.split("/").map(encodeURIComponent).join("/");
    const r = await this.l.cotizaciones.graph(`/sites/${site}/drive/root:/${path}:/content?@microsoft.graph.conflictBehavior=replace`, {
      method: "PUT", headers: { "Content-Type": blob.type || "application/octet-stream" }, body: blob,
    });
    return { webUrl: r?.webUrl || "", id: r?.id || "" };
  }
}

// ---------- modo demo ----------
export class MockCotStore {
  constructor(datos) {
    this.location = "demo";
    this.d = structuredClone(datos);
    let n = 100; this._id = () => String(++n);
  }
  async estado() { return { clientes: "ok", plantillas: "ok", cotizaciones: "ok", equipo: "ok" }; }
  faltan() { return []; }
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
  async guardarArchivo(ruta) { return { webUrl: `https://demo.sharepoint.com/sites/Cotizaciones/Documentos/${encodeURI(ruta)}`, id: "demo" }; }
}
