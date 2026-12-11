// Cartera de clientes: la lista única de clientes de la plataforma (pedido de Fabian, 2026-12-06).
//
// La usan la app /clientes/ (ver y editar), Cotizaciones (selector de cliente, logo y contactos del Word),
// Centros de costo (ficha del cliente de cada proyecto ganado) y Gestión documental (cliente e iniciales de
// cada proyecto). Todas leen la misma lista "Clientes" (ver /config/clientes.js).
//
// Parte pura (node --test clientes/tests/datos.test.mjs):
//   clientesConfig, permisosCartera, validarCliente, unirClientes, buscarClientes, relacionados, sugerirIniciales,
//   clienteDeItem, clienteACampos.
// Parte SharePoint: ClientesStore. Demo: MockClientesStore.
//
// Sólo datos de contacto e identificación: nada de montos (regla de CLAUDE.md; ver /config/clientes.js).

import { SpList, ROLES, ROLES_CARTERA, puedeCartera } from "../sharepoint/roles.js";

export const CLIENTES_DEFAULTS = { hostname: "abscontrolcl.sharepoint.com", sitio: "/sites/Cotizaciones", lista: "Clientes" };
export function clientesConfig() {
  const w = typeof window !== "undefined" ? window : {};
  const c = w.ABSOLUTE_CLIENTES || {}, cot = w.ABSOLUTE_COTIZACIONES || {};
  return { ...CLIENTES_DEFAULTS, hostname: cot.hostname || CLIENTES_DEFAULTS.hostname, sitio: cot.sitio || CLIENTES_DEFAULTS.sitio,
    lista: cot.listas?.clientes || CLIENTES_DEFAULTS.lista, ...c };
}

// ---------- acceso ----------
// Jefes de proyecto y administradores ven y modifican la cartera; sólo un administrador elimina clientes
// (un cliente borrado deja cotizaciones y centros de costo sin su ficha). Los ingenieros con acceso a Cotizaciones
// también entran y agregan o editan clientes y contactos, sin eliminar (pedido de Fabian, 2026-12-11). Visitas e
// ingenieros sin Cotizaciones no ven la app. `cotizaciones` = la persona tiene acceso a Cotizaciones (permisosCot).
export { ROLES_CARTERA, puedeCartera };
export const puedeCarteraCot = (me, cotizaciones) => puedeCartera(me) || (!!cotizaciones && me?.role === ROLES.INGENIERO);
export function permisosCartera(me, { cotizaciones = false } = {}) {
  const ver = puedeCarteraCot(me, cotizaciones);
  return { ver, editar: ver, crear: ver, eliminar: me?.role === ROLES.ADMIN };
}

// ---------- clientes ----------
export const normNombre = (x) => String(x || "").trim().toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
export const clienteVacio = () => ({ id: "", nombre: "", iniciales: "", rut: "", giro: "", direccion: "", ciudad: "", web: "", logo: "", contactos: [], notas: "" });

// Une los clientes de la lista con los conocidos por los proyectos ({ codigo, nombre }).
// Los conocidos que no están en la lista aparecen con sus iniciales y sin datos (id vacío, origen "proyectos").
export function unirClientes(lista = [], conocidos = []) {
  const out = [...lista];
  for (const k of conocidos) {
    if (!k?.nombre && !k?.codigo) continue;
    if (out.some((c) => (c.iniciales && c.iniciales === k.codigo) || normNombre(c.nombre) === normNombre(k.nombre))) continue;
    out.push({ ...clienteVacio(), nombre: k.nombre || k.codigo, iniciales: k.codigo || "", origen: "proyectos" });
  }
  return out.sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
}

// RUT chileno: 12.345.678-5. Acepta con o sin puntos; vacío es válido (no todos los clientes lo tienen a mano).
export function rutValido(rut) {
  const s = String(rut || "").replace(/[.\s]/g, "").toUpperCase();
  if (!s) return true;
  const m = s.match(/^(\d{1,9})-?([\dK])$/);
  if (!m) return false;
  let suma = 0, f = 2;
  for (let i = m[1].length - 1; i >= 0; i--) { suma += Number(m[1][i]) * f; f = f === 7 ? 2 : f + 1; }
  const dv = 11 - (suma % 11);
  return m[2] === (dv === 11 ? "0" : dv === 10 ? "K" : String(dv));
}
export function formatoRut(rut) {
  const s = String(rut || "").replace(/[.\s-]/g, "").toUpperCase();
  if (!/^\d{2,9}[\dK]$/.test(s)) return String(rut || "").trim();
  return s.slice(0, -1).replace(/\B(?=(\d{3})+(?!\d))/g, ".") + "-" + s.slice(-1);
}

export function validarCliente(c, todos = []) {
  if (!String(c.nombre || "").trim()) throw new Error("Falta el nombre del cliente.");
  const ini = String(c.iniciales || "").trim().toUpperCase();
  if (ini && !/^[A-Z]{2}$/.test(ini)) throw new Error("Las iniciales deben ser 2 letras (las mismas del código de documentos, ej. TO).");
  const otro = todos.find((x) => x.id !== c.id && x.id && ((ini && x.iniciales === ini) || normNombre(x.nombre) === normNombre(c.nombre)));
  if (otro) throw new Error(otro.iniciales === ini && ini ? `Las iniciales ${ini} ya son de ${otro.nombre}.` : `Ya existe el cliente ${otro.nombre}.`);
  if (!rutValido(c.rut)) throw new Error(`El RUT ${c.rut} no es válido (revisa el dígito verificador).`);
  for (const k of c.contactos || []) if (k.correo && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(k.correo)) throw new Error(`Correo no válido: ${k.correo}`);
  return { ...c, nombre: c.nombre.trim(), iniciales: ini, rut: c.rut ? formatoRut(c.rut) : "" };
}

// Propone 2 iniciales a partir del nombre (Minera Escondida → ME), sin repetir las de otro cliente si se puede.
export function sugerirIniciales(nombre, todos = []) {
  const w = String(nombre).normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase().match(/[A-Z]+/g) || [];
  if (!w.length) return "";
  const usadas = new Set(todos.map((c) => c.iniciales).filter(Boolean));
  const opciones = [w.length > 1 ? w[0][0] + w[1][0] : "", w[0].slice(0, 2), ...[...w.join("").slice(1)].map((l) => w[0][0] + l)].filter((x) => x.length === 2);
  return opciones.find((x) => !usadas.has(x)) || opciones[0] || "";
}

const texto = (c) => [c.nombre, c.iniciales, c.rut, c.giro, c.ciudad, c.direccion, ...(c.contactos || []).flatMap((k) => [k.nombre, k.cargo, k.correo, k.telefono])].join(" ");
export function buscarClientes(clientes, q) {
  const t = normNombre(q);
  if (!t) return clientes;
  const partes = t.split(/\s+/);
  return clientes.filter((c) => { const s = normNombre(texto(c)); return partes.every((p) => s.includes(p)); });
}

// Lo que cuelga de un cliente en las otras aplicaciones. Cada una se reconoce por id del cliente o, en registros
// antiguos sin id, por nombre (y los proyectos por sus iniciales).
export function relacionados(c, { cots = [], centros = [], proyectos = [] } = {}) {
  const es = (id, nombre) => (c.id && id ? id === c.id : normNombre(nombre) === normNombre(c.nombre));
  return {
    cots: cots.filter((q) => es(q.clienteId, q.clienteNombre)),
    centros: centros.filter((cc) => es(cc.clienteId, cc.clienteNombre)),
    proyectos: proyectos.filter((p) => (c.iniciales && p.iniciales ? p.iniciales === c.iniciales : normNombre(p.cliente) === normNombre(c.nombre))),
  };
}

// ---------- SharePoint ----------
// Columnas de la lista: unas pocas de texto para ver y filtrar en SharePoint, y el resto como JSON en "Datos".
export const COLS_CLIENTES = ["Iniciales", "Rut", "Direccion", { name: "Datos", multi: true }, { name: "Logo", multi: true }];
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };
export const clienteDeItem = (it) => {
  const f = it.fields || {}, d = parse(f.Datos, {});
  return { id: it.id, nombre: f.Title || "", iniciales: String(f.Iniciales || "").toUpperCase(), rut: f.Rut || "", direccion: f.Direccion || "",
    giro: d.giro || "", ciudad: d.ciudad || "", web: d.web || "", contactos: d.contactos || [], notas: d.notas || "", logo: f.Logo || "",
    modificado: it.lastModifiedDateTime || "", modificadoPor: it.lastModifiedBy?.user?.displayName || "" };
};
export const clienteACampos = (c) => ({ Title: c.nombre, Iniciales: c.iniciales || "", Rut: c.rut || "", Direccion: c.direccion || "",
  Datos: JSON.stringify({ giro: c.giro || "", ciudad: c.ciudad || "", web: c.web || "", contactos: c.contactos || [], notas: c.notas || "" }), Logo: c.logo || "" });

export class ClientesStore {
  constructor(graph, cfg = clientesConfig()) {
    this.cfg = cfg;
    this.lista = new SpList(graph, cfg.hostname, cfg.sitio, cfg.lista, COLS_CLIENTES.map((c) => c.name || c), ["Datos", "Logo"]);
    this.location = `${cfg.hostname}${cfg.sitio}`;
  }
  // "ok" | "missing" | "error" (con this.error)
  async estado() {
    try { await this.lista.list(); return this.lista.status; }
    catch (e) {
      this.error = e.status === 403 ? `sin permiso en el sitio ${this.location}` : e.status === 404 ? `no encontré el sitio ${this.location} (revisa /config/clientes.js)` : e.message;
      return "error";
    }
  }
  crearLista() { return this.lista.create(); }
  async clientes() { return (await this.lista.items(clienteDeItem)).sort((a, b) => a.nombre.localeCompare(b.nombre, "es")); }
  async guardar(c) {
    const f = clienteACampos(c);
    if (c.id) { await this.lista.patch(c.id, f); return { ...c, modificado: new Date().toISOString() }; }
    const r = await this.lista.add(f); return { ...c, id: r.id, origen: undefined, modificado: new Date().toISOString() };
  }
  quitar(id) { return this.lista.remove(id); }
}

export class MockClientesStore {
  constructor(clientes = []) { this.d = structuredClone(clientes); this.location = "demo"; let n = 500; this._id = () => String(++n); }
  async estado() { return "ok"; }
  async crearLista() {}
  async clientes() { return structuredClone(this.d).sort((a, b) => a.nombre.localeCompare(b.nombre, "es")); }
  async guardar(c) {
    const v = { ...structuredClone(c), id: c.id || this._id(), modificado: new Date().toISOString() };
    delete v.origen;
    this.d = this.d.filter((x) => x.id !== v.id).concat(v); return structuredClone(v);
  }
  async quitar(id) { this.d = this.d.filter((x) => x.id !== id); }
}
