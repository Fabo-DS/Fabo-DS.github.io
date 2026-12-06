// Cartera de proveedores: proveedores, contactos e historial de materiales comprados (pedido de Fabian, 2026-12-06).
//
// Dos listas en el sitio de ADMINISTRACIÓN (/config/sitio-admin.js; ver /config/proveedores.js y CLAUDE.md):
//   Proveedores          datos del proveedor y sus contactos, sin montos.
//   ComprasProveedores   compras registradas aquí, con materiales y precios (dato financiero).
// El historial de un proveedor junta esas compras con los gastos de Centros de costo (GastosCC) que llevan su RUT o
// su nombre: lo comprado para un proyecto ganado se registra allá, una sola vez.
//
// Parte pura (node --test proveedores/tests/*.mjs):
//   proveedoresConfig, permisosProveedores, validarProveedor, buscarProveedores, validarCompra, totalCompra,
//   lineasHistorial, resumenProveedor, materiales, proveedorDeItem, proveedorACampos, compraDeItem, compraACampos.
// Parte SharePoint: ProveedoresStore. Demo: MockProveedoresStore.

import { SpList, ROLES, puedeCartera } from "../sharepoint/roles.js";
import { normNombre, rutValido, formatoRut } from "../clientes/datos.js";

export { normNombre, rutValido, formatoRut };
export const PROVEEDORES_DEFAULTS = { hostname: "abscontrolcl.sharepoint.com", listas: { proveedores: "Proveedores", compras: "ComprasProveedores" } };
// El sitio es SIEMPRE el de administración (regla del repo): sin /config/sitio-admin.js queda vacío y las listas
// avisan del error en vez de usar otro sitio.
export function proveedoresConfig() {
  const w = typeof window !== "undefined" ? window : {};
  const c = w.ABSOLUTE_PROVEEDORES || {}, adm = w.ABSOLUTE_SITIO_ADMIN || {};
  return { hostname: c.hostname || adm.hostname || PROVEEDORES_DEFAULTS.hostname, sitio: adm.sitio || "",
    listas: { ...PROVEEDORES_DEFAULTS.listas, ...(c.listas || {}) } };
}

// ---------- acceso ----------
// Mismo criterio que la Cartera de clientes y Centros de costo: jefes de proyecto y administradores ven, crean y
// registran compras; sólo un administrador elimina proveedores (sus compras quedan sin ficha).
export function permisosProveedores(me) {
  const ver = puedeCartera(me);
  return { ver, editar: ver, crear: ver, eliminar: me?.role === ROLES.ADMIN };
}

// ---------- proveedores ----------
export const UNIDADES = ["un", "m", "m²", "m³", "kg", "lt", "caja", "rollo", "global", "hr"];
export const proveedorVacio = () => ({ id: "", nombre: "", rut: "", giro: "", direccion: "", ciudad: "", web: "", rubros: [], contactos: [], notas: "" });
// "Eléctricos; cables, ferretería" → ["Eléctricos", "Cables", "Ferretería"]
export const parseRubros = (x) => [...new Set((Array.isArray(x) ? x : String(x || "").split(/[;,\n]/))
  .map((s) => String(s).trim()).filter(Boolean).map((s) => s[0].toUpperCase() + s.slice(1)))];
export const claveRut = (rut) => String(rut || "").toUpperCase().replace(/[^0-9K]/g, "").replace(/^0+/, "");

export function validarProveedor(p, todos = []) {
  const nombre = String(p.nombre || "").trim();
  if (!nombre) throw new Error("Falta el nombre del proveedor.");
  if (!rutValido(p.rut)) throw new Error(`El RUT ${p.rut} no es válido (revisa el dígito verificador).`);
  const rut = p.rut ? formatoRut(p.rut) : "";
  const otro = todos.find((x) => x.id && x.id !== p.id && ((rut && claveRut(x.rut) === claveRut(rut)) || normNombre(x.nombre) === normNombre(nombre)));
  if (otro) throw new Error(rut && claveRut(otro.rut) === claveRut(rut) ? `El RUT ${rut} ya es de ${otro.nombre}.` : `Ya existe el proveedor ${otro.nombre}.`);
  for (const k of p.contactos || []) if (k.correo && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(k.correo)) throw new Error(`Correo no válido: ${k.correo}`);
  return { ...p, nombre, rut, rubros: parseRubros(p.rubros) };
}

const texto = (p) => [p.nombre, p.rut, p.giro, p.ciudad, p.direccion, ...(p.rubros || []), ...(p.contactos || []).flatMap((k) => [k.nombre, k.cargo, k.correo, k.telefono])].join(" ");
// Busca por cualquier palabra del proveedor; si se pasan sus líneas de historial, también por material comprado.
export function buscarProveedores(lista, q, lineas = []) {
  const t = normNombre(q);
  if (!t) return lista;
  const partes = t.split(/\s+/);
  const mats = new Map();
  for (const l of lineas) if (l.proveedorId) mats.set(l.proveedorId, (mats.get(l.proveedorId) || "") + " " + l.material);
  return lista.filter((p) => { const s = normNombre(texto(p) + " " + (mats.get(p.id) || "")); return partes.every((x) => s.includes(x)); });
}
export const rubrosDe = (lista) => [...new Set(lista.flatMap((p) => p.rubros || []))].sort((a, b) => a.localeCompare(b, "es"));

// ---------- compras ----------
const r2 = (n) => Math.round((Number(n) || 0) * 100) / 100;
export const totalCompra = (items = []) => r2(items.reduce((s, it) => s + r2((Number(it.cantidad) || 0) * (Number(it.precio) || 0)), 0));

export function validarCompra(c, proveedores = []) {
  const p = proveedores.find((x) => x.id === c.proveedorId);
  if (!p) throw new Error("Elige el proveedor.");
  if (!/^\d{4}-\d{2}-\d{2}$/.test(c.fecha || "")) throw new Error("Falta la fecha de la compra.");
  const items = (c.items || []).map((it) => ({ material: String(it.material || "").trim(), cantidad: Number(it.cantidad) || 0, unidad: String(it.unidad || "un").trim(),
    precio: r2(it.precio) })).filter((it) => it.material || it.cantidad || it.precio);
  if (!items.length) throw new Error("Agrega al menos un material.");
  items.forEach((it, i) => {
    if (!it.material) throw new Error(`Falta el material de la línea ${i + 1}.`);
    if (!(it.cantidad > 0)) throw new Error(`La cantidad de "${it.material}" debe ser mayor que cero.`);
    if (it.precio < 0) throw new Error(`El precio de "${it.material}" no puede ser negativo.`);
  });
  return { ...c, proveedor: p.nombre, rut: p.rut || "", documento: String(c.documento || "").trim(), moneda: c.moneda || "CLP",
    notas: String(c.notas || "").trim(), items: items.map((it) => ({ ...it, total: r2(it.cantidad * it.precio) })), total: totalCompra(items) };
}

// ---------- historial ----------
// A qué proveedor de la cartera corresponde un gasto de Centros de costo: por id (si se eligió de la cartera), por
// RUT, o por nombre. null si no es de ninguno.
export function proveedorDeGasto(g, proveedores) {
  if (g.proveedorId) { const p = proveedores.find((x) => x.id === g.proveedorId); if (p) return p; }
  const rut = claveRut(g.rutProveedor || g.documentoTributario?.rut);
  if (rut) { const p = proveedores.find((x) => x.rut && claveRut(x.rut) === rut); if (p) return p; }
  const n = normNombre(g.proveedor);
  return n ? proveedores.find((x) => normNombre(x.nombre) === n) || null : null;
}

// Una línea por material comprado, de las dos fuentes, de la más nueva a la más antigua:
//   { origen: "compra" | "gasto", ref, proveedorId, proveedor, fecha, material, cantidad, unidad, precio, total, moneda,
//     totalCLP, documento, centro, centroId, categoria }
// Los gastos no traen cantidad ni precio unitario (salvo los leídos de una factura): quedan en null.
export function lineasHistorial({ proveedores = [], compras = [], gastos = [] } = {}) {
  const out = [];
  for (const c of compras) {
    const p = proveedores.find((x) => x.id === c.proveedorId);
    for (const it of c.items || []) {
      out.push({ origen: "compra", ref: c.id, proveedorId: c.proveedorId, proveedor: p?.nombre || c.proveedor || "", fecha: c.fecha, material: it.material,
        cantidad: it.cantidad, unidad: it.unidad || "", precio: it.precio, total: it.total ?? r2(it.cantidad * it.precio), moneda: c.moneda || "CLP",
        totalCLP: (c.moneda || "CLP") === "CLP" ? (it.total ?? r2(it.cantidad * it.precio)) : null, documento: c.documento || "", centro: "", centroId: "", categoria: "" });
    }
  }
  for (const g of gastos) {
    const p = proveedorDeGasto(g, proveedores);
    if (!p) continue;
    const cant = Number(g.cantidad) || null, precio = g.precio != null && g.precio !== "" ? Number(g.precio) : null;
    out.push({ origen: "gasto", ref: g.id, proveedorId: p.id, proveedor: p.nombre, fecha: g.fecha, material: g.descripcion || "", cantidad: cant, unidad: g.unidad || "",
      precio: cant && precio != null ? precio : null, total: Number(g.monto) || 0, moneda: g.moneda || "CLP", totalCLP: Number.isFinite(Number(g.montoCLP)) ? Number(g.montoCLP) : null,
      documento: g.documento || "", centro: g.centro || "", centroId: g.centroId || "", categoria: g.categoria || "" });
  }
  return out.sort((a, b) => String(b.fecha).localeCompare(String(a.fecha)) || a.material.localeCompare(b.material, "es"));
}

export function resumenProveedor(p, lineas) {
  const propias = lineas.filter((l) => l.proveedorId === p.id);
  const docs = new Set(propias.map((l) => `${l.origen}:${l.origen === "compra" ? l.ref : l.documento || l.ref}`));
  return { lineas: propias.length, compras: docs.size, ultima: propias[0]?.fecha || "",
    totalCLP: Math.round(propias.reduce((s, l) => s + (Number(l.totalCLP) || 0), 0)) };
}

// Materiales comprados, agrupados por nombre: veces, última compra y el menor precio unitario en pesos.
// De los gastos de Centros de costo sólo cuentan Materiales y Equipos (no subcontratos, mano de obra ni viáticos).
//   [{ material, veces, ultima: linea, menor: linea | null, proveedores: [nombres] }]
export const CATEGORIAS_MATERIAL = ["Materiales", "Equipos"];
export function materiales(lineas, q = "") {
  const t = normNombre(q).split(/\s+/).filter(Boolean);
  const grupos = new Map();
  for (const l of lineas) {
    const k = normNombre(l.material);
    if (l.origen === "gasto" && l.categoria && !CATEGORIAS_MATERIAL.includes(l.categoria)) continue;
    if (!k || (t.length && !t.every((x) => normNombre(`${l.material} ${l.proveedor}`).includes(x)))) continue;
    const g = grupos.get(k) || { material: l.material, veces: 0, ultima: null, menor: null, proveedores: new Set() };
    g.veces++; g.proveedores.add(l.proveedor);
    if (!g.ultima || l.fecha > g.ultima.fecha) g.ultima = l;
    if (l.precio != null && l.moneda === "CLP" && (!g.menor || l.precio < g.menor.precio)) g.menor = l;
    grupos.set(k, g);
  }
  return [...grupos.values()].map((g) => ({ ...g, proveedores: [...g.proveedores].sort((a, b) => a.localeCompare(b, "es")) }))
    .sort((a, b) => String(b.ultima.fecha).localeCompare(String(a.ultima.fecha)) || a.material.localeCompare(b.material, "es"));
}

// ---------- SharePoint ----------
const parse = (s, d) => { try { return s ? JSON.parse(s) : d; } catch { return d; } };
export const COLS_PROVEEDORES = ["Rut", "Rubros", "Ciudad", { name: "Datos", multi: true }];
export const proveedorDeItem = (it) => {
  const f = it.fields || {}, d = parse(f.Datos, {});
  return { id: it.id, nombre: f.Title || "", rut: f.Rut || "", ciudad: f.Ciudad || "", rubros: parseRubros(d.rubros || f.Rubros),
    giro: d.giro || "", direccion: d.direccion || "", web: d.web || "", contactos: d.contactos || [], notas: d.notas || "",
    modificado: it.lastModifiedDateTime || "", modificadoPor: it.lastModifiedBy?.user?.displayName || "" };
};
export const proveedorACampos = (p) => ({ Title: p.nombre, Rut: p.rut || "", Rubros: (p.rubros || []).join("; ").slice(0, 255), Ciudad: p.ciudad || "",
  Datos: JSON.stringify({ giro: p.giro || "", direccion: p.direccion || "", web: p.web || "", rubros: p.rubros || [], contactos: p.contactos || [], notas: p.notas || "" }) });

export const COLS_COMPRAS = ["ProveedorId", "Proveedor", "Rut", "Fecha", "Documento", "Moneda", "Total", "RegistradoPor", { name: "Datos", multi: true }];
export const compraDeItem = (it) => {
  const f = it.fields || {}, d = parse(f.Datos, {});
  return { ...d, id: it.id, proveedorId: String(f.ProveedorId || ""), proveedor: f.Proveedor || "", rut: f.Rut || "", fecha: f.Fecha || "", documento: f.Documento || "",
    moneda: f.Moneda || "CLP", total: Number(f.Total) || 0, items: d.items || [], creado: it.createdDateTime || "" };
};
export const compraACampos = (c) => {
  const { id, creado, proveedorId, proveedor, rut, fecha, documento, moneda, total, ...datos } = c;
  return { Title: c.documento || `Compra ${c.fecha}`, ProveedorId: String(proveedorId || ""), Proveedor: proveedor || "", Rut: rut || "", Fecha: fecha || "",
    Documento: documento || "", Moneda: moneda || "CLP", Total: String(total ?? ""), RegistradoPor: c.registradoPor || "", Datos: JSON.stringify(datos) };
};

const nombres = (cols) => cols.map((c) => c.name || c);
const multis = (cols) => cols.filter((c) => c.multi).map((c) => c.name);

export class ProveedoresStore {
  constructor(graph, cfg = proveedoresConfig()) {
    this.cfg = cfg;
    this.location = `${cfg.hostname}${cfg.sitio}`;
    this.l = {
      proveedores: new SpList(graph, cfg.hostname, cfg.sitio, cfg.listas.proveedores, nombres(COLS_PROVEEDORES), multis(COLS_PROVEEDORES)),
      compras: new SpList(graph, cfg.hostname, cfg.sitio, cfg.listas.compras, nombres(COLS_COMPRAS), multis(COLS_COMPRAS)),
    };
  }
  // { proveedores, compras: "ok" | "missing" | "error" } (el error en this.error)
  async estado() {
    if (!this.cfg.sitio) { this.error = "falta /config/sitio-admin.js (sitio de administración)"; return { proveedores: "error", compras: "error" }; }
    const out = {};
    await Promise.all(Object.entries(this.l).map(async ([k, l]) => {
      try { await l.list(); out[k] = l.status; }
      catch (e) {
        out[k] = "error";
        this.error = e.status === 403 ? `sin permiso en el sitio ${this.location}` : e.status === 404 ? `no encontré el sitio ${this.location} (revisa /config/sitio-admin.js)` : e.message;
      }
    }));
    return out;
  }
  async crearListas() { for (const l of Object.values(this.l)) await l.create(); }
  async proveedores() { return (await this.l.proveedores.items(proveedorDeItem)).sort((a, b) => a.nombre.localeCompare(b.nombre, "es")); }
  async guardar(p) {
    const f = proveedorACampos(p);
    if (p.id) { await this.l.proveedores.patch(p.id, f); return { ...p, modificado: new Date().toISOString() }; }
    const r = await this.l.proveedores.add(f); return { ...p, id: r.id, modificado: new Date().toISOString() };
  }
  quitar(id) { return this.l.proveedores.remove(id); }
  compras() { return this.l.compras.items(compraDeItem); }
  async guardarCompra(c) {
    const f = compraACampos(c);
    if (c.id) { await this.l.compras.patch(c.id, f); return c; }
    const r = await this.l.compras.add(f); return { ...c, id: r.id, creado: new Date().toISOString() };
  }
  quitarCompra(id) { return this.l.compras.remove(id); }
}

export class MockProveedoresStore {
  constructor({ proveedores = [], compras = [] } = {}) { this.d = structuredClone({ proveedores, compras }); this.location = "demo"; let n = 700; this._id = () => String(++n); }
  async estado() { return { proveedores: "ok", compras: "ok" }; }
  async crearListas() {}
  _put(k, x) { const v = { ...structuredClone(x), id: x.id || this._id() }; this.d[k] = this.d[k].filter((y) => y.id !== v.id).concat(v); return structuredClone(v); }
  async proveedores() { return structuredClone(this.d.proveedores).sort((a, b) => a.nombre.localeCompare(b.nombre, "es")); }
  async guardar(p) { return this._put("proveedores", { ...p, modificado: new Date().toISOString() }); }
  async quitar(id) { this.d.proveedores = this.d.proveedores.filter((x) => x.id !== id); }
  async compras() { return structuredClone(this.d.compras); }
  async guardarCompra(c) { return this._put("compras", { creado: new Date().toISOString(), ...c }); }
  async quitarCompra(id) { this.d.compras = this.d.compras.filter((x) => x.id !== id); }
}
