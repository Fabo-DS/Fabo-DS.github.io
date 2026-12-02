// Registro de actividad de documentos, para las métricas de la página Gestión de usuarios.
//
// Cada vez que alguien sube, modifica o ve un documento desde Gestión documental se agrega
// una fila a la lista de SharePoint "ActividadDocumentos" (mismo sitio que UsuariosPlataforma).
// La página /usuarios/ suma esas filas por usuario para la última semana o el último mes.
//
// Parte pura (se prueba con `node --test sharepoint/tests/actividad.test.mjs`):
//   ACCIONES, PERIODOS, desdePeriodo, resumirActividad, totales.
// Parte SharePoint:
//   ActivityLog   escribe y lee la lista.  MockActivity  datos simulados para ?demo=1.
//
// Columnas (todas texto): Title (nombre del documento), Usuario (correo), Accion
// (Subido | Modificado | Visto), Proyecto (código), ElementoId, Fecha (ISO). Se usa la columna
// Fecha propia en vez de "Created" para poder filtrar y para importar datos antiguos si hiciera falta.

import { SpList, sharedRolesConfig, normEmail } from "./roles.js";

export const ACCIONES = { SUBIR: "Subido", MODIFICAR: "Modificado", VER: "Visto" };
export const PERIODOS = { semana: { dias: 7, texto: "Últimos 7 días" }, mes: { dias: 30, texto: "Últimos 30 días" } };
export const LISTA_ACTIVIDAD = "ActividadDocumentos";
export const COLS = ["Usuario", "Accion", "Proyecto", "ElementoId", "Fecha"];

export function desdePeriodo(periodo, ahora = new Date()) {
  const dias = PERIODOS[periodo]?.dias ?? 7;
  return new Date(ahora.getTime() - dias * 86400000);
}

// eventos: [{ usuario, accion, proyecto, elementoId, fecha }]
// Devuelve Map correo -> { subidos, modificados, vistos, documentos (distintos), ultima (ISO) }.
export function resumirActividad(eventos, { desde = null, hasta = null, proyecto = null } = {}) {
  const out = new Map();
  const d = desde ? new Date(desde).getTime() : -Infinity, h = hasta ? new Date(hasta).getTime() : Infinity;
  for (const e of eventos || []) {
    const t = new Date(e.fecha).getTime();
    if (!(t >= d && t <= h)) continue;
    if (proyecto && String(e.proyecto || "").toLowerCase() !== String(proyecto).toLowerCase()) continue;
    const k = normEmail(e.usuario);
    if (!k) continue;
    const r = out.get(k) || { subidos: 0, modificados: 0, vistos: 0, docs: new Set(), ultima: null };
    if (e.accion === ACCIONES.SUBIR) r.subidos++;
    else if (e.accion === ACCIONES.MODIFICAR) r.modificados++;
    else if (e.accion === ACCIONES.VER) r.vistos++;
    else continue;
    if (e.elementoId) r.docs.add(e.elementoId);
    if (!r.ultima || t > new Date(r.ultima).getTime()) r.ultima = new Date(t).toISOString();
    out.set(k, r);
  }
  for (const r of out.values()) { r.documentos = r.docs.size; delete r.docs; }
  return out;
}

export function totales(resumen) {
  const t = { subidos: 0, modificados: 0, vistos: 0, activos: 0 };
  for (const r of resumen.values()) {
    t.subidos += r.subidos; t.modificados += r.modificados; t.vistos += r.vistos;
    if (r.subidos + r.modificados + r.vistos) t.activos++;
  }
  return t;
}

const deItem = (it) => {
  const f = it.fields || {};
  return { usuario: f.Usuario || "", accion: f.Accion || "", proyecto: f.Proyecto || "", elementoId: f.ElementoId || "",
    nombre: f.Title || "", fecha: f.Fecha || it.createdDateTime || "" };
};

export class ActivityLog {
  // graph(url, opts) llama a Microsoft Graph y devuelve el JSON (mismo contrato que RoleRegistry).
  constructor(graph, cfg = sharedRolesConfig()) {
    this.list = new SpList(graph, cfg.hostname, cfg.sitio, cfg.listaActividad || LISTA_ACTIVIDAD, COLS);
    this.location = `${cfg.hostname}${cfg.sitio}`;
  }
  get name() { return this.list.name; }
  // "ok" | "missing" | "error" | "unknown"
  async estado() {
    try { await this.list.list(); } catch (e) { this.list.status = "error"; this.list.error = e.message; }
    return this.list.status;
  }
  async crear() { return this.list.create(); }

  // Agrega un evento. Nunca lanza: si la lista no existe o falla la red, la acción del usuario sigue.
  async registrar({ accion, usuario, proyecto = "", elementoId = "", nombre = "" }) {
    try {
      if (this.list.status === "missing" || this.list.status === "error") return false;
      if (!(await this.list.list())) return false;
      await this.list.add({ Title: String(nombre).slice(0, 255), Usuario: normEmail(usuario), Accion: accion,
        Proyecto: proyecto || "", ElementoId: elementoId || "", Fecha: new Date().toISOString() });
      return true;
    } catch (e) {
      console.warn("No se pudo registrar la actividad", e);
      return false;
    }
  }

  // Eventos desde una fecha. Lee todo y filtra aquí: la columna Fecha no está indexada.
  async eventos(desde = null) {
    const todos = await this.list.items(deItem);
    if (!desde) return todos;
    const d = new Date(desde).getTime();
    return todos.filter((e) => new Date(e.fecha).getTime() >= d);
  }
}

// Datos simulados para el modo demo: actividad de los últimos 30 días para los usuarios de DEMO_USERS.
export class MockActivity {
  constructor(usuarios = [], ahora = new Date()) {
    this.location = "demo"; this.name = LISTA_ACTIVIDAD;
    const perfil = { "Jefe de proyecto": [2, 6, 20], Ingeniero: [5, 9, 25], Visita: [0, 0, 8], Administrador: [1, 2, 10] };
    let semilla = 7;
    const azar = () => ((semilla = (semilla * 9301 + 49297) % 233280) / 233280);
    this.lista = [];
    for (const u of usuarios) {
      const [s, m, v] = perfil[u.rol] || [1, 1, 5];
      const proy = u.proyectos?.[0] || "PRY01";
      const add = (accion, n) => {
        for (let i = 0; i < n; i++) {
          this.lista.push({ usuario: u.correo, accion, proyecto: proy, elementoId: `d${Math.floor(azar() * 40)}`,
            fecha: new Date(ahora.getTime() - azar() * 30 * 86400000).toISOString() });
        }
      };
      add(ACCIONES.SUBIR, s); add(ACCIONES.MODIFICAR, m); add(ACCIONES.VER, v);
    }
  }
  async estado() { return "ok"; }
  async crear() {}
  async registrar(e) { this.lista.push({ ...e, fecha: new Date().toISOString() }); return true; }
  async eventos(desde = null) {
    const d = desde ? new Date(desde).getTime() : -Infinity;
    return this.lista.filter((e) => new Date(e.fecha).getTime() >= d);
  }
}
