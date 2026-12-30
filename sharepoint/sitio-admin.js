// Sitio SharePoint de ADMINISTRACIÓN: listas sensibles de la plataforma (usuarios, solicitudes de borrado,
// actividad de documentos y registro de proyectos). Configuración en /config/sitio-admin.js.
//
// Lo usa Gestión de usuarios (/usuarios/) para:
//   1. ver dónde está cada lista (sitio de administración y sitio anterior, Tovaku);
//   2. crear las listas que falten y copiar los datos del sitio anterior (no borra nada allá);
//   3. proteger las listas: permisos propios en cada una, con dos grupos de SharePoint del sitio
//      ("Plataforma Usuarios" y "Plataforma Administradores") que se llenan desde UsuariosPlataforma.
//
// Parte pura (se prueba con node --test sharepoint/tests/sitio-admin.test.mjs):
//   listasAdmin, planPermisos, miembrosGrupos, claveFila.
// Parte SharePoint: AdminSite. Demo: MockAdminSite.
import { SpList, colDef, sharedRolesConfig, adminSiteConfig, USER_COLS, REQ_COLS, normalizeRole, normEmail, ROLES } from "./roles.js";
import { COLS as PROJ_COLS } from "./proyectos.js";
import { COLS as ACT_COLS, LISTA_ACTIVIDAD } from "./actividad.js";
import { SharePointPermissions, CUSTOM_LEVEL } from "./permisos.js";
import { LISTA_PLANTILLAS, COLS as PLANT_COLS, MULTILINEA as PLANT_MULTI } from "./plantillas.js";
import { COLS as COMP_COLS, MULTILINEA as COMP_MULTI, compartidosConfig } from "./compartir.js";

// Las listas que viven en el sitio de administración.
export function listasAdmin(roles = sharedRolesConfig(), proyectosLista = (typeof window !== "undefined" && window.ABSOLUTE_PROYECTOS_LISTA) || {}) {
  return [
    { clave: "usuarios", nombre: roles.listaUsuarios, cols: USER_COLS, unico: "Correo", texto: "Usuarios, roles y proyectos asignados" },
    { clave: "proyectos", nombre: proyectosLista.lista || "Proyectos", cols: PROJ_COLS, texto: "Registro de proyectos y su carpeta" },
    { clave: "solicitudes", nombre: roles.listaSolicitudes, cols: REQ_COLS, texto: "Solicitudes de borrado" },
    { clave: "actividad", nombre: roles.listaActividad || LISTA_ACTIVIDAD, cols: ACT_COLS, texto: "Actividad de documentos (métricas)" },
    { clave: "plantillas", nombre: LISTA_PLANTILLAS, cols: PLANT_COLS, multilinea: PLANT_MULTI, texto: "Plantillas de carpetas ISO por proyecto" },
    { clave: "compartidos", nombre: compartidosConfig().lista, cols: COMP_COLS, multilinea: COMP_MULTI, texto: "Documentos compartidos con clientes" },
  ];
}

// Permisos de cada lista. Los propietarios del sitio conservan siempre Control total.
//   usuarios / plantillas  todos los usuarios leen; sólo los administradores editan.
//   proyectos              todos leen; los jefes de proyecto (grupo "jefes") agregan y editan sin eliminar
//                          (pedido de Fabian, 2026-12-11); los administradores editan.
//   solicitudes            todos crean y editan (el jefe aprueba), sin eliminar.
//   compartidos            todos leen (para poner al día la copia al subir una versión); los jefes agregan y editan
//                          sin eliminar, así el registro de lo compartido no se pierde.
//   actividad              todos agregan filas, pero cada uno sólo ve las suyas; los administradores ven todo.
export function planPermisos(grupos) {
  const u = grupos.usuarios, a = grupos.administradores, j = grupos.jefes;
  return {
    usuarios: { asignaciones: { [u]: "Leer", [a]: "Editar" } },
    proyectos: { asignaciones: { [u]: "Leer", ...(j ? { [j]: CUSTOM_LEVEL } : {}), [a]: "Editar" } },
    plantillas: { asignaciones: { [u]: "Leer", [a]: "Editar" } },
    solicitudes: { asignaciones: { [u]: CUSTOM_LEVEL, [a]: "Editar" } },
    compartidos: { asignaciones: { [u]: "Leer", ...(j ? { [j]: CUSTOM_LEVEL } : {}), [a]: "Editar" } },
    actividad: { asignaciones: { [u]: CUSTOM_LEVEL, [a]: "Editar" }, soloPropios: true },
  };
}

// Quién va en cada grupo: todos los registrados en "usuarios"; los Administradores también en "administradores";
// los Jefes de proyecto también en "jefes".
export function miembrosGrupos(users, cfgAdmin = []) {
  const todos = new Set(), admins = new Set((cfgAdmin || []).map(normEmail).filter(Boolean)), jefes = new Set();
  for (const u of users || []) {
    const e = normEmail(u.correo), rol = normalizeRole(u.rol);
    if (!e || !rol) continue;
    todos.add(e);
    if (rol === ROLES.ADMIN) admins.add(e);
    if (rol === ROLES.JEFE) jefes.add(e);
  }
  for (const e of admins) { todos.add(e); jefes.delete(e); }
  return { usuarios: [...todos].sort(), administradores: [...admins].sort(), jefes: [...jefes].sort() };
}

// Clave de una fila para no copiarla dos veces (Title + columnas de la lista, sin espacios sobrantes).
// Con `unico` (p. ej. "Correo" en usuarios) la clave es sólo esa columna, sin mayúsculas: una persona
// cuyo rol cambió en el sitio nuevo no se vuelve a copiar con el rol viejo (eso duplicaba usuarios).
export function claveFila(fields, cols, unico = null) {
  if (unico) return JSON.stringify([unico, String(fields?.[unico] ?? "").trim().toLowerCase()]);
  return JSON.stringify(["Title", ...cols].map((c) => String(fields?.[c] ?? "").trim()));
}

// Lee todas las filas de una lista con todos sus campos (la lista vieja puede no tener alguna columna nueva).
async function filas(graph, spList) {
  const list = await spList.list();
  if (!list) return [];
  const site = await spList.site();
  const out = [];
  let url = `/sites/${site}/lists/${list}/items?$expand=fields&$top=500`;
  while (url) {
    const page = await graph(url);
    out.push(...(page.value || []).map((it) => it.fields || {}));
    url = page["@odata.nextLink"] || null;
  }
  return out;
}

export class AdminSite {
  // graph(url, opts) → JSON de Microsoft Graph (mismo contrato que RoleRegistry); auth.getToken(scopes) para la API REST.
  constructor(graph, auth, cfg = adminSiteConfig()) {
    this.graph = graph; this.auth = auth; this.cfg = cfg;
    this.defs = listasAdmin();
    const roles = sharedRolesConfig();
    // Las listas de roles pueden apuntar a otro sitio si alguien lo fijó en /config/roles.js; el resto, al de administración.
    this.sitio = roles.sitio || cfg.sitio;
    this.location = `${cfg.hostname}${this.sitio}`;
    this.url = `https://${cfg.hostname}${this.sitio}`;
    this.nueva = Object.fromEntries(this.defs.map((d) => [d.clave, new SpList(graph, cfg.hostname, this.sitio, d.nombre, d.cols, d.multilinea)]));
    this.vieja = cfg.sitioAnterior && cfg.sitioAnterior !== this.sitio
      ? Object.fromEntries(this.defs.map((d) => [d.clave, new SpList(graph, cfg.hostname, cfg.sitioAnterior, d.nombre, d.cols, d.multilinea)]))
      : null;
  }

  // [{ clave, nombre, texto, nueva: "ok"|"missing"|"error", anterior: "ok"|"missing"|"error"|null, filasAnterior }]
  async estado() {
    const out = [];
    for (const d of this.defs) {
      const r = { ...d, nueva: "unknown", anterior: null, filasAnterior: 0, error: "" };
      try { await this.nueva[d.clave].list(); r.nueva = this.nueva[d.clave].status; }
      catch (e) { r.nueva = "error"; r.error = e.message; }
      if (this.vieja) {
        try {
          const l = this.vieja[d.clave];
          if (await l.list()) { r.anterior = "ok"; r.filasAnterior = (await filas(this.graph, l)).length; }
          else r.anterior = "missing";
        } catch (e) { r.anterior = e.status === 404 ? "missing" : "error"; }
      }
      out.push(r);
    }
    return out;
  }

  // Crea en el sitio de administración las listas que falten (necesita ser propietario del sitio).
  async crearListas() {
    for (const d of this.defs) await this.nueva[d.clave].create();
  }

  // Crea las listas que falten y copia las filas del sitio anterior que aún no estén. No borra nada.
  // progreso({ lista, hechas, total }). Devuelve { [clave]: { copiadas, yaEstaban } }.
  async migrar(progreso = () => {}) {
    if (!this.vieja) throw new Error("No hay un sitio anterior configurado (sitioAnterior en /config/sitio-admin.js).");
    const res = {};
    for (const d of this.defs) {
      const origen = this.vieja[d.clave], destino = this.nueva[d.clave];
      res[d.clave] = { copiadas: 0, yaEstaban: 0 };
      let datos;
      try { datos = await filas(this.graph, origen); }
      catch (e) { if (e.status === 404) continue; throw e; }
      if (!(await origen.list())) continue;
      await destino.create();
      await this._columnas(destino, d.cols, d.multilinea);
      const ya = new Set((await filas(this.graph, destino)).map((f) => claveFila(f, d.cols, d.unico)));
      let n = 0;
      for (const f of datos) {
        n++;
        const k = claveFila(f, d.cols, d.unico);
        if (ya.has(k)) { res[d.clave].yaEstaban++; continue; }
        const campos = { Title: f.Title ?? "" };
        for (const c of d.cols) if (f[c] != null && f[c] !== "") campos[c] = String(f[c]);
        await destino.add(campos);
        ya.add(k);
        res[d.clave].copiadas++;
        progreso({ lista: d.nombre, hechas: n, total: datos.length });
      }
    }
    return res;
  }

  // Agrega a una lista existente las columnas de texto que le falten.
  async _columnas(spList, cols, multilinea = []) {
    const site = await spList.site(), list = await spList.list();
    const have = new Set(((await this.graph(`/sites/${site}/lists/${list}/columns?$select=name`)).value || []).map((c) => c.name));
    for (const name of cols.filter((c) => !have.has(c))) {
      await this.graph(`/sites/${site}/lists/${list}/columns`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(colDef(name, multilinea)) });
    }
  }

  _perm() { return this._p || (this._p = new SharePointPermissions(this.auth, this.url)); }

  // Deja los dos grupos con los usuarios registrados. Devuelve { [grupo]: { added, removed } }.
  async sincronizarGrupos(users) {
    const m = miembrosGrupos(users, sharedRolesConfig().administradores);
    const g = this.cfg.grupos, p = this._perm();
    return {
      [g.usuarios]: await p.syncGroup(g.usuarios, m.usuarios),
      [g.administradores]: await p.syncGroup(g.administradores, m.administradores),
      ...(g.jefes ? { [g.jefes]: await p.syncGroup(g.jefes, m.jefes) } : {}),
    };
  }

  // Sincroniza los grupos sólo si ya se protegieron las listas (si el grupo existe). Nunca lanza.
  async sincronizarSiProtegido(users) {
    try {
      if (!(await this._perm().findGroup(this.cfg.grupos.usuarios))) return false;
      await this.sincronizarGrupos(users);
      return true;
    } catch (e) { console.warn("No se pudieron sincronizar los grupos del sitio de administración", e); return false; }
  }

  // Grupos + permisos propios en cada lista existente.
  async proteger(users) {
    const grupos = await this.sincronizarGrupos(users);
    const plan = planPermisos(this.cfg.grupos), p = this._perm(), listas = [];
    for (const d of this.defs) {
      if (!(await this.nueva[d.clave].list())) continue;
      await p.applyList(d.nombre, plan[d.clave].asignaciones, { itemLevel: !!plan[d.clave].soloPropios });
      listas.push(d.nombre);
    }
    return { grupos, listas };
  }
}

// Demo: sitio de administración vacío y sitio anterior con datos, para ver el panel sin tenant.
export class MockAdminSite {
  constructor(cfg = adminSiteConfig()) {
    this.cfg = cfg; this.defs = listasAdmin();
    this.location = `${cfg.hostname}${cfg.sitio}`;
    this.creadas = new Set(); this.protegido = false;
    this.filasViejas = { usuarios: 5, proyectos: 3, solicitudes: 2, actividad: 40 };
  }
  async estado() {
    return this.defs.map((d) => ({ ...d, nueva: this.creadas.has(d.clave) ? "ok" : "missing", anterior: "ok", filasAnterior: this.filasViejas[d.clave] || 0, error: "" }));
  }
  async crearListas() { for (const d of this.defs) this.creadas.add(d.clave); }
  async migrar() {
    const res = {};
    for (const d of this.defs) { this.creadas.add(d.clave); res[d.clave] = { copiadas: this.filasViejas[d.clave] || 0, yaEstaban: 0 }; }
    return res;
  }
  async sincronizarSiProtegido() { return this.protegido; }
  async proteger(users) {
    this.protegido = true;
    const m = miembrosGrupos(users);
    return { grupos: { [this.cfg.grupos.usuarios]: { added: m.usuarios, removed: [] }, [this.cfg.grupos.administradores]: { added: m.administradores, removed: [] } },
      listas: this.defs.map((d) => d.nombre) };
  }
}
