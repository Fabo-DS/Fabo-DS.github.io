// Control de usuarios por roles de la plataforma documental.
//
// Parte pura (sin red ni DOM, se prueba con `node --test sharepoint/tests/roles.test.mjs`):
//   ROLES, normalizeRole, resolveUser, permissions, visibleProjects, canResolveRequest.
// Parte SharePoint:
//   RoleRegistry      lee y escribe las listas "UsuariosPlataforma" y "SolicitudesBorrado".
//   MockRoleRegistry  lo mismo en memoria para el modo demo.
//
// Lo importan el explorador y el control documental:  import { ... } from "/sharepoint/roles.js";
//
// IMPORTANTE: esto ordena la interfaz (qué botones ve cada uno). La protección real de los archivos
// la dan los permisos de SharePoint; ver la sección "Permisos en SharePoint" del README.

export const ROLES = {
  VISITA: "Visita",
  INGENIERO: "Ingeniero",
  JEFE: "Jefe de proyecto",
  ADMIN: "Administrador",
};
export const ROLE_LIST = [ROLES.VISITA, ROLES.INGENIERO, ROLES.JEFE, ROLES.ADMIN];

// Centros de costo (utilidad, gastos): sólo jefes de proyecto y administradores (pedido de Fabian, 2026-12-03).
export const ROLES_CENTROS = [ROLES.JEFE, ROLES.ADMIN];
export const puedeCentrosCosto = (user) => ROLES_CENTROS.includes(user?.role);
// Cartera de clientes (/clientes/): la ven y modifican jefes de proyecto y administradores (pedido de Fabian, 2026-12-06).
export const ROLES_CARTERA = [ROLES.JEFE, ROLES.ADMIN];
export const puedeCartera = (user) => ROLES_CARTERA.includes(user?.role);

export const ROLE_INFO = {
  [ROLES.VISITA]: "Ve y descarga los documentos de sus proyectos. No sube ni borra.",
  [ROLES.INGENIERO]: "Sube y edita archivos en sus proyectos. Sus borrados esperan la aprobación del jefe de proyecto.",
  [ROLES.JEFE]: "Lleva sus proyectos y agrega proyectos nuevos: sube, borra y aprueba o rechaza los borrados de los ingenieros.",
  [ROLES.ADMIN]: "Crea usuarios y proyectos y asigna roles. Ve todos los proyectos.",
};

export const REQUEST = { PENDING: "Pendiente", APPROVED: "Aprobada", REJECTED: "Rechazada" };

// Sitio de ADMINISTRACIÓN donde viven las listas sensibles (usuarios, solicitudes, actividad, proyectos).
// Lo define /config/sitio-admin.js; esto es el respaldo si la página no cargó ese archivo.
export const SITIO_ADMIN_DEFAULTS = {
  hostname: "abscontrolcl.sharepoint.com",
  sitio: "/sites/Administracion",
  sitioAnterior: "/sites/Tovaku",
  grupos: { usuarios: "Plataforma Usuarios", administradores: "Plataforma Administradores", jefes: "Plataforma Jefes" },
};
export function adminSiteConfig() {
  const a = (typeof window !== "undefined" && window.ABSOLUTE_SITIO_ADMIN) || {};
  return { ...SITIO_ADMIN_DEFAULTS, ...a, grupos: { ...SITIO_ADMIN_DEFAULTS.grupos, ...(a.grupos || {}) } };
}

export const ROLES_DEFAULTS = {
  hostname: SITIO_ADMIN_DEFAULTS.hostname,
  sitio: SITIO_ADMIN_DEFAULTS.sitio,
  listaUsuarios: "UsuariosPlataforma",
  listaSolicitudes: "SolicitudesBorrado",
  administradores: [],
  rolPorDefecto: ROLES.VISITA,
};

export function sharedRolesConfig() {
  const w = typeof window !== "undefined" ? window : {};
  const admin = adminSiteConfig();
  const r = w.ABSOLUTE_ROLES || {};
  return { ...ROLES_DEFAULTS, ...r, hostname: r.hostname || admin.hostname, sitio: r.sitio || admin.sitio };
}

// ---------- lógica pura ----------
export const normEmail = (s) => String(s || "").trim().toLowerCase();
export const sameCode = (a, b) => String(a || "").toLowerCase() === String(b || "").toLowerCase();
export const parseCodes = (s) => (Array.isArray(s) ? s : String(s || "").split(/[;,]/)).map((x) => String(x).trim()).filter(Boolean);

// Acepta variantes escritas a mano en la lista ("jefe", "Admin", "ingeniera"…).
export function normalizeRole(r) {
  const s = String(r || "").trim().toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
  if (/^admin/.test(s)) return ROLES.ADMIN;
  if (/^jefe/.test(s)) return ROLES.JEFE;
  if (/^ingenier/.test(s)) return ROLES.INGENIERO;
  if (/^visit/.test(s)) return ROLES.VISITA;
  return null;
}

// Decide quién es el usuario que inició sesión.
//   account: { email, name }   users: registros de la lista   cfg: sharedRolesConfig()
//   listReadable: se pudo consultar el sitio de la lista (existe o falta, pero no hubo error de acceso)
// Si todavía no hay ningún administrador registrado (configuración inicial), quien entra es
// administrador provisional para poder crear las listas y registrarse. Eso sólo vale para quien
// puede entrar al sitio de administración: si la lectura falla (sin acceso), entra con el rol por defecto.
// Si un correo quedó registrado más de una vez, manda el registro con el rol más alto.
const RANGO = [ROLES.VISITA, ROLES.INGENIERO, ROLES.JEFE, ROLES.ADMIN];
function registroDe(users, email) {
  const recs = (users || []).filter((u) => normEmail(u.correo) === email);
  return recs.sort((a, b) => RANGO.indexOf(normalizeRole(b.rol)) - RANGO.indexOf(normalizeRole(a.rol)))[0];
}
export function resolveUser(account, users, cfg = ROLES_DEFAULTS, listReadable = true) {
  const email = normEmail(account?.email || account?.username);
  const name = account?.name || email;
  const bootstrap = (cfg.administradores || []).map(normEmail);
  const rec = registroDe(users, email);
  if (bootstrap.includes(email)) {
    return { email, name: rec?.nombre || name, role: ROLES.ADMIN, projects: rec?.proyectos || [], id: rec?.id, registered: !!rec, source: "config" };
  }
  if (rec && normalizeRole(rec.rol)) {
    return { email, name: rec.nombre || name, role: normalizeRole(rec.rol), projects: parseCodes(rec.proyectos), id: rec.id, registered: true, source: "lista" };
  }
  const hasAdmin = (users || []).some((u) => normalizeRole(u.rol) === ROLES.ADMIN) || bootstrap.length > 0;
  if (!hasAdmin && listReadable) {
    return { email, name, role: ROLES.ADMIN, projects: [], registered: false, source: "inicial", provisional: true };
  }
  return { email, name, role: normalizeRole(cfg.rolPorDefecto) || ROLES.VISITA, projects: [], registered: false, source: "defecto" };
}

const isAdmin = (u) => u?.role === ROLES.ADMIN;
export const inProject = (u, code) => isAdmin(u) || (u?.projects || []).some((c) => sameCode(c, code));

// Proyectos que puede ver el usuario.
export function visibleProjects(user, projects) {
  if (isAdmin(user)) return projects;
  return projects.filter((p) => inProject(user, p.codigo ?? p.code));
}

// Proyecto creado por este usuario (columna CreadoPor de la lista Proyectos).
export const creadoPor = (user, p) => !!p?.creadoPor && !!user?.email && normEmail(p.creadoPor) === normEmail(user.email);

// El jefe que creó un proyecto lo ve de inmediato, aunque un administrador aún no lo haya puesto en su fila de usuarios.
export function conProyectosCreados(user, projects) {
  if (!user || user.role !== ROLES.JEFE) return user;
  const extra = (projects || []).filter((p) => creadoPor(user, p) && !inProject(user, p.codigo)).map((p) => p.codigo);
  return extra.length ? { ...user, projects: [...(user.projects || []), ...extra] } : user;
}

// Filas de usuario que hay que poner al día porque un jefe creó proyectos que aún no tiene asignados.
// Devuelve [{ user, proyectos }] (proyectos = lista completa nueva). Sólo jefes de proyecto: un admin ya ve todo.
export function asignacionesPendientes(projects, users) {
  const out = [];
  for (const u of users || []) {
    if (normalizeRole(u.rol) !== ROLES.JEFE || !normEmail(u.correo)) continue;
    const tiene = parseCodes(u.proyectos);
    const faltan = (projects || []).filter((p) => p.creadoPor && normEmail(p.creadoPor) === normEmail(u.correo)
      && !tiene.some((c) => sameCode(c, p.codigo))).map((p) => p.codigo.toUpperCase());
    if (faltan.length) out.push({ user: u, proyectos: [...tiene, ...new Set(faltan)] });
  }
  return out;
}

// Los usuarios guardan el CÓDIGO de sus proyectos. Si a un proyecto se le cambia el código, sus filas quedan con el antiguo.
// Códigos asignados a alguien que ya no son de ningún proyecto (los administradores no cuentan: ven todos).
export function codigosHuerfanos(users, projects) {
  const out = new Map();
  for (const u of users || []) {
    if (normalizeRole(u.rol) === ROLES.ADMIN) continue;
    for (const c of parseCodes(u.proyectos)) if (!(projects || []).some((p) => sameCode(p.codigo, c))) out.set(c.toUpperCase(), c.toUpperCase());
  }
  return [...out.values()];
}

// Filas de usuario que cambian al reemplazar códigos. cambios = [{ antes, ahora }]. Devuelve [{ user, proyectos }].
export function reemplazarCodigos(users, cambios) {
  const out = [];
  for (const u of users || []) {
    if (normalizeRole(u.rol) === ROLES.ADMIN) continue;
    const tiene = parseCodes(u.proyectos);
    if (!tiene.some((c) => cambios.some((x) => sameCode(x.antes, c)))) continue;
    out.push({ user: u, proyectos: [...new Set(tiene.map((c) => (cambios.find((x) => sameCode(x.antes, c))?.ahora || c).toUpperCase()))] });
  }
  return out;
}

// Qué puede hacer el usuario en un proyecto (project = {codigo} o null = toda la biblioteca).
export function permissions(user, project) {
  const role = user?.role;
  const code = project ? (project.codigo ?? project.code) : null;
  const member = code ? inProject(user, code) : isAdmin(user);
  const writer = member && (role === ROLES.INGENIERO || role === ROLES.JEFE || role === ROLES.ADMIN);
  const lead = member && (role === ROLES.JEFE || role === ROLES.ADMIN);
  return {
    read: member,
    upload: writer,
    createFolder: writer,
    editProps: writer,
    rename: writer,
    submitReview: writer,
    // "direct" = borra ya; "request" = crea una solicitud para el jefe de proyecto; false = no puede.
    delete: lead ? "direct" : writer ? "request" : false,
    // Compartir con clientes (./compartir.js): sólo el jefe del proyecto y los administradores.
    shareClient: lead && !!code,
    seeShared: role === ROLES.JEFE || isAdmin(user),
    approveDeletes: role === ROLES.JEFE || isAdmin(user),
    manageProjects: isAdmin(user),
    // Agregar proyectos nuevos (⚙ Proyectos): también el jefe de proyecto (pedido de Fabian, 2026-12-11). Quien lo crea
    // queda en él; editar/quitar proyectos ajenos y las plantillas siguen siendo de administradores.
    addProjects: isAdmin(user) || role === ROLES.JEFE,
    manageUsers: isAdmin(user),
    // Auditoría ISO 9001 (estructura de carpetas, revisión de códigos y permisos reales): sólo administradores.
    auditIso: isAdmin(user),
    wholeLibrary: isAdmin(user),
  };
}

// ¿Puede este usuario aprobar o rechazar esta solicitud de borrado?
export function canResolveRequest(user, req) {
  if (!req || req.estado !== REQUEST.PENDING) return false;
  if (isAdmin(user)) return true;
  return user?.role === ROLES.JEFE && inProject(user, req.proyecto);
}

// Valida y normaliza un usuario antes de guardarlo.
export function validateUser(data, all = []) {
  const correo = normEmail(data.correo);
  const nombre = String(data.nombre || "").trim();
  const rol = normalizeRole(data.rol);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(correo)) throw new Error("Escribe un correo válido (el de Microsoft 365).");
  if (!nombre) throw new Error("Falta el nombre.");
  if (!rol) throw new Error("Elige un rol.");
  if (all.some((u) => u.id !== data.id && normEmail(u.correo) === correo)) throw new Error(`Ya existe un usuario con el correo ${correo}.`);
  const proyectos = rol === ROLES.ADMIN ? [] : [...new Set(parseCodes(data.proyectos).map((c) => c.toUpperCase()))];
  return { id: data.id, nombre, correo, rol, proyectos };
}

// No dejar la plataforma sin administradores.
export function assertKeepsAnAdmin(all, change) {
  const after = all.filter((u) => u.id !== change.id).concat(change.remove ? [] : [change]);
  if (all.some((u) => normalizeRole(u.rol) === ROLES.ADMIN) && !after.some((u) => normalizeRole(u.rol) === ROLES.ADMIN)) {
    throw new Error("Debe quedar al menos un administrador.");
  }
}

// ---------- SharePoint ----------
export const USER_COLS = ["Correo", "Rol", "Proyectos"];
export const REQ_COLS = ["Proyecto", "BibliotecaId", "ElementoId", "Ruta", "EnlaceWeb", "Solicitante", "SolicitanteNombre",
  "Motivo", "Estado", "ResueltoPor", "FechaResolucion", "ComentarioResolucion"];

const userFromItem = (it) => {
  const f = it.fields || {};
  return { id: it.id, nombre: f.Title || "", correo: normEmail(f.Correo), rol: normalizeRole(f.Rol) || f.Rol || "", proyectos: parseCodes(f.Proyectos) };
};
const reqFromItem = (it) => {
  const f = it.fields || {};
  return {
    id: it.id, nombre: f.Title || "", proyecto: f.Proyecto || "", driveId: f.BibliotecaId || "", itemId: f.ElementoId || "",
    ruta: f.Ruta || "", webUrl: f.EnlaceWeb || "", solicitante: normEmail(f.Solicitante), solicitanteNombre: f.SolicitanteNombre || f.Solicitante || "",
    motivo: f.Motivo || "", estado: f.Estado || REQUEST.PENDING, resueltoPor: f.ResueltoPor || "", fechaResolucion: f.FechaResolucion || "",
    comentario: f.ComentarioResolucion || "", creado: it.createdDateTime || "",
  };
};

// Acceso a una lista de SharePoint por nombre (crea la lista si hace falta).
// Definición de una columna de texto para Graph (multilinea = nombres de columnas de texto largo).
export const colDef = (name, multilinea = []) => ({ name, text: multilinea.includes(name) ? { allowMultipleLines: true, textType: "plain" } : {} });

// graph → Map("host:/sitio" → Promise<siteId>)
const SITIOS = new WeakMap();

export class SpList {
  // multilinea: columnas de texto largo (más de 255 caracteres, ej. la estructura JSON de una plantilla).
  constructor(graph, hostname, sitePath, name, cols, multilinea = []) {
    Object.assign(this, { graph, hostname, sitePath, name, cols, multilinea });
    this.siteId = null; this.listId = null; this.status = "unknown"; this.error = null;
  }
  // El id del sitio se pide una sola vez por página: todas las listas del mismo sitio (y con la misma función
  // graph) comparten la misma consulta, aunque la pidan al mismo tiempo.
  async site() {
    if (!this.siteId) {
      let porSitio = SITIOS.get(this.graph);
      if (!porSitio) { porSitio = new Map(); SITIOS.set(this.graph, porSitio); }
      const k = `${this.hostname}:${this.sitePath}`;
      if (!porSitio.has(k)) {
        const p = this.graph(`/sites/${this.hostname}:${this.sitePath}?$select=id`).then((r) => r.id);
        p.catch(() => porSitio.delete(k));
        porSitio.set(k, p);
      }
      this.siteId = await porSitio.get(k);
    }
    return this.siteId;
  }
  // Dos llamadas simultáneas a list() hacen una sola consulta.
  async list() {
    if (this.listId) return this.listId;
    if (!this._listP) {
      this._listP = (async () => {
        const site = await this.site();
        try {
          this.listId = (await this.graph(`/sites/${site}/lists/${encodeURIComponent(this.name)}?$select=id`)).id;
          this.status = "ok";
          return this.listId;
        } catch (e) {
          if (e.status === 404) { this.status = "missing"; return null; }
          throw e;
        }
      })().finally(() => { this._listP = null; });
    }
    return this._listP;
  }
  async items(map) {
    const list = await this.list();
    if (!list) return [];
    const site = await this.site();
    const out = [];
    let url = `/sites/${site}/lists/${list}/items?$expand=fields($select=Title,${this.cols.join(",")})&$top=500`;
    while (url) {
      const page = await this.graph(url);
      out.push(...(page.value || []).map(map));
      url = page["@odata.nextLink"] || null;
    }
    this.status = "ok";
    return out;
  }
  async create() {
    if (await this.list()) return this.listId;
    const site = await this.site();
    const r = await this.graph(`/sites/${site}/lists`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ displayName: this.name, list: { template: "genericList" }, columns: this.cols.map((name) => colDef(name, this.multilinea)) }),
    });
    this.listId = r.id; this.status = "ok";
    return r.id;
  }
  async add(fields) {
    const site = await this.site(), list = await this.list();
    if (!list) throw new Error(`No existe la lista "${this.name}" en ${this.hostname}${this.sitePath}.`);
    return this.graph(`/sites/${site}/lists/${list}/items`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ fields }) });
  }
  async patch(id, fields) {
    const site = await this.site(), list = await this.list();
    return this.graph(`/sites/${site}/lists/${list}/items/${id}/fields`, { method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(fields) });
  }
  async remove(id) {
    const site = await this.site(), list = await this.list();
    return this.graph(`/sites/${site}/lists/${list}/items/${id}`, { method: "DELETE" });
  }
}

export class RoleRegistry {
  // graph(url, opts) llama a Microsoft Graph y devuelve el JSON (o lanza error con .status).
  constructor(graph, cfg = sharedRolesConfig()) {
    this.cfg = cfg; this.graph = graph;
    this.users = new SpList(graph, cfg.hostname, cfg.sitio, cfg.listaUsuarios, USER_COLS);
    this.requests = new SpList(graph, cfg.hostname, cfg.sitio, cfg.listaSolicitudes, REQ_COLS);
    this.location = `${cfg.hostname}${cfg.sitio}`;
  }
  get ready() { return this.users.status === "ok"; }
  get requestsReady() { return this.requests.status === "ok"; }

  async loadUsers() {
    try { return await this.users.items(userFromItem); }
    catch (e) { this.users.status = "error"; this.users.error = e.message; return []; }
  }
  // Devuelve { user, users }.
  async whoAmI(account) {
    const users = await this.loadUsers();
    return { user: resolveUser(account, users, this.cfg, this.users.status !== "error"), users };
  }
  // Crea las dos listas (necesita ser propietario del sitio).
  async createLists() { await this.users.create(); await this.requests.create(); }

  async saveUser(data, all) {
    const u = validateUser(data, all);
    assertKeepsAnAdmin(all, u);
    const fields = { Title: u.nombre, Correo: u.correo, Rol: u.rol, Proyectos: u.proyectos.join("; ") };
    if (u.id) { await this.users.patch(u.id, fields); return u; }
    const r = await this.users.add(fields);
    return { ...u, id: r.id };
  }
  async removeUser(id, all) {
    assertKeepsAnAdmin(all, { id, remove: true });
    await this.users.remove(id);
  }

  async loadRequests() {
    try { return (await this.requests.items(reqFromItem)).sort((a, b) => String(b.creado).localeCompare(String(a.creado))); }
    catch (e) { this.requests.status = "error"; this.requests.error = e.message; return []; }
  }
  // data = { nombre, proyecto, driveId, itemId, ruta, webUrl, motivo }
  async createRequest(data, user) {
    if (!(await this.requests.list())) {
      throw new Error(`Falta la lista "${this.cfg.listaSolicitudes}" en ${this.location}. Pídele al administrador que la cree desde 👥 Usuarios.`);
    }
    const fields = {
      Title: data.nombre, Proyecto: data.proyecto || "", BibliotecaId: data.driveId, ElementoId: data.itemId, Ruta: data.ruta || "",
      EnlaceWeb: data.webUrl || "", Solicitante: user.email, SolicitanteNombre: user.name, Motivo: data.motivo || "", Estado: REQUEST.PENDING,
    };
    const r = await this.requests.add(fields);
    return reqFromItem({ id: r.id, fields, createdDateTime: new Date().toISOString() });
  }
  // deleteItem(driveId, itemId) borra el archivo con el token del jefe de proyecto.
  async resolveRequest(req, approve, user, comentario, deleteItem) {
    if (!canResolveRequest(user, req)) throw new Error("No puedes resolver esta solicitud.");
    if (approve) {
      try { await deleteItem(req.driveId, req.itemId); }
      catch (e) { if (e.status !== 404) throw e; } // ya no existía: se da por borrado
    }
    const fields = { Estado: approve ? REQUEST.APPROVED : REQUEST.REJECTED, ResueltoPor: user.email, FechaResolucion: new Date().toISOString(), ComentarioResolucion: comentario || "" };
    await this.requests.patch(req.id, fields);
    return { ...req, estado: fields.Estado, resueltoPor: user.email, fechaResolucion: fields.FechaResolucion, comentario: fields.ComentarioResolucion };
  }
}

// ---------- demo ----------
export const DEMO_USERS = [
  { nombre: "Fabiola Admin", correo: "admin@absolute.example", rol: ROLES.ADMIN, proyectos: [] },
  { nombre: "Jorge Díaz", correo: "jorge.diaz@absolute.example", rol: ROLES.JEFE, proyectos: ["PRY01"] },
  { nombre: "Ana Pérez", correo: "ana.perez@absolute.example", rol: ROLES.INGENIERO, proyectos: ["PRY01", "GEN"] },
  { nombre: "Carlos Ruiz", correo: "carlos.ruiz@absolute.example", rol: ROLES.INGENIERO, proyectos: ["PRY02"] },
  { nombre: "Visita Cliente", correo: "visita@cliente.example", rol: ROLES.VISITA, proyectos: ["PRY01"] },
];

export class MockRoleRegistry {
  constructor(users = DEMO_USERS) {
    let n = 0;
    this._id = () => "u" + ++n;
    this.cfg = { ...ROLES_DEFAULTS, listaUsuarios: "UsuariosPlataforma", listaSolicitudes: "SolicitudesBorrado" };
    this.list = users.map((u) => ({ ...u, id: this._id() }));
    this.reqs = [];
    this.users = { status: "ok", name: this.cfg.listaUsuarios };
    this.requests = { status: "ok", name: this.cfg.listaSolicitudes };
    this.location = "Demo";
  }
  get ready() { return true; }
  get requestsReady() { return true; }
  async loadUsers() { return this.list.map((u) => ({ ...u })); }
  async whoAmI(account) { const users = await this.loadUsers(); return { user: resolveUser(account, users, this.cfg), users }; }
  async createLists() {}
  async saveUser(data, all) {
    const u = validateUser(data, all);
    assertKeepsAnAdmin(all, u);
    const rec = { ...u, id: u.id || this._id() };
    this.list = this.list.filter((x) => x.id !== rec.id).concat(rec);
    return rec;
  }
  async removeUser(id, all) { assertKeepsAnAdmin(all, { id, remove: true }); this.list = this.list.filter((u) => u.id !== id); }
  async loadRequests() { return this.reqs.map((r) => ({ ...r })).sort((a, b) => b.creado.localeCompare(a.creado)); }
  async createRequest(data, user) {
    const r = { id: "s" + (this.reqs.length + 1), ...data, solicitante: user.email, solicitanteNombre: user.name, estado: REQUEST.PENDING,
      resueltoPor: "", fechaResolucion: "", comentario: "", creado: new Date().toISOString() };
    this.reqs.push(r);
    return { ...r };
  }
  async resolveRequest(req, approve, user, comentario, deleteItem) {
    if (!canResolveRequest(user, req)) throw new Error("No puedes resolver esta solicitud.");
    if (approve) await deleteItem(req.driveId, req.itemId);
    const r = this.reqs.find((x) => x.id === req.id);
    Object.assign(r, { estado: approve ? REQUEST.APPROVED : REQUEST.REJECTED, resueltoPor: user.email, fechaResolucion: new Date().toISOString(), comentario: comentario || "" });
    return { ...r };
  }
}
