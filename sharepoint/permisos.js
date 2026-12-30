// Permisos reales de SharePoint por rol y carpeta (ISO 9001, 7.5.3: control de acceso).
//
// La web sola no protege nada: esto aplica la matriz de /config/iso.js como permisos de SharePoint,
// para que quien no tenga acceso tampoco vea la carpeta desde SharePoint, Teams u OneDrive.
//
//   Por proyecto se crean 4 grupos de SharePoint en su sitio: "<COD> Visitas", "<COD> Ingenieros",
//   "<COD> Jefes" y "<COD> Administradores", con los usuarios de 👥 Usuarios según su rol y proyectos.
//   La carpeta del proyecto deja de heredar los permisos del sitio y recibe esos grupos con el nivel de
//   la matriz; las carpetas "restringida" y "solo-lectura" de la plantilla reciben los suyos.
//   El grupo de propietarios del sitio siempre conserva Control total (para no quedar fuera).
//
// Microsoft Graph no puede cortar la herencia de permisos, por eso se usa la API REST de SharePoint con
// el permiso delegado "AllSites.FullControl" (app de Entra, con consentimiento de administrador).
// Además, quien aplica debe ser propietario del sitio.
//
// Parte pura (se prueba con node --test sharepoint/tests/permisos.test.mjs): groupNames, desiredMembers,
// planFolders, previewChanges. Parte SharePoint: SharePointPermissions. Demo: MockPermissions.
import { ROLES, normalizeRole, parseCodes, sameCode, normEmail } from "./roles.js";
import { accessFor, templatePaths } from "./iso.js";

export const ROLE_GROUP = {
  [ROLES.VISITA]: "Visitas",
  [ROLES.INGENIERO]: "Ingenieros",
  [ROLES.JEFE]: "Jefes",
  [ROLES.ADMIN]: "Administradores",
};
export const CUSTOM_LEVEL = "Colaborar sin eliminar";
// Niveles de la matriz → tipo de rol de SharePoint (RoleTypeKind), así funciona con el sitio en cualquier idioma.
export const LEVEL_KIND = { "Leer": 2, "Colaborar": 3, "Editar": 6, "Control total": 5 };

export function groupNames(projectCode) {
  const c = String(projectCode || "").toUpperCase();
  return Object.fromEntries(Object.entries(ROLE_GROUP).map(([role, g]) => [role, `${c} ${g}`]));
}

// Quién debe estar en cada grupo del proyecto: { "<COD> Jefes": ["a@x.cl", …], … }.
// Los administradores van en el grupo de administradores de todos los proyectos.
export function desiredMembers(projectCode, users) {
  const names = groupNames(projectCode);
  const out = Object.fromEntries(Object.values(names).map((n) => [n, []]));
  for (const u of users || []) {
    const role = normalizeRole(u.rol);
    const email = normEmail(u.correo);
    if (!role || !email) continue;
    if (role !== ROLES.ADMIN && !parseCodes(u.proyectos).some((c) => sameCode(c, projectCode))) continue;
    out[names[role]].push(email);
  }
  for (const k of Object.keys(out)) out[k] = [...new Set(out[k])].sort();
  return out;
}

// Carpetas con permisos propios: la raíz del proyecto ("") y las de la plantilla que no son "normal".
// Devuelve [{ path, assignments: { "<COD> Jefes": "Editar", … } }]. Un rol sin acceso no aparece.
export function planFolders(cfg, projectCode) {
  const names = groupNames(projectCode);
  const toAssign = (levels) => Object.fromEntries(Object.entries(levels || {})
    .filter(([role, lvl]) => lvl && names[role]).map(([role, lvl]) => [names[role], lvl]));
  const out = [{ path: "", acceso: "normal", assignments: toAssign(cfg.acceso.normal) }];
  for (const t of templatePaths(cfg)) {
    if (t.acceso === "normal") continue;
    // Una subcarpeta con el mismo acceso que su padre hereda de él: no hace falta tocarla.
    const parent = t.path.includes("/") ? templatePaths(cfg).find((p) => p.path === t.path.slice(0, t.path.lastIndexOf("/"))) : null;
    if (parent && parent.acceso === t.acceso) continue;
    out.push({ path: t.path, acceso: t.acceso, assignments: toAssign(accessFor(cfg, t.path)) });
  }
  return out;
}

// Compara el acceso actual de una carpeta con el planificado.
// current = [{ email, name, via }] personas con acceso hoy (grupos ya expandidos).
// planned = Set de correos que tendrán acceso. keep = correos que nunca se quitan (propietarios del sitio).
export function previewChanges(current, planned, keep = new Set()) {
  const now = new Map();
  for (const p of current || []) {
    const e = normEmail(p.email);
    if (!e) continue;
    if (!now.has(e)) now.set(e, { ...p, email: e, via: [p.via].filter(Boolean) });
    else if (p.via) now.get(e).via.push(p.via);
  }
  const lose = [...now.values()].filter((p) => !planned.has(p.email) && !keep.has(p.email));
  const gain = [...planned].filter((e) => !now.has(e)).map((email) => ({ email }));
  return { lose, gain };
}

// ---------------------------------------------------------------------------
// Cliente REST de SharePoint (con el token del usuario, permiso delegado AllSites.FullControl).
const BASE_PERMS_DELETE = 0x8 | 0x80; // DeleteListItems | DeleteVersions (bits bajos de BasePermissions)

export class PermissionError extends Error {}

export class SharePointPermissions {
  // auth.getToken(scopes); siteUrl = "https://<host>/sites/<sitio>"
  constructor(auth, siteUrl) {
    this.auth = auth;
    this.siteUrl = siteUrl.replace(/\/+$/, "");
    this.host = new URL(this.siteUrl).origin;
    this._groups = new Map();
  }

  async _fetch(path, { method = "GET", body, merge = false } = {}) {
    let token;
    try { token = await this.auth.getToken([`${this.host}/AllSites.FullControl`]); }
    catch (e) {
      throw new PermissionError(`No se pudo obtener permiso para SharePoint (${e.message}). Revisa que la app tenga el permiso delegado SharePoint › AllSites.FullControl con consentimiento de administrador.`);
    }
    let res;
    try {
      res = await fetch(this.siteUrl + "/_api/" + path.replace(/^\/+/, ""), {
        method,
        // Sin caché del navegador: tras proteger hay que leer el estado nuevo, no la respuesta anterior.
        cache: "no-store",
        headers: { Authorization: `Bearer ${token}`, Accept: "application/json;odata=nometadata",
          ...(body ? { "Content-Type": "application/json;odata=nometadata" } : {}),
          ...(merge ? { "X-HTTP-Method": "MERGE", "IF-MATCH": "*" } : {}) },
        body: body ? JSON.stringify(body) : undefined,
      });
    } catch (e) {
      throw new PermissionError(`SharePoint no respondió (${e.message}).`);
    }
    if (res.status === 204) return null;
    const data = res.headers.get("content-type")?.includes("json") ? await res.json() : null;
    if (!res.ok) {
      const msg = data?.["odata.error"]?.message?.value || data?.error?.message?.value || data?.error_description || `HTTP ${res.status}`;
      const err = new PermissionError(res.status === 401 || res.status === 403
        ? `SharePoint rechazó la operación (${msg}). Hace falta ser propietario del sitio y que la app tenga AllSites.FullControl.`
        : msg);
      err.status = res.status;
      throw err;
    }
    return data;
  }

  // ---- niveles de permiso ----
  async roleDefinitions() {
    if (!this._defs) {
      const r = await this._fetch("web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions");
      this._defs = r.value || [];
    }
    return this._defs;
  }

  // Id del nivel de permiso; crea "Colaborar sin eliminar" si no existe.
  async levelId(level) {
    const defs = await this.roleDefinitions();
    if (level === CUSTOM_LEVEL) {
      const found = defs.find((d) => d.Name.toLowerCase() === CUSTOM_LEVEL.toLowerCase());
      if (found) return found.Id;
      const contrib = defs.find((d) => d.RoleTypeKind === 3);
      if (!contrib) throw new PermissionError("El sitio no tiene el nivel Colaborar para copiarlo.");
      const low = Number(contrib.BasePermissions.Low) & ~BASE_PERMS_DELETE;
      const created = await this._fetch("web/roledefinitions", { method: "POST", body: {
        Name: CUSTOM_LEVEL, Description: "Como Colaborar, pero sin eliminar elementos ni versiones (plataforma documental).",
        BasePermissions: { High: String(contrib.BasePermissions.High), Low: String(low >>> 0) },
      } });
      this._defs = null;
      return created.Id;
    }
    const kind = LEVEL_KIND[level];
    const def = defs.find((d) => d.RoleTypeKind === kind) || (kind === 6 && defs.find((d) => d.RoleTypeKind === 3));
    if (!def) throw new PermissionError(`El sitio no tiene el nivel de permiso "${level}".`);
    return def.Id;
  }

  // ---- grupos ----
  async ownerGroup() {
    if (!this._owner) this._owner = await this._fetch("web/AssociatedOwnerGroup?$select=Id,Title");
    return this._owner;
  }

  async findGroup(name) {
    try { return await this._fetch(`web/sitegroups/getbyname('${encodeURIComponent(name.replace(/'/g, "''"))}')?$select=Id,Title`); }
    catch (e) { if (e.status === 404 || /no se encuentra|cannot be found|not found/i.test(e.message)) return null; throw e; }
  }

  async ensureGroup(name) {
    if (this._groups.has(name)) return this._groups.get(name);
    let g = await this.findGroup(name);
    if (!g) g = await this._fetch("web/sitegroups", { method: "POST", body: { Title: name, Description: "Creado por la plataforma documental (roles ISO 9001). Se sincroniza desde Usuarios." } });
    this._groups.set(name, g);
    return g;
  }

  async groupMembers(groupId) {
    const r = await this._fetch(`web/sitegroups(${groupId})/users?$select=Id,Email,Title,LoginName`);
    return (r.value || []).map((u) => ({ id: u.Id, email: normEmail(u.Email || u.LoginName.split("|").pop()), name: u.Title }));
  }

  async ensureUser(email) {
    const u = await this._fetch("web/ensureuser", { method: "POST", body: { logonName: `i:0#.f|membership|${email}` } });
    return u;
  }

  // Deja el grupo con exactamente esos correos. Devuelve { added, removed }.
  async syncGroup(name, emails) {
    const g = await this.ensureGroup(name);
    const now = await this.groupMembers(g.Id);
    const want = new Set(emails.map(normEmail));
    const added = [], removed = [];
    for (const e of want) {
      if (now.some((m) => m.email === e)) continue;
      const u = await this.ensureUser(e);
      await this._fetch(`web/sitegroups(${g.Id})/users`, { method: "POST", body: { LoginName: u.LoginName } });
      added.push(e);
    }
    for (const m of now) {
      if (want.has(m.email)) continue;
      await this._fetch(`web/sitegroups(${g.Id})/users/removebyid(${m.id})`, { method: "POST" });
      removed.push(m.email);
    }
    return { added, removed };
  }

  // Borra las versiones anteriores de un archivo; la actual queda.
  borrarVersiones(uniqueId) { return this._fetch(`web/GetFileById('${uniqueId}')/versions/deleteall`, { method: "POST" }); }

  // ---- carpetas ----
  _item(serverRelUrl) {
    return `web/GetFolderByServerRelativePath(decodedurl='${encodeURIComponent(serverRelUrl.replace(/'/g, "''"))}')/ListItemAllFields`;
  }

  // Acceso actual: { unique, assignments: [{ principalId, title, isGroup, levels: [..], users: [{email,name}] }] }.
  async folderAccess(serverRelUrl) {
    const it = await this._fetch(`${this._item(serverRelUrl)}?$select=HasUniqueRoleAssignments,Id`);
    const r = await this._fetch(`${this._item(serverRelUrl)}/roleassignments?$expand=Member,RoleDefinitionBindings`);
    const out = [];
    for (const a of r.value || []) {
      const m = a.Member || {};
      const isGroup = m.PrincipalType === 8;
      let users = [];
      if (isGroup) {
        try { users = (await this.groupMembers(m.Id)).filter((u) => u.email); } catch { users = []; }
      } else if (m.PrincipalType === 1) users = [{ email: normEmail(m.Email || (m.LoginName || "").split("|").pop()), name: m.Title }];
      out.push({ principalId: a.PrincipalId, title: m.Title, isGroup, principalType: m.PrincipalType,
        levels: (a.RoleDefinitionBindings || []).map((d) => d.Name), users });
    }
    return { unique: !!it.HasUniqueRoleAssignments, assignments: out };
  }

  // Deja la carpeta con permisos propios y exactamente estas asignaciones (+ propietarios del sitio con Control total).
  // assignments = { "<grupo>": "<nivel>" }. Devuelve el detalle de lo hecho.
  async applyFolder(serverRelUrl, assignments) {
    return this._applyOn(this._item(serverRelUrl), assignments);
  }

  // Lo mismo para una lista completa del sitio (se busca por su título).
  // itemLevel = true: cada usuario sólo ve y edita lo que creó (los que tienen "Editar" o más ven todo).
  async applyList(title, assignments, { itemLevel = false } = {}) {
    const base = `web/lists/getbytitle('${encodeURIComponent(title.replace(/'/g, "''"))}')`;
    const done = await this._applyOn(base, assignments);
    if (itemLevel) {
      await this._fetch(base, { method: "POST", body: { ReadSecurity: 2, WriteSecurity: 2 }, merge: true });
    }
    return done;
  }

  // ¿La lista existe y tiene permisos propios? null = no existe.
  async listaUnica(title) {
    try {
      const r = await this._fetch(`web/lists/getbytitle('${encodeURIComponent(title.replace(/'/g, "''"))}')?$select=HasUniqueRoleAssignments`);
      return !!r.HasUniqueRoleAssignments;
    } catch (e) { if (e.status === 404 || /no existe|does not exist|not found|no se encuentra/i.test(e.message)) return null; throw e; }
  }

  // Lo mismo para una carpeta (ruta relativa al servidor). null = no existe.
  async carpetaUnica(serverRelUrl) {
    try {
      // Una carpeta que no existe puede responder 200 sin elemento (sin Id): eso también es "no existe".
      const r = await this._fetch(`${this._item(serverRelUrl)}?$select=HasUniqueRoleAssignments,Id`);
      if (!r || r.Id == null) return null;
      return !!r.HasUniqueRoleAssignments;
    } catch (e) { if (e.status === 404 || /no existe|does not exist|not found|no se encuentra/i.test(e.message)) return null; throw e; }
  }

  // Personas que son miembros o visitantes del sitio completo (ven todo lo que no tiene permisos propios).
  async miembrosDelSitio() {
    const out = [];
    for (const g of ["AssociatedMemberGroup", "AssociatedVisitorGroup"]) {
      try {
        const grp = await this._fetch(`web/${g}?$select=Id,Title`);
        if (grp?.Id) out.push(...(await this.groupMembers(grp.Id)).filter((u) => u.email).map((u) => ({ ...u, grupo: grp.Title })));
      } catch (e) { if (e.status !== 404) throw e; }
    }
    return out;
  }

  async _applyOn(base, assignments) {
    const owner = await this.ownerGroup();
    const it = await this._fetch(`${base}?$select=HasUniqueRoleAssignments`);
    if (!it.HasUniqueRoleAssignments) {
      await this._fetch(`${base}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)`, { method: "POST" });
    }
    const want = new Map([[owner.Id, await this.levelId("Control total")]]);
    for (const [group, level] of Object.entries(assignments)) {
      const g = await this.ensureGroup(group);
      want.set(g.Id, await this.levelId(level));
    }
    const cur = await this._fetch(`${base}/roleassignments?$expand=RoleDefinitionBindings`);
    const done = { removed: [], set: [] };
    for (const a of cur.value || []) {
      const ids = (a.RoleDefinitionBindings || []).map((d) => d.Id);
      const target = want.get(a.PrincipalId);
      if (target && ids.length === 1 && ids[0] === target) { want.delete(a.PrincipalId); continue; }
      await this._fetch(`${base}/roleassignments/getbyprincipalid(${a.PrincipalId})`, { method: "DELETE" });
      if (!target) done.removed.push(a.PrincipalId);
    }
    for (const [pid, rid] of want) {
      await this._fetch(`${base}/roleassignments/addroleassignment(principalid=${pid},roledefid=${rid})`, { method: "POST" });
      done.set.push(pid);
    }
    return done;
  }
}

// ---------------------------------------------------------------------------
// Demo: lo mismo en memoria, para ver la vista previa sin tenant.
export class MockPermissions {
  constructor(siteMembers = []) {
    this.groups = new Map([["Propietarios de Documentación", ["admin@absolute.example"]], ["Miembros de Documentación", siteMembers]]);
    this.folders = new Map();
  }
  async ownerGroup() { return { Id: "Propietarios de Documentación", Title: "Propietarios de Documentación" }; }
  async folderAccess(url) {
    const f = this.folders.get(url);
    const src = f ? Object.keys(f) : ["Propietarios de Documentación", "Miembros de Documentación"];
    return { unique: !!f, assignments: src.map((t, i) => ({ principalId: i + 1, title: t, isGroup: true,
      levels: [f ? f[t] : i ? "Editar" : "Control total"], users: (this.groups.get(t) || []).map((email) => ({ email })) })) };
  }
  async findGroup(name) { return this.groups.has(name) ? { Id: name, Title: name } : null; }
  async groupMembers(name) { return (this.groups.get(name) || []).map((email) => ({ email })); }
  async syncGroup(name, emails) {
    const before = this.groups.get(name) || [];
    this.groups.set(name, [...emails]);
    return { added: emails.filter((e) => !before.includes(e)), removed: before.filter((e) => !emails.includes(e)) };
  }
  async applyFolder(url, assignments) {
    this.folders.set(url, { "Propietarios de Documentación": "Control total", ...assignments });
    return { removed: [], set: Object.keys(assignments) };
  }
  async applyList(title, assignments, opts = {}) {
    this.folders.set("lista:" + title, { "Propietarios de Documentación": "Control total", ...assignments, ...(opts.itemLevel ? { _soloPropios: true } : {}) });
    return { removed: [], set: Object.keys(assignments) };
  }
}
