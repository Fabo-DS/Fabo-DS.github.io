// Acceso en SharePoint por aplicación y por proyecto (pedido de Fabian, 2026-12-03).
//
// Idea: nadie necesita ser miembro de un sitio completo. Cada persona recibe en SharePoint sólo lo que tiene
// asignado en Gestión de usuarios (/usuarios/):
//   - Proyectos: los grupos "<COD> Visitas/Ingenieros/Jefes/Administradores" de la carpeta de cada proyecto
//     (/sharepoint/permisos.js; los permisos de las carpetas se aplican en Gestión documental › ✓ ISO).
//   - Aplicaciones: cada aplicación tiene sus listas y carpetas con permisos propios (sin herencia del sitio)
//     y un grupo de SharePoint con las personas que tienen acceso a ella:
//       Gestión documental  listas del visor y del historial en el sitio de los documentos → todos los registrados
//       Cartera de clientes lista Clientes (sitio Cotizaciones) → jefes de proyecto (Colaborar); el equipo de
//                           Cotizaciones agrega y edita clientes y contactos, sin eliminar ("Colaborar sin eliminar")
//       Cartera de          Proveedores y ComprasProveedores (sitio de administración) → jefes de proyecto (Colaborar)
//       proveedores
//       Cotizaciones        listas y carpeta Ofertas del sitio Cotizaciones → equipo de Cotizaciones
//       Centros de costo    CentrosCosto, GastosCC y la carpeta "Centros de costo" → todos los registrados
//       Finanzas            FacturasCC, PagosCC, ConfigFinanzas y las carpetas de facturas y pagos de cada centro
//                           → SÓLO quienes estén en el acceso de Finanzas (Ignacio, 2026-12-11: ni los demás
//                             administradores); el grupo de administradores no recibe permiso (soloMiembros)
//     SharePoint da a esas personas "acceso limitado" al sitio, que sólo sirve para llegar a lo suyo.
//   Los administradores de la plataforma tienen Editar en todo; los propietarios de cada sitio, Control total.
//
// Al guardar o quitar un usuario, los grupos de las aplicaciones ya protegidas y de los proyectos afectados se
// ponen al día solos. Para una aplicación nueva, agrégala en definirApps().
//
// Parte pura (node --test sharepoint/tests/permisos-apps.test.mjs): definirApps, miembrosApp, planApp,
// proyectosAfectados. Parte SharePoint: AccesoSharePoint. Demo: MockAccesoSharePoint.
import { SharePointPermissions, CUSTOM_LEVEL, desiredMembers, groupNames } from "./permisos.js";
import { ROLES, normEmail, normalizeRole, parseCodes, sameCode, adminSiteConfig, sharedRolesConfig } from "./roles.js";
import { miembrosGrupos } from "./sitio-admin.js";
import { CONFIG } from "./config.js";

const win = () => (typeof window !== "undefined" ? window : {});
// Roles que pueden cotizar (mismo criterio que /cotizaciones/datos.js › ROLES_COTIZAN).
export const ROLES_COTIZAN = [ROLES.INGENIERO, ROLES.JEFE];

// Aplicaciones con datos en SharePoint. Las rutas y nombres salen de /config/*.js.
export function definirApps({
  admin = adminSiteConfig(),
  cot = win().ABSOLUTE_COTIZACIONES || {},
  cli = win().ABSOLUTE_CLIENTES || {},
  prov = win().ABSOLUTE_PROVEEDORES || {},
  fin = win().ABSOLUTE_FINANZAS || {},
  doc = CONFIG,
} = {}) {
  const host = admin.hostname || "abscontrolcl.sharepoint.com";
  const g = admin.grupos || { usuarios: "Plataforma Usuarios", administradores: "Plataforma Administradores" };
  const cl = cot.listas || {}, fl = fin.listas || {};
  const carpetaCentros = cot.centrosCosto?.carpetaSitio || "Centros de costo";
  const sitioCot = cot.sitio || "/sites/Cotizaciones", hostCot = cot.hostname || host;
  const sitioCli = cli.sitio || sitioCot, hostCli = cli.hostname || hostCot;
  const grupoCot = "Cotizaciones Usuarios";
  return [
    {
      id: "documental", nombre: "Gestión documental", miembros: "todos",
      texto: "Comentarios del visor PDF e historial documental. Los documentos de cada proyecto se protegen por proyecto (más abajo).",
      host, sitio: doc.sitePath || "/sites/Tovaku",
      grupos: { usuarios: g.usuarios, administradores: g.administradores },
      listas: [
        { nombre: doc.comments?.listName || "ComentariosPDF", nivel: "Colaborar" },
        { nombre: doc.historyListName || "HistorialDocumental", nivel: "Colaborar" },
      ],
      carpetas: [],
    },
    {
      // Cartera de clientes (pedido de Fabian, 2026-12-06): la modifican los jefes de proyecto. El equipo de Cotizaciones
      // (grupo de esa app, si está en el mismo sitio) también agrega y edita clientes y contactos, sin eliminar
      // (pedido de Fabian, 2026-12-11).
      id: "clientes", nombre: "Cartera de clientes", miembros: "jefes",
      texto: "Clientes con sus datos y contactos, compartidos por Cotizaciones, Centros de costo y los proyectos. Jefes de proyecto la modifican; el equipo de Cotizaciones agrega y edita, sin eliminar.",
      host: hostCli, sitio: sitioCli,
      grupos: { usuarios: "Clientes Usuarios", administradores: g.administradores },
      listas: [
        { nombre: cli.lista || cl.clientes || "Clientes", nivel: "Colaborar",
          otros: hostCli === hostCot && sitioCli === sitioCot ? { [grupoCot]: CUSTOM_LEVEL } : {} },
      ],
      carpetas: [],
    },
    {
      // Cartera de proveedores (pedido de Fabian, 2026-12-06): jefes de proyecto. Las compras llevan precios, por eso las
      // dos listas van en el sitio de administración (regla de CLAUDE.md), separadas: Proveedores no tiene montos.
      id: "proveedores", nombre: "Cartera de proveedores", miembros: "jefes",
      texto: "Proveedores con sus contactos (sin montos) y las compras con sus precios. Jefes de proyecto las modifican.",
      host, sitio: admin.sitio,
      grupos: { usuarios: "Proveedores Usuarios", administradores: g.administradores },
      listas: [
        { nombre: prov.listas?.proveedores || "Proveedores", nivel: "Colaborar" },
        { nombre: prov.listas?.compras || "ComprasProveedores", nivel: "Colaborar" },
      ],
      carpetas: [],
    },
    {
      id: "cotizaciones", nombre: "Cotizaciones", miembros: "cotizaciones",
      texto: "Plantillas, cotizaciones y los Word de las ofertas. Los clientes están en la Cartera de clientes.",
      host: hostCot, sitio: sitioCot,
      grupos: { usuarios: grupoCot, administradores: g.administradores },
      listas: [
        { nombre: cl.plantillas || "PlantillasCotizacion", nivel: "Colaborar" },
        { nombre: cl.cotizaciones || "Cotizaciones", nivel: "Colaborar" },
        { nombre: cl.equipo || "CotizacionesEquipo", nivel: "Leer" },
      ],
      carpetas: [{ ruta: cot.carpetaDocumentos || "Ofertas", nivel: "Colaborar" }],
    },
    {
      // Sólo jefes de proyecto (+ administradores), pedido de Fabian 2026-12-03: grupo propio, no "Plataforma Usuarios".
      id: "centros", nombre: "Centros de costo", miembros: "jefes",
      texto: "Proyectos ganados, gastos y sus respaldos. Sólo jefes de proyecto y administradores.",
      host, sitio: admin.sitio,
      grupos: { usuarios: "Centros Usuarios", administradores: g.administradores },
      listas: [
        { nombre: cl.centros || "CentrosCosto", nivel: "Colaborar" },
        { nombre: cl.gastos || "GastosCC", nivel: "Colaborar" },
      ],
      carpetas: [{ ruta: carpetaCentros, nivel: "Colaborar" }],
    },
    {
      id: "finanzas", nombre: "Finanzas", miembros: "finanzas", soloMiembros: true,
      texto: "Facturas, pagos y avisos. Sólo las personas del acceso de Finanzas (ni los demás administradores). Las carpetas de facturas y pagos de cada centro de costo quedan sólo para ellas.",
      host, sitio: admin.sitio,
      grupos: { usuarios: "Finanzas Usuarios", administradores: g.administradores },
      listas: [
        { nombre: fl.facturas || "FacturasCC", nivel: "Colaborar" },
        { nombre: fl.pagos || "PagosCC", nivel: "Colaborar" },
        { nombre: fl.config || "ConfigFinanzas", nivel: CUSTOM_LEVEL },
      ],
      carpetas: [],
      // Dentro de cada centro de costo: "<carpetaCentros>/<CC>/<sub>".
      subcarpetasCentros: { base: carpetaCentros, nombres: [fin.carpetaFacturas || "Facturas emitidas", fin.carpetaPagos || "Pagos"], nivel: "Colaborar" },
    },
  ];
}

// Quién va en los grupos de la aplicación: { usuarios: [correos], administradores: [correos] }.
//   users        filas de UsuariosPlataforma ({ correo, rol, proyectos })
//   equipoCot    filas de CotizacionesEquipo ({ correo })
//   accesoFin    correos del acceso de Finanzas (ConfigFinanzas)
export function miembrosApp(app, { users = [], equipoCot = [], accesoFin = [], adminsCfg = sharedRolesConfig().administradores } = {}) {
  const base = miembrosGrupos(users, adminsCfg);
  const admins = new Set(base.administradores);
  let usuarios;
  if (app.miembros === "cotizaciones") {
    const equipo = new Set(equipoCot.map((e) => normEmail(e.correo)).filter(Boolean));
    usuarios = users.filter((u) => ROLES_COTIZAN.includes(normalizeRole(u.rol)) && equipo.has(normEmail(u.correo))).map((u) => normEmail(u.correo));
  } else if (app.miembros === "jefes") {
    usuarios = users.filter((u) => normalizeRole(u.rol) === ROLES.JEFE).map((u) => normEmail(u.correo)).filter(Boolean);
  } else if (app.miembros === "finanzas") {
    usuarios = (accesoFin || []).map(normEmail).filter(Boolean);
  } else usuarios = base.usuarios;
  // Los administradores tienen su propio grupo (Editar); en "todos" ya vienen incluidos y no molesta.
  // En una app soloMiembros (Finanzas) el grupo de administradores no tiene permiso: los administradores que estén en
  // el acceso van en el grupo de usuarios.
  usuarios = [...new Set(usuarios)].filter((e) => app.miembros === "todos" || app.soloMiembros || !admins.has(e)).sort();
  return { usuarios, administradores: [...admins].sort() };
}

// Qué recibe cada lista o carpeta: [{ tipo: "lista"|"carpeta", nombre, asignaciones: { grupo: nivel } }].
export function planApp(app) {
  const a = (nivel) => ({ [app.grupos.usuarios]: nivel, ...(app.soloMiembros ? {} : { [app.grupos.administradores]: "Editar" }) });
  return [
    // "otros": grupos de otra aplicación del mismo sitio que también necesitan la lista (p. ej. Cotizaciones lee Clientes).
    ...app.listas.map((l) => ({ tipo: "lista", nombre: l.nombre, asignaciones: { ...(l.otros || {}), ...a(l.nivel) } })),
    ...app.carpetas.map((c) => ({ tipo: "carpeta", nombre: c.ruta, asignaciones: a(c.nivel) })),
  ];
}

// Proyectos cuyos grupos cambian al pasar de "antes" a "despues" (filas de usuario; null = no existía).
// Si alguno de los dos es administrador, cambian todos (los administradores van en todos los proyectos).
export function proyectosAfectados(antes, despues, todos = []) {
  const rol = (u) => (u ? normalizeRole(u.rol) : null);
  if (rol(antes) === ROLES.ADMIN || rol(despues) === ROLES.ADMIN) return todos.map((p) => p.codigo);
  const cods = [...parseCodes(antes?.proyectos), ...parseCodes(despues?.proyectos)];
  const mismo = antes && despues && rol(antes) === rol(despues) && normEmail(antes.correo) === normEmail(despues.correo);
  const sets = [parseCodes(antes?.proyectos), parseCodes(despues?.proyectos)];
  const cambian = mismo ? cods.filter((c) => !(sets[0].some((x) => sameCode(x, c)) && sets[1].some((x) => sameCode(x, c)))) : cods;
  return todos.map((p) => p.codigo).filter((c) => cambian.some((x) => sameCode(x, c)));
}

// ---------------------------------------------------------------------------
export class AccesoSharePoint {
  // graph(url, opts) → JSON de Microsoft Graph; auth.getToken(scopes) para la API REST de SharePoint.
  constructor(graph, auth, apps = definirApps()) {
    this.graph = graph; this.auth = auth; this.apps = apps;
    this._clients = new Map(); this._drives = new Map(); this._sitios = new Map();
  }

  cliente(url) {
    if (!this._clients.has(url)) this._clients.set(url, new SharePointPermissions(this.auth, url));
    return this._clients.get(url);
  }
  urlApp(app) { return `https://${app.host}${app.sitio}`; }

  // Ruta de la biblioteca por defecto del sitio, relativa al servidor ("/sites/X/Shared Documents").
  async _biblioteca(app) {
    const k = app.host + app.sitio;
    if (!this._drives.has(k)) {
      this._drives.set(k, this.graph(`/sites/${app.host}:${app.sitio}:/drive?$select=webUrl`)
        .then((d) => decodeURIComponent(new URL(d.webUrl).pathname).replace(/\/+$/, "")));
    }
    return this._drives.get(k);
  }

  // Carpetas "<base>/<CC>/<sub>" que existen hoy (para Finanzas).
  async _subcarpetasCentros(app) {
    const s = app.subcarpetasCentros;
    if (!s) return [];
    const enc = (p) => p.split("/").map(encodeURIComponent).join("/");
    // Graph no acepta dos rutas con ":" seguidas (/sites/host:/sitio:/drive/root:/carpeta:), por eso primero el id del sitio.
    const { id: sitioId } = await this.graph(`/sites/${app.host}:${app.sitio}?$select=id`);
    let centros;
    try { centros = await this.graph(`/sites/${sitioId}/drive/root:/${enc(s.base)}:/children?$select=name,folder&$top=999`); }
    catch (e) { if (e.status === 404) return []; throw e; }
    const out = [];
    for (const cc of (centros.value || []).filter((x) => x.folder)) {
      let hijos;
      try { hijos = await this.graph(`/sites/${sitioId}/drive/root:/${enc(`${s.base}/${cc.name}`)}:/children?$select=name,folder&$top=999`); }
      catch (e) { if (e.status === 404) continue; throw e; }
      for (const h of (hijos.value || []).filter((x) => x.folder && s.nombres.some((n) => n.toLowerCase() === x.name.toLowerCase()))) {
        out.push({ tipo: "carpeta", nombre: `${s.base}/${cc.name}/${h.name}`,
          asignaciones: { [app.grupos.usuarios]: s.nivel, ...(app.soloMiembros ? {} : { [app.grupos.administradores]: "Editar" }) } });
      }
    }
    return out;
  }

  async _objetivos(app) {
    return [...planApp(app), ...(await this._subcarpetasCentros(app))];
  }

  // { app, existen, protegidas, faltan: [nombres], sinProteger: [nombres], error }
  async estado(app) {
    const r = { id: app.id, existen: 0, protegidas: 0, faltan: [], sinProteger: [], error: "", protegidasNombres: [] };
    try {
      const c = this.cliente(this.urlApp(app));
      for (const o of await this._objetivos(app)) {
        const unica = o.tipo === "lista" ? await c.listaUnica(o.nombre) : await c.carpetaUnica(`${await this._biblioteca(app)}/${o.nombre}`);
        if (unica === null) { r.faltan.push(o.nombre); continue; }
        r.existen++;
        if (unica) { r.protegidas++; r.protegidasNombres.push(o.nombre); } else r.sinProteger.push(o.nombre);
      }
      // Una lista con permisos propios no basta: si el grupo de la aplicación aún no existe, nadie de la aplicación entra
      // (p. ej. la lista Clientes venía protegida por Cotizaciones antes de tener su propia aplicación).
      if (r.protegidas && !(await c.findGroup(app.grupos.usuarios))) { r.sinProteger.push(...r.protegidasNombres); r.protegidas = 0; r.sinGrupo = true; }
    } catch (e) { r.error = e.message; }
    delete r.protegidasNombres;
    return r;
  }

  // Grupos al día + permisos propios en cada lista y carpeta que exista. Devuelve { grupos, aplicadas, faltan }.
  async proteger(app, datos) {
    const c = this.cliente(this.urlApp(app)), m = miembrosApp(app, datos);
    const grupos = {
      [app.grupos.usuarios]: await c.syncGroup(app.grupos.usuarios, m.usuarios),
      [app.grupos.administradores]: await c.syncGroup(app.grupos.administradores, m.administradores),
    };
    const aplicadas = [], faltan = [];
    for (const o of await this._objetivos(app)) {
      if (o.tipo === "lista") {
        if ((await c.listaUnica(o.nombre)) === null) { faltan.push(o.nombre); continue; }
        await c.applyList(o.nombre, o.asignaciones);
      } else {
        const url = `${await this._biblioteca(app)}/${o.nombre}`;
        if ((await c.carpetaUnica(url)) === null) { faltan.push(o.nombre); continue; }
        try { await c.applyFolder(url, o.asignaciones); }
        catch (e) { if (e.status === 404 || /no se encuentra|not found|does not exist|no existe/i.test(e.message)) { faltan.push(o.nombre); continue; } throw e; }
      }
      aplicadas.push(o.nombre);
    }
    return { grupos, aplicadas, faltan };
  }

  // Pone al día los grupos de las aplicaciones que ya se protegieron. Nunca lanza.
  // Devuelve [{ id, cambios }] de las que cambiaron.
  async sincronizar(datos, ids = null) {
    const out = [];
    for (const app of this.apps.filter((a) => !ids || ids.includes(a.id))) {
      try {
        const c = this.cliente(this.urlApp(app));
        if (!(await c.findGroup(app.grupos.usuarios))) continue; // aún no protegida
        const m = miembrosApp(app, datos);
        let cambios = 0;
        for (const [g, lista] of [[app.grupos.usuarios, m.usuarios], [app.grupos.administradores, m.administradores]]) {
          const r = await c.syncGroup(g, lista);
          cambios += r.added.length + r.removed.length;
        }
        if (cambios) out.push({ id: app.id, cambios });
      } catch (e) {
        // Antes sólo quedaba en la consola: la persona quedaba sin acceso y nadie se enteraba.
        console.warn(`No se pudieron actualizar los grupos de ${app.nombre}`, e);
        out.push({ id: app.id, cambios: 0, error: e.message || String(e) });
      }
    }
    return out;
  }

  // Personas que siguen siendo miembros o visitantes del sitio completo de cada aplicación.
  // { "<url del sitio>": { sitio, apps: [nombres], personas: [{ email, name, grupo }] } }
  async miembrosDeSitios(extraSitios = []) {
    const sitios = new Map();
    for (const a of this.apps) {
      const url = this.urlApp(a);
      if (!sitios.has(url)) sitios.set(url, { sitio: a.sitio, url, apps: [] });
      sitios.get(url).apps.push(a.nombre);
    }
    for (const s of extraSitios) if (!sitios.has(s.url)) sitios.set(s.url, { ...s, apps: s.apps || [] });
    for (const s of sitios.values()) {
      try { s.personas = await this.cliente(s.url).miembrosDelSitio(); }
      catch (e) { s.personas = []; s.error = e.message; }
    }
    return [...sitios.values()];
  }

  // ---- proyectos ----
  async urlProyecto(p) {
    const k = p.siteId || p.sitio || "";
    if (!this._sitios.has(k)) {
      this._sitios.set(k, p.siteId
        ? this.graph(`/sites/${p.siteId}?$select=webUrl`).then((s) => s.webUrl.replace(/\/+$/, ""))
        : Promise.resolve(`https://${CONFIG.siteHostname}${p.sitio || CONFIG.sitePath}`));
    }
    return this._sitios.get(k);
  }

  // ¿Ya se aplicaron los permisos del proyecto (existen sus grupos)? true/false, o null si no se pudo ver.
  async proyectoProtegido(p) {
    try { return !!(await this.cliente(await this.urlProyecto(p)).findGroup(groupNames(p.codigo)[ROLES.JEFE])); }
    catch (e) { console.warn(e); return null; }
  }

  // Pone al día los grupos de los proyectos indicados que ya tengan permisos aplicados. Nunca lanza.
  async sincronizarProyectos(proyectos, users) {
    const out = [];
    for (const p of proyectos) {
      try {
        const c = this.cliente(await this.urlProyecto(p));
        if (!(await c.findGroup(groupNames(p.codigo)[ROLES.JEFE]))) continue;
        let cambios = 0;
        for (const [g, lista] of Object.entries(desiredMembers(p.codigo, users))) {
          const r = await c.syncGroup(g, lista);
          cambios += r.added.length + r.removed.length;
        }
        if (cambios) out.push({ codigo: p.codigo, cambios });
      } catch (e) { console.warn(`No se pudieron actualizar los grupos de ${p.codigo}`, e); }
    }
    return out;
  }
}

// Demo: todo en memoria.
export class MockAccesoSharePoint {
  constructor(apps = definirApps()) {
    this.apps = apps; this.protegidas = new Set(["documental"]); this.proyectos = new Set(["PRY01"]);
  }
  urlApp(app) { return `https://${app.host}${app.sitio}`; }
  async estado(app) {
    const objs = planApp(app), p = this.protegidas.has(app.id);
    const faltan = app.id === "finanzas" ? [app.listas[2].nombre] : [];
    const existen = objs.filter((o) => !faltan.includes(o.nombre));
    return { id: app.id, existen: existen.length, protegidas: p ? existen.length : 0, faltan, sinProteger: p ? [] : existen.map((o) => o.nombre), error: "" };
  }
  async proteger(app, datos) {
    this.protegidas.add(app.id);
    const m = miembrosApp(app, datos);
    return { grupos: { [app.grupos.usuarios]: { added: m.usuarios, removed: [] } }, aplicadas: planApp(app).map((o) => o.nombre), faltan: [] };
  }
  async sincronizar() { return []; }
  async miembrosDeSitios() {
    return [{ sitio: "/sites/Tovaku", url: "https://demo/sites/Tovaku", apps: ["Gestión documental"],
      personas: [{ email: "externo@otra.example", name: "Contratista externo", grupo: "Miembros de Tovaku" }] }];
  }
  async proyectoProtegido(p) { return this.proyectos.has(p.codigo); }
  async sincronizarProyectos() { return []; }
}
