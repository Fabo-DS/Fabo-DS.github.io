// Registro compartido de proyectos de la plataforma documental.
//
// Cada proyecto es una carpeta de SharePoint (en cualquier sitio y biblioteca del tenant).
// Los proyectos se guardan en una lista de SharePoint ("Proyectos") para poder agregarlos,
// editarlos y quitarlos desde la propia plataforma. Además se leen los de /config/proyectos.js
// (window.ABSOLUTE_PROYECTOS), que quedan como respaldo de sólo lectura.
//
// Este módulo no depende del explorador: recibe una función graph(url, opts) que llama a
// Microsoft Graph y devuelve el JSON (o lanza un error con .status). El control documental
// puede importarlo igual:  import { ProjectRegistry } from "/sharepoint/proyectos.js";
//
// Columnas de la lista (nombres internos):
//   Title       Nombre del proyecto
//   Codigo      Código corto (único)
//   CarpetaUrl  URL de la carpeta tal como se copia desde SharePoint
//   Cliente     Nombre del cliente (Tovaku, Oxiquim…)
//   Iniciales   2 letras del cliente que inician el código de documentos (TO, OX…)
//   Plantilla   código de la plantilla de carpetas ISO (/config/iso.js › plantillas). Vacío = plantillaSinAsignar
//   Opcionales  carpetas opcionales de la plantilla activadas en este proyecto, por ruta, separadas por ";"
//   SitioId, BibliotecaId, CarpetaId   ids de Graph resueltos al guardar (no se editan a mano)
//   CreadoPor   correo de quien agregó el proyecto (un jefe de proyecto que lo crea queda asignado a él)

// La lista vive en el sitio de administración (/config/sitio-admin.js), no en el de los documentos.
export const REGISTRY_DEFAULTS = {
  hostname: SITIO_ADMIN_DEFAULTS.hostname,
  site: SITIO_ADMIN_DEFAULTS.sitio,
  list: "Proyectos",
};

export const COLS = ["Codigo", "CarpetaUrl", "SitioId", "BibliotecaId", "CarpetaId", "Cliente", "Iniciales", "Plantilla", "Opcionales", "CreadoPor"];

import { SITIO_ADMIN_DEFAULTS, adminSiteConfig } from "./roles.js";

// "u!" + base64url de la URL: formato del endpoint /shares de Graph.
function shareId(url) {
  const b64 = btoa(unescape(encodeURIComponent(url)));
  return "u!" + b64.replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
}

// Convierte la URL que el usuario copia del navegador en la URL directa de la carpeta.
// Acepta: .../Forms/AllItems.aspx?id=/sites/X/Lib/Carpeta  (vista de biblioteca)
//         .../Forms/AllItems.aspx?RootFolder=...            (formato antiguo)
//         https://host/sites/X/Lib/Carpeta                  (URL directa)
//         enlaces de uso compartido (https://host/:f:/s/...)
export function folderUrlFromInput(input) {
  const raw = String(input || "").trim();
  let u;
  try { u = new URL(raw); } catch { throw new Error("Pega una URL completa de SharePoint (empieza con https://)."); }
  if (!/\.sharepoint\.com$/i.test(u.hostname)) throw new Error("La URL no es de SharePoint (*.sharepoint.com).");
  const id = u.searchParams.get("id") || u.searchParams.get("RootFolder");
  if (id && id.startsWith("/")) {
    return `${u.origin}${id.split("/").map(encodeURIComponent).join("/")}`;
  }
  return `${u.origin}${u.pathname}`.replace(/\/Forms\/[^/]+\.aspx$/i, "");
}

// Valida cliente e iniciales de un proyecto. clientes = [{ codigo, nombre }] ya conocidos.
// Devuelve { cliente, iniciales } o lanza un error con el motivo.
export function checkClient(data, clientes = []) {
  const cliente = String(data.cliente || "").trim(), iniciales = String(data.iniciales || "").trim().toUpperCase();
  if (!cliente) throw new Error("Elige el cliente o crea uno nuevo.");
  if (!/^[A-Z]{2}$/.test(iniciales)) throw new Error("Las iniciales del cliente deben ser 2 letras (ej. TO).");
  const norm = (x) => String(x).trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  const other = clientes.find((c) => c.codigo === iniciales && norm(c.nombre) !== norm(cliente));
  if (other) throw new Error(`Las iniciales ${iniciales} ya son del cliente ${other.nombre}.`);
  return { cliente, iniciales };
}

// Clientes conocidos: los de la lista base + los que traen los proyectos. [{ codigo, nombre }] sin repetir.
export function clientList(base = [], projects = []) {
  const out = new Map();
  for (const c of base) if (c?.codigo) out.set(String(c.codigo).toUpperCase(), { codigo: String(c.codigo).toUpperCase(), nombre: c.nombre || c.codigo });
  for (const p of projects) if (p?.iniciales && !out.has(p.iniciales)) out.set(p.iniciales, { codigo: p.iniciales, nombre: p.cliente || p.iniciales });
  return [...out.values()].sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
}

// Nombre visible de un proyecto. Si otro proyecto se llama igual, agrega el código para distinguirlos.
export function nombreProyecto(p, all = []) {
  const n = (x) => String(x?.nombre || x?.codigo || "").trim();
  return all.some((x) => x.codigo !== p.codigo && n(x).toLowerCase() === n(p).toLowerCase()) ? `${n(p)} (${p.codigo})` : n(p);
}

// Empareja códigos que ya no existen con el proyecto que los usó antes.
// historial = [{ codigo, anteriores: [códigos] }]. Sólo si un único proyecto lo tuvo. Devuelve [{ antes, ahora }].
export function emparejarCodigos(huerfanos, historial) {
  const igual = (a, b) => String(a).toLowerCase() === String(b).toLowerCase();
  return huerfanos.flatMap((antes) => {
    const m = historial.filter((h) => h.anteriores.some((c) => igual(c, antes)));
    return m.length === 1 ? [{ antes, ahora: m[0].codigo }] : [];
  });
}

// Normaliza un proyecto de cualquier origen al formato que usan las páginas.
function fromListItem(it) {
  const f = it.fields || {};
  return {
    id: it.id, origen: "lista",
    codigo: f.Codigo || "", nombre: f.Title || f.Codigo || "", url: f.CarpetaUrl || "",
    siteId: f.SitioId || "", driveId: f.BibliotecaId || "", itemId: f.CarpetaId || "",
    cliente: f.Cliente || "", iniciales: String(f.Iniciales || "").toUpperCase(),
    plantilla: String(f.Plantilla || "").toUpperCase(), opcionales: f.Opcionales || "",
    creadoPor: String(f.CreadoPor || "").trim().toLowerCase(),
  };
}
function fromFile(p) {
  return { origen: "archivo", codigo: p.codigo, nombre: p.nombre || p.codigo, carpeta: p.carpeta,
    sitio: p.sitio || "", biblioteca: p.biblioteca || "", cliente: p.cliente || "", iniciales: String(p.iniciales || "").toUpperCase(),
    plantilla: String(p.plantilla || "").toUpperCase(), opcionales: Array.isArray(p.opcionales) ? p.opcionales.join(";") : p.opcionales || "" };
}

export class ProjectRegistry {
  constructor(graph, opts = {}) {
    const shared = (typeof window !== "undefined" && window.ABSOLUTE_PROYECTOS_LISTA) || {};
    const admin = adminSiteConfig();
    this.graph = graph;
    this.hostname = opts.hostname || shared.hostname || admin.hostname || REGISTRY_DEFAULTS.hostname;
    this.sitePath = opts.site ?? shared.sitio ?? admin.sitio ?? REGISTRY_DEFAULTS.site;
    this.listName = opts.list || shared.lista || REGISTRY_DEFAULTS.list;
    this.siteId = null; this.listId = null;
    this.status = "unknown"; // "ok" | "missing" | "error"
    this.error = null;
  }

  get location() { return `${this.hostname}${this.sitePath} › ${this.listName}`; }

  async _site() {
    if (!this.siteId) {
      const ref = this.sitePath ? `${this.hostname}:${this.sitePath}` : this.hostname;
      this.siteId = (await this.graph(`/sites/${ref}?$select=id`)).id;
    }
    return this.siteId;
  }

  async _list() {
    if (this.listId) return this.listId;
    const site = await this._site();
    try {
      this.listId = (await this.graph(`/sites/${site}/lists/${encodeURIComponent(this.listName)}?$select=id`)).id;
      return this.listId;
    } catch (e) {
      if (e.status === 404) { this.status = "missing"; return null; }
      throw e;
    }
  }

  // Proyectos de la lista + los de /config/proyectos.js (si un código se repite, gana la lista).
  async load() {
    let fromList = [];
    try {
      const list = await this._list();
      if (list) {
        const site = await this._site();
        let url = `/sites/${site}/lists/${list}/items?$expand=fields($select=Title,${COLS.join(",")})&$top=500`;
        while (url) {
          const page = await this.graph(url);
          fromList.push(...(page.value || []).map(fromListItem));
          url = page["@odata.nextLink"] || null;
        }
        this.status = "ok"; this.error = null;
      }
    } catch (e) {
      this.status = "error"; this.error = e.message;
    }
    const fileList = (typeof window !== "undefined" && Array.isArray(window.ABSOLUTE_PROYECTOS)) ? window.ABSOLUTE_PROYECTOS : [];
    const codes = new Set(fromList.map((p) => p.codigo.toLowerCase()));
    const fromFileList = fileList.filter((p) => p?.codigo && p?.carpeta && !codes.has(p.codigo.toLowerCase())).map(fromFile);
    return [...fromList, ...fromFileList].sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
  }

  // Crea la lista con sus columnas. Necesita permiso para crear listas en el sitio
  // (propietario del sitio; en Graph, Sites.Manage.All si la directiva del tenant lo exige).
  async createList() {
    const site = await this._site();
    const r = await this.graph(`/sites/${site}/lists`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        displayName: this.listName,
        list: { template: "genericList" },
        columns: COLS.map((name) => ({ name, text: {} })),
      }),
    });
    this.listId = r.id; this.status = "ok";
    return r.id;
  }

  // Comprueba que la URL es una carpeta accesible y devuelve sus ids.
  async resolveFolder(input) {
    const url = folderUrlFromInput(input);
    let item;
    try {
      item = await this.graph(`/shares/${shareId(url)}/driveItem?$select=id,name,folder,webUrl,parentReference`);
    } catch (e) {
      if (e.status === 404 || e.status === 403) throw new Error("No encontré esa carpeta o no tienes acceso. Ábrela en SharePoint y copia la URL desde la barra del navegador.");
      throw e;
    }
    if (!item.folder) throw new Error(`"${item.name}" es un archivo, no una carpeta.`);
    return { url, name: item.name, siteId: item.parentReference?.siteId || "", driveId: item.parentReference?.driveId, itemId: item.id };
  }

  // Agrega a una lista existente las columnas que le falten (Cliente e Iniciales llegaron después).
  async ensureColumns() {
    if (this._colsOk) return;
    const site = await this._site(), list = await this._list();
    if (!list) return;
    const have = new Set(((await this.graph(`/sites/${site}/lists/${list}/columns?$select=name`)).value || []).map((c) => c.name));
    for (const name of COLS.filter((c) => !have.has(c))) {
      await this.graph(`/sites/${site}/lists/${list}/columns`, {
        method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ name, text: {} }),
      });
    }
    this._colsOk = true;
  }

  // Guarda (crea o actualiza) un proyecto. data = { id?, codigo, nombre, url, cliente, iniciales }.
  // clientes = clientes conocidos (para no repetir iniciales).
  async save(data, all = [], clientes = []) {
    const codigo = String(data.codigo || "").trim(), nombre = String(data.nombre || "").trim();
    if (!/^[A-Za-z0-9_-]{2,20}$/.test(codigo)) throw new Error("El código debe tener de 2 a 20 letras, números, guion o guion bajo, sin espacios.");
    if (!nombre) throw new Error("Falta el nombre del proyecto.");
    if (all.some((p) => p.id !== data.id && p.codigo.toLowerCase() === codigo.toLowerCase())) throw new Error(`Ya existe un proyecto con el código ${codigo}.`);
    const cli = checkClient(data, clientes);
    const folder = await this.resolveFolder(data.url);
    const list = await this._list();
    if (!list) throw new Error(`No existe la lista "${this.listName}" en ${this.hostname}${this.sitePath}.`);
    const site = await this._site();
    try { await this.ensureColumns(); } catch (e) {
      throw new Error(`No pude agregar las columnas ${COLS.slice(5).join(", ")} a la lista "${this.listName}" (${e.message}). Pide a un administrador que abra ⚙ Proyectos una vez (las agrega solo) o que un propietario del sitio las cree como columnas de texto.`);
    }
    const fields = { Title: nombre, Codigo: codigo, CarpetaUrl: folder.url, SitioId: folder.siteId, BibliotecaId: folder.driveId, CarpetaId: folder.itemId,
      Cliente: cli.cliente, Iniciales: cli.iniciales };
    if (data.plantilla !== undefined) fields.Plantilla = String(data.plantilla || "").toUpperCase();
    if (data.opcionales !== undefined) fields.Opcionales = data.opcionales;
    if (!data.id && data.creadoPor) fields.CreadoPor = String(data.creadoPor).trim().toLowerCase();
    if (data.id) {
      await this.graph(`/sites/${site}/lists/${list}/items/${data.id}/fields`, {
        method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(fields),
      });
      return { ...fromListItem({ id: data.id, fields }) };
    }
    const r = await this.graph(`/sites/${site}/lists/${list}/items`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ fields }),
    });
    return fromListItem({ id: r.id, fields });
  }

  // Cambia sólo la plantilla de carpetas y las opcionales activadas (no toca la carpeta ni el resto).
  async setTemplate(id, plantilla, opcionales = "") {
    const site = await this._site(), list = await this._list();
    if (!list) throw new Error(`No existe la lista "${this.listName}" en ${this.hostname}${this.sitePath}.`);
    try { await this.ensureColumns(); } catch (e) {
      throw new Error(`No pude agregar las columnas Plantilla y Opcionales a la lista "${this.listName}" (${e.message}).`);
    }
    await this.graph(`/sites/${site}/lists/${list}/items/${id}/fields`, {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ Plantilla: String(plantilla || "").toUpperCase(), Opcionales: opcionales || "" }),
    });
  }

  // Códigos que tuvo antes cada proyecto, según el historial de versiones de la lista de SharePoint.
  // Devuelve [{ codigo, anteriores }]. Un proyecto cuyo historial no se puede leer va sin anteriores.
  async codigosAnteriores(projects) {
    const site = await this._site(), list = await this._list();
    if (!list) return [];
    return Promise.all(projects.filter((p) => p.id).map(async (p) => {
      try {
        const r = await this.graph(`/sites/${site}/lists/${list}/items/${p.id}/versions?$expand=fields`);
        const cods = (r.value || []).map((v) => String(v.fields?.Codigo || "").trim()).filter((c) => c && c.toLowerCase() !== p.codigo.toLowerCase());
        return { codigo: p.codigo, anteriores: [...new Set(cods)] };
      } catch (e) { console.warn(`Sin historial del proyecto ${p.codigo}`, e); return { codigo: p.codigo, anteriores: [] }; }
    }));
  }

  // Quita el proyecto de la lista. La carpeta y sus documentos no se tocan.
  async remove(id) {
    const site = await this._site(), list = await this._list();
    await this.graph(`/sites/${site}/lists/${list}/items/${id}`, { method: "DELETE" });
  }
}

// Registro en memoria para el modo demo. resolveFolder busca la carpeta en la biblioteca simulada.
export class MockProjectRegistry {
  constructor(mockLib, initial) {
    this.lib = mockLib; this.status = "ok"; this.location = "Demo › Proyectos";
    let n = 0;
    this._id = () => "r" + ++n;
    // Un proyecto con archivo: true simula uno de /config/proyectos.js (sólo lectura).
    this.items = initial.filter((p) => !p.archivo).map((p) => ({ id: this._id(), origen: "lista", codigo: p.codigo, nombre: p.nombre,
      url: `https://demo.sharepoint.com/sites/Demo/Documentos/${p.carpeta}`, carpeta: p.carpeta, cliente: p.cliente || "", iniciales: p.iniciales || "",
      plantilla: p.plantilla || "", opcionales: p.opcionales || "", creadoPor: p.creadoPor || "", anteriores: p.anteriores || [] }));
    this.fileItems = initial.filter((p) => p.archivo).map((p) => ({ origen: "archivo", codigo: p.codigo, nombre: p.nombre, carpeta: p.carpeta,
      cliente: p.cliente || "", iniciales: p.iniciales || "" }));
  }
  async load() {
    const codes = new Set(this.items.map((p) => p.codigo.toLowerCase()));
    return [...this.items, ...this.fileItems.filter((p) => !codes.has(p.codigo.toLowerCase()))];
  }
  async createList() { this.status = "ok"; }
  async resolveFolder(input) {
    const url = folderUrlFromInput(input);
    const path = decodeURIComponent(new URL(url).pathname);
    const folder = this.lib.folderBySuffix(path);
    if (!folder) throw new Error("No encontré esa carpeta o no tienes acceso. Ábrela en SharePoint y copia la URL desde la barra del navegador.");
    return { url, name: folder.name, carpeta: folder.path };
  }
  async save(data, all = [], clientes = []) {
    const codigo = String(data.codigo || "").trim(), nombre = String(data.nombre || "").trim();
    if (!/^[A-Za-z0-9_-]{2,20}$/.test(codigo)) throw new Error("El código debe tener de 2 a 20 letras, números, guion o guion bajo, sin espacios.");
    if (!nombre) throw new Error("Falta el nombre del proyecto.");
    if (all.some((p) => p.id !== data.id && p.codigo.toLowerCase() === codigo.toLowerCase())) throw new Error(`Ya existe un proyecto con el código ${codigo}.`);
    const cli = checkClient(data, clientes);
    const f = await this.resolveFolder(data.url);
    const prev = this.items.find((p) => p.id === data.id) || {};
    const rec = { id: data.id || this._id(), origen: "lista", codigo, nombre, url: f.url, carpeta: f.carpeta, ...cli,
      plantilla: data.plantilla ?? prev.plantilla ?? "", opcionales: data.opcionales ?? prev.opcionales ?? "",
      creadoPor: data.id ? prev.creadoPor || "" : String(data.creadoPor || "").trim().toLowerCase() };
    this.items = this.items.filter((p) => p.id !== rec.id).concat(rec);
    return rec;
  }
  async setTemplate(id, plantilla, opcionales = "") {
    const p = this.items.find((x) => x.id === id);
    if (p) Object.assign(p, { plantilla: String(plantilla || "").toUpperCase(), opcionales: opcionales || "" });
  }
  async codigosAnteriores(projects) { return projects.map((p) => ({ codigo: p.codigo, anteriores: p.anteriores || [] })); }
  async remove(id) { this.items = this.items.filter((p) => p.id !== id); }
}
