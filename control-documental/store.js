// Capa de datos: SharePoint vía Microsoft Graph (GraphStore) o datos simulados (MockStore).
// Ambas exponen la misma interfaz:
//   connect() · listDocuments() · getHistory(doc) · getVersions(doc)
//   updateFields(doc, fields) · addHistory(entry) · createDocument({file, fields})
//   downloadUrl(doc) · nextCodeHint()
import { CONFIG } from "./config.js";
import { STATUS, ACTIONS } from "./workflow.js";

const GRAPH = "https://graph.microsoft.com/v1.0";

export class GraphError extends Error {
  constructor(status, body) {
    super(body?.error?.message || `Error HTTP ${status}`);
    this.status = status;
    this.code = body?.error?.code;
  }
}

// Campos lógicos de la app <-> columnas internas de SharePoint.
const LOGICAL = ["code", "title", "revision", "status", "project", "discipline", "docType",
  "reviewers", "approver", "approvedOn", "reason"];

function personToText(v) {
  if (Array.isArray(v)) return v.map(personToText).filter(Boolean).join("; ");
  if (v && typeof v === "object") return v.Email || v.LookupValue || "";
  return v ?? "";
}

export class GraphStore {
  constructor(auth) { this.auth = auth; }

  async _fetch(url, opts = {}) {
    const token = await this.auth.getToken(CONFIG.scopes);
    for (let attempt = 0; ; attempt++) {
      const res = await fetch(url.startsWith("http") ? url : GRAPH + url, {
        ...opts,
        headers: { Authorization: `Bearer ${token}`, ...(opts.headers || {}) },
      });
      // Límite de Graph: respeta Retry-After (máx. 3 intentos).
      if (res.status === 429 && attempt < 3) {
        const wait = (parseInt(res.headers.get("Retry-After"), 10) || 2) * 1000;
        await new Promise((r) => setTimeout(r, wait));
        continue;
      }
      if (res.status === 204) return null;
      const body = res.headers.get("content-type")?.includes("json") ? await res.json() : null;
      if (!res.ok) throw new GraphError(res.status, body);
      return body;
    }
  }

  async _all(url, opts) {
    const out = [];
    while (url) {
      const page = await this._fetch(url, opts);
      out.push(...page.value);
      url = page["@odata.nextLink"] || null;
    }
    return out;
  }

  // Bibliotecas a leer: la de config.js y la de cada proyecto (sitio/biblioteca de /config/proyectos.js).
  _libSpecs() {
    const specs = new Map();
    const add = (sitePath, library) => {
      const key = `${sitePath || ""}|${library}`.toLowerCase();
      if (!specs.has(key)) specs.set(key, { key, sitePath: sitePath || "", library });
      return key;
    };
    this.defaultKey = add(CONFIG.sitePath, CONFIG.libraryName);
    this.projectLib = {};
    for (const p of CONFIG.coding.projects) {
      this.projectLib[p.code] = add(p.site || CONFIG.sitePath, p.library || CONFIG.libraryName);
    }
    return [...specs.values()];
  }

  async _site(sitePath) {
    this._sites ||= new Map();
    if (!this._sites.has(sitePath)) {
      const ref = sitePath ? `${CONFIG.siteHostname}:${sitePath}:` : CONFIG.siteHostname; // "" = sitio raíz
      this._sites.set(sitePath, (async () => {
        const site = await this._fetch(`/sites/${ref}?$select=id,displayName,webUrl`);
        site.lists = await this._all(`/sites/${site.id}/lists?$select=id,name,displayName,webUrl,list`);
        return site;
      })());
    }
    return this._sites.get(sitePath);
  }

  // La biblioteca "Documentos compartidos" de la URL suele llamarse "Documentos" en Graph:
  // se compara con el nombre visible, el nombre interno y el último tramo de la URL.
  static _findList(lists, name) {
    const n = name.trim().toLowerCase();
    const tail = (u) => decodeURIComponent(String(u || "").split("/").filter(Boolean).pop() || "").toLowerCase();
    return lists.find((l) => l.displayName?.toLowerCase() === n) ||
      lists.find((l) => l.list?.template === "documentLibrary" && (l.name?.toLowerCase() === n || tail(l.webUrl) === n));
  }

  async connect() {
    this.libs = {};
    const errors = [];
    for (const spec of this._libSpecs()) {
      try {
        const site = await this._site(spec.sitePath);
        const list = GraphStore._findList(site.lists, spec.library);
        if (!list) {
          const libs = site.lists.filter((l) => l.list?.template === "documentLibrary").map((l) => l.displayName).join(", ");
          throw new Error(`No se encontró la biblioteca "${spec.library}" en ${site.displayName}. Disponibles: ${libs || "ninguna"}`);
        }
        const drive = await this._fetch(`/sites/${site.id}/lists/${list.id}/drive?$select=id,name,webUrl`);
        this.libs[spec.key] = { ...spec, site, list, drive };
      } catch (e) { errors.push(e.message); }
    }
    const main = this.libs[this.defaultKey] || Object.values(this.libs)[0];
    if (!main) throw new Error(errors.join(" · "));
    this.mainLib = main;
    // El historial vive en el sitio de la biblioteca principal (opcional).
    this.history = GraphStore._findList(main.site.lists, CONFIG.historyListName) || null;
    return { siteName: main.site.displayName, libraryName: main.list.displayName, driveId: main.drive.id,
      historyAvailable: !!this.history, warnings: errors };
  }

  _lib(doc) { return this.libs[doc._lib] || this.mainLib; }

  _normalize(li, lib) {
    const f = li.fields || {};
    const c = CONFIG.columns;
    const di = li.driveItem || {};
    const doc = {
      id: di.id, listItemId: li.id, name: di.name || f.FileLeafRef || "", webUrl: di.webUrl || li.webUrl,
      size: di.size || 0, modified: li.lastModifiedDateTime, modifiedBy: li.lastModifiedBy?.user?.displayName || "",
      author: li.createdBy?.user?.displayName || "", version: f[c.version] || "",
      folder: decodeURIComponent(String(di.parentReference?.path || "").split("root:")[1] || "").replace(/^\//, ""),
      _lib: lib.key, driveId: lib.drive.id,
    };
    for (const k of LOGICAL) doc[k] = personToText(f[c[k]]);
    if (!doc.title) doc.title = doc.name.replace(/\.[^.]+$/, "");
    return doc;
  }

  // Lee cada biblioteca y se queda con lo que está en la carpeta de algún proyecto (o ya tiene Código),
  // para no mezclar archivos no controlados de una biblioteca compartida.
  async listDocuments() {
    const out = [];
    for (const lib of Object.values(this.libs)) {
      const folders = CONFIG.coding.projects.filter((p) => this.projectLib[p.code] === lib.key && p.folder)
        .map((p) => p.folder.replace(/^\/|\/$/g, "").toLowerCase());
      const items = await this._all(
        `/sites/${lib.site.id}/lists/${lib.list.id}/items?$expand=fields,driveItem($select=id,name,webUrl,size,file,parentReference)&$top=200`
      );
      for (const li of items) {
        if (!li.driveItem?.file) continue;
        const d = this._normalize(li, lib);
        const f = d.folder.toLowerCase();
        if (d.code || !folders.length || folders.some((x) => f === x || f.startsWith(x + "/"))) out.push(d);
      }
    }
    return out;
  }

  _toColumns(fields) {
    const c = CONFIG.columns, out = {};
    for (const [k, v] of Object.entries(fields)) if (c[k] && k !== "version") out[c[k]] = v;
    return out;
  }

  async updateFields(doc, fields) {
    const lib = this._lib(doc);
    await this._fetch(`/sites/${lib.site.id}/lists/${lib.list.id}/items/${doc.listItemId}/fields`, {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify(this._toColumns(fields)),
    });
    return { ...doc, ...fields };
  }

  // [SUPUESTO] Lista HistorialDocumental con columnas de texto:
  // DocumentoId, Accion, EstadoAnterior, EstadoNuevo, Revision, Comentario (multilínea), UsuarioCorreo.
  async addHistory(e) {
    if (!this.history) return e;
    await this._fetch(`/sites/${this.mainLib.site.id}/lists/${this.history.id}/items`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ fields: {
        Title: ACTIONS[e.action]?.label || e.action, DocumentoId: e.docId, Accion: e.action,
        EstadoAnterior: e.from || "", EstadoNuevo: e.to || "", Revision: e.revision || "",
        Comentario: e.comment || "", UsuarioCorreo: e.by?.email || "",
      } }),
    });
    return e;
  }

  async getHistory(doc) {
    if (!this.history) return [];
    const q = encodeURIComponent(`fields/DocumentoId eq '${String(doc.id).replace(/'/g, "''")}'`);
    const items = await this._all(
      `/sites/${this.mainLib.site.id}/lists/${this.history.id}/items?$expand=fields&$filter=${q}&$top=200`,
      // DocumentoId debería estar indexada; esta cabecera permite filtrar mientras tanto.
      { headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" } }
    );
    return items.map((li) => ({
      id: li.id, docId: li.fields.DocumentoId, at: li.createdDateTime,
      by: { name: li.createdBy?.user?.displayName || "", email: li.fields.UsuarioCorreo || "" },
      action: li.fields.Accion, from: li.fields.EstadoAnterior, to: li.fields.EstadoNuevo,
      revision: li.fields.Revision || "", comment: li.fields.Comentario || "",
    }));
  }

  async getVersions(doc) {
    const v = await this._all(`/drives/${this._lib(doc).drive.id}/items/${doc.id}/versions`);
    return v.map((x) => ({ id: x.id, label: x.id, modified: x.lastModifiedDateTime,
      by: x.lastModifiedBy?.user?.displayName || "", size: x.size }));
  }

  async createDocument({ file, fields }) {
    // Se sube a la carpeta del proyecto (Graph crea las carpetas que falten al subir por ruta).
    const lib = this.libs[this.projectLib[fields.project]] || this.mainLib;
    const folder = CONFIG.coding.projects.find((p) => p.code === fields.project)?.folder || "";
    const path = [...folder.split("/").filter(Boolean), file.name].map(encodeURIComponent).join("/");
    // Subida simple (hasta 250 MB admitidos por Graph, recomendada < 4 MB). Para archivos
    // grandes se puede reutilizar la sesión de subida del explorador (/sharepoint/graph.js).
    const item = await this._fetch(`/drives/${lib.drive.id}/root:/${path}:/content?@microsoft.graph.conflictBehavior=fail`, {
      method: "PUT", headers: { "Content-Type": file.type || "application/octet-stream" }, body: file,
    });
    await this._fetch(`/drives/${lib.drive.id}/items/${item.id}/listItem/fields`, {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify(this._toColumns(fields)),
    });
    const li = await this._fetch(`/drives/${lib.drive.id}/items/${item.id}/listItem?$expand=fields,driveItem($select=id,name,webUrl,size,file,parentReference)`);
    return this._normalize(li, lib);
  }

  async downloadUrl(doc) {
    const r = await this._fetch(`/drives/${this._lib(doc).drive.id}/items/${doc.id}?$select=id,@microsoft.graph.downloadUrl`);
    return r["@microsoft.graph.downloadUrl"];
  }
}

// ---------------------------------------------------------------------------
// Datos simulados para ?demo=1. Viven en memoria (se reinician al recargar).
// Proyectos de la demostración (reemplazan a los reales sólo con ?demo=1).
export const DEMO_PROJECTS = [
  { code: "PRY01", name: "Planta de bombeo Norte", folder: "Proyectos/PRY01" },
  { code: "PRY02", name: "Ampliación subestación", folder: "Proyectos/PRY02" },
  { code: "GEN",   name: "General / corporativo",  folder: "General" },
];

export const DEMO_PEOPLE = [
  { name: "Ana Pérez", email: "ana.perez@absolute.example", role: "Autora" },
  { name: "Carlos Ruiz", email: "carlos.ruiz@absolute.example", role: "Revisor" },
  { name: "María López", email: "maria.lopez@absolute.example", role: "Revisora" },
  { name: "Jorge Díaz", email: "jorge.diaz@absolute.example", role: "Aprobador" },
];

export class MockStore {
  constructor() {
    CONFIG.coding.projects = DEMO_PROJECTS;
    const P = Object.fromEntries(DEMO_PEOPLE.map((p) => [p.name.split(" ")[0], p]));
    const day = 864e5, now = Date.now();
    const t = (d, h = 0) => new Date(now - d * day + h * 36e5).toISOString();
    this.docs = [];
    this.hist = [];
    this.versions = {};
    let n = 0;
    const doc = (o, steps) => {
      const d = {
        id: "d" + ++n, listItemId: String(n), webUrl: "#", size: 200000 + n * 73123,
        author: P.Ana.name, modifiedBy: P.Ana.name, reviewers: "", approver: "", approvedOn: "", reason: "",
        revision: "", ...o,
      };
      d.name = d.name || `${d.code} ${d.title}.pdf`;
      d.folder = CONFIG.coding.projects.find((p) => p.code === d.project)?.folder || "";
      this.docs.push(d);
      const vs = [];
      let minor = 1, major = 0;
      for (const [action, ago, who, extra] of steps) {
        const e = { id: "h" + this.hist.length, docId: d.id, at: t(ago), by: { name: who.name, email: who.email },
          action, revision: "", comment: "", ...extra };
        this.hist.push(e);
        if (action === "create" || action === "new_revision") vs.push({ id: `${major}.${minor++}`, modified: e.at, by: who.name });
        if (action === "approve") { major++; minor = 0; vs.push({ id: `${major}.0`, modified: e.at, by: who.name }); minor = 1; }
      }
      d.version = vs.at(-1)?.id || "0.1";
      d.modified = this.hist.filter((h) => h.docId === d.id).at(-1)?.at || t(1);
      this.versions[d.id] = vs.reverse().map((v) => ({ ...v, label: v.id, size: d.size }));
      return d;
    };
    const R2 = `${P.Carlos.email}; ${P.María.email}`;

    doc({ code: "ABS-PRY01-MEC-PL-0001", title: "Planta general de bombas", project: "PRY01", discipline: "MEC", docType: "PL",
      status: STATUS.APPROVED, revision: "1", reviewers: R2, approver: P.Jorge.email, approvedOn: t(6) }, [
      ["create", 40, P.Ana], ["submit", 38, P.Ana, { comment: "Emisión inicial" }],
      ["review_ok", 37, P.Carlos], ["review_ok", 36, P.María], ["approve", 35, P.Jorge, { revision: "0" }],
      ["new_revision", 12, P.Ana, { comment: "Cambio de cotas en eje 3" }], ["submit", 9, P.Ana, { comment: "Cambio de cotas en eje 3" }],
      ["review_ok", 8, P.Carlos], ["review_ok", 7, P.María], ["approve", 6, P.Jorge, { revision: "1" }],
    ]);
    doc({ code: "ABS-PRY01-MEC-MC-0001", title: "Memoria de cálculo de tuberías", project: "PRY01", discipline: "MEC", docType: "MC",
      status: STATUS.REVIEW, revision: "", reviewers: R2, approver: P.Jorge.email, reason: "Emisión inicial para construcción" }, [
      ["create", 10, P.Ana], ["submit", 2, P.Ana, { comment: "Emisión inicial para construcción" }], ["review_ok", 1, P.Carlos],
    ]);
    doc({ code: "ABS-PRY01-ELE-PL-0001", title: "Diagrama unifilar", project: "PRY01", discipline: "ELE", docType: "PL",
      status: STATUS.REVIEW, revision: "0", reviewers: P.Carlos.email, approver: P.Jorge.email, reason: "Actualizar protecciones" }, [
      ["create", 30, P.Ana], ["submit", 28, P.Ana], ["review_ok", 27, P.Carlos], ["approve", 26, P.Jorge, { revision: "0" }],
      ["new_revision", 4, P.Ana, { comment: "Actualizar protecciones" }], ["submit", 2, P.Ana, { comment: "Actualizar protecciones" }],
      ["review_ok", 1, P.Carlos],
    ]);
    doc({ code: "ABS-PRY01-CIV-ET-0001", title: "Especificación de hormigones", project: "PRY01", discipline: "CIV", docType: "ET",
      status: STATUS.DRAFT, revision: "", reviewers: P.María.email, approver: P.Jorge.email }, [
      ["create", 15, P.Ana], ["submit", 12, P.Ana], ["review_reject", 11, P.María, { comment: "Faltan las resistencias mínimas por elemento. Revisar tabla 4." }],
    ]);
    doc({ code: "ABS-PRY02-ELE-IN-0001", title: "Informe de inspección de transformadores", project: "PRY02", discipline: "ELE", docType: "IN",
      status: STATUS.DRAFT, revision: "", reviewers: "", approver: "" }, [["create", 1, P.Ana]]);
    doc({ code: "ABS-GEN-CAL-PR-0001", title: "Procedimiento de control documental", project: "GEN", discipline: "CAL", docType: "PR",
      status: STATUS.APPROVED, revision: "2", reviewers: P.María.email, approver: P.Jorge.email, approvedOn: t(60) }, [
      ["create", 200, P.Ana], ["submit", 198, P.Ana], ["review_ok", 197, P.María], ["approve", 196, P.Jorge, { revision: "0" }],
      ["new_revision", 120, P.Ana], ["submit", 118, P.Ana], ["review_ok", 117, P.María], ["approve", 116, P.Jorge, { revision: "1" }],
      ["new_revision", 65, P.Ana], ["submit", 63, P.Ana], ["review_ok", 62, P.María], ["approve", 60, P.Jorge, { revision: "2" }],
    ]);
    doc({ code: "ABS-GEN-CAL-PR-0002", title: "Procedimiento de archivo (anterior)", project: "GEN", discipline: "CAL", docType: "PR",
      status: STATUS.OBSOLETE, revision: "3", reviewers: P.María.email, approver: P.Jorge.email, approvedOn: t(400) }, [
      ["create", 500, P.Ana], ["approve", 400, P.Jorge, { revision: "3" }], ["obsolete", 90, P.Jorge, { comment: "Reemplazado por ABS-GEN-CAL-PR-0001" }],
    ]);
    doc({ code: "ABS-PRY02-CIV-PL-0001", title: "Fundaciones de subestación", project: "PRY02", discipline: "CIV", docType: "PL",
      status: STATUS.REVIEW, revision: "", reviewers: R2, approver: P.Jorge.email, reason: "Emisión para revisión del cliente" }, [
      ["create", 5, P.Ana], ["submit", 1, P.Ana, { comment: "Emisión para revisión del cliente" }],
    ]);
    this._n = n;
  }

  async connect() {
    return { siteName: "Documentación (demo)", libraryName: "Documentos controlados", driveId: "demo", historyAvailable: true };
  }
  _wait(ms = 120) { return new Promise((r) => setTimeout(r, ms)); }
  async listDocuments() { await this._wait(); return this.docs.map((d) => ({ ...d })); }
  async getHistory(doc) { await this._wait(60); return this.hist.filter((h) => h.docId === doc.id).map((h) => ({ ...h })); }
  async getVersions(doc) { await this._wait(60); return (this.versions[doc.id] || []).map((v) => ({ ...v })); }

  async updateFields(doc, fields) {
    await this._wait();
    const d = this.docs.find((x) => x.id === doc.id);
    Object.assign(d, fields, { modified: new Date().toISOString() });
    // Simula el versionado de SharePoint: aprobar publica una versión principal.
    const vs = this.versions[d.id] || (this.versions[d.id] = []);
    const [maj, min] = String(d.version || "0.0").split(".").map(Number);
    if (fields.status === STATUS.APPROVED) d.version = `${maj + 1}.0`;
    else if (fields.status === STATUS.DRAFT && doc.status === STATUS.APPROVED) d.version = `${maj}.${min + 1}`;
    if (vs[0]?.id !== d.version) vs.unshift({ id: d.version, label: d.version, modified: d.modified, by: this.user?.name || "", size: d.size });
    return { ...d };
  }
  async addHistory(e) { this.hist.push({ id: "h" + this.hist.length, ...e }); return e; }

  async createDocument({ file, fields }) {
    await this._wait(300);
    if (this.docs.some((d) => d.code === fields.code)) throw new Error(`Ya existe un documento con el código ${fields.code}.`);
    const d = { id: "d" + ++this._n, listItemId: String(this._n), name: file.name, webUrl: "#", size: file.size,
      version: "0.1", modified: new Date().toISOString(), modifiedBy: this.user?.name || "", author: this.user?.name || "",
      revision: "", approvedOn: "", reason: "", _blob: file, ...fields,
      folder: CONFIG.coding.projects.find((p) => p.code === fields.project)?.folder || "" };
    this.docs.push(d);
    this.versions[d.id] = [{ id: "0.1", label: "0.1", modified: d.modified, by: d.author, size: d.size }];
    return { ...d };
  }

  async downloadUrl(doc) {
    const d = this.docs.find((x) => x.id === doc.id);
    const blob = d?._blob || new Blob([`Documento de demostración: ${d?.code} ${d?.title}\n`], { type: "text/plain" });
    return URL.createObjectURL(blob);
  }
}
