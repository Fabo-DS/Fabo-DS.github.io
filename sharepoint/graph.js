// Cliente mínimo de Microsoft Graph para una biblioteca de documentos de SharePoint.
import { CONFIG } from "./config.js";

const GRAPH = "https://graph.microsoft.com/v1.0";
const CHUNK = 320 * 1024 * 16; // 5 MiB, múltiplo de 320 KiB (requisito de Graph)

const ITEM_SELECT = "id,name,size,folder,file,webUrl,lastModifiedDateTime,lastModifiedBy,parentReference";

export class GraphError extends Error {
  constructor(status, body) {
    super(body?.error?.message || `Error HTTP ${status}`);
    this.status = status;
    this.code = body?.error?.code;
  }
}

export class GraphLibrary {
  constructor(auth) {
    this.auth = auth;
    this.site = null;
    this.drive = null;
    this.list = null;
    this._people = new Map();
  }

  async _fetch(url, opts = {}) {
    const token = await this.auth.getToken(CONFIG.scopes);
    const res = await fetch(url.startsWith("http") ? url : GRAPH + url, {
      ...opts,
      headers: { Authorization: `Bearer ${token}`, ...(opts.headers || {}) },
    });
    if (res.status === 204) return null;
    const body = res.headers.get("content-type")?.includes("json") ? await res.json() : null;
    if (!res.ok) throw new GraphError(res.status, body);
    return body;
  }

  // Resuelve sitio -> biblioteca (drive) -> lista asociada.
  async connect() {
    this.site = await this._fetch(`/sites/${CONFIG.siteHostname}:${CONFIG.sitePath}?$select=id,displayName,webUrl`);
    const drives = await this._fetch(`/sites/${this.site.id}/drives?$select=id,name,webUrl,driveType`);
    this.drive = drives.value.find((d) => d.name.toLowerCase() === CONFIG.libraryName.toLowerCase());
    if (!this.drive) {
      const names = drives.value.map((d) => d.name).join(", ");
      throw new Error(`No se encontró la biblioteca "${CONFIG.libraryName}". Disponibles: ${names}`);
    }
    try {
      this.list = await this._fetch(`/drives/${this.drive.id}/list?$select=id,displayName`);
    } catch { this.list = null; }
    return { site: this.site, drive: this.drive };
  }

  // Lista hijos de una carpeta (null = raíz) con columnas de la biblioteca.
  async listChildren(folderId) {
    const base = folderId ? `/drives/${this.drive.id}/items/${folderId}` : `/drives/${this.drive.id}/root`;
    let url = `${base}/children?$select=${ITEM_SELECT}&$expand=listItem($expand=fields)&$top=200`;
    const items = [];
    while (url) {
      const page = await this._fetch(url);
      items.push(...page.value);
      url = page["@odata.nextLink"] || null;
    }
    return Promise.all(items.map((i) => this._normalize(i)));
  }

  async _normalize(item) {
    const f = item.listItem?.fields || {};
    const c = CONFIG.columns;
    return {
      id: item.id,
      name: item.name,
      isFolder: !!item.folder,
      childCount: item.folder?.childCount ?? null,
      size: item.size ?? 0,
      mimeType: item.file?.mimeType || "",
      webUrl: item.webUrl,
      modified: item.lastModifiedDateTime,
      modifiedBy: item.lastModifiedBy?.user?.displayName || "",
      version: f[c.version] ?? "",
      status: f[c.status] ?? "",
      reviewer: await this._person(f, c.reviewer),
    };
  }

  // Las columnas de persona pueden llegar como objeto/arreglo con LookupValue
  // o sólo como "<Nombre>LookupId". En ese caso se busca en la lista oculta
  // "User Information List" del sitio. [SUPUESTO: depende de la configuración del tenant]
  async _person(fields, col) {
    const v = fields[col];
    if (Array.isArray(v)) return v.map((p) => p.LookupValue || p.Email).filter(Boolean).join(", ");
    if (v && typeof v === "object") return v.LookupValue || v.Email || "";
    if (typeof v === "string") return v;
    const id = fields[`${col}LookupId`];
    if (!id) return "";
    if (!this._people.has(id)) {
      this._people.set(id, this._fetch(
        `/sites/${this.site.id}/lists/User Information List/items/${id}?$expand=fields($select=Title,EMail)`
      ).then((r) => r.fields?.Title || r.fields?.EMail || `#${id}`).catch(() => `#${id}`));
    }
    return this._people.get(id);
  }

  async createFolder(parentId, name) {
    const base = parentId ? `/drives/${this.drive.id}/items/${parentId}` : `/drives/${this.drive.id}/root`;
    return this._fetch(`${base}/children`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "rename" }),
    });
  }

  // Sube un archivo. onProgress(0..1).
  async upload(parentId, file, onProgress = () => {}) {
    const parent = parentId ? `/drives/${this.drive.id}/items/${parentId}` : `/drives/${this.drive.id}/root`;
    const path = encodeURIComponent(file.name);
    if (file.size <= CONFIG.simpleUploadMaxBytes) {
      const r = await this._fetch(`${parent}:/${path}:/content?@microsoft.graph.conflictBehavior=rename`, {
        method: "PUT",
        headers: { "Content-Type": file.type || "application/octet-stream" },
        body: file,
      });
      onProgress(1);
      return r;
    }
    const session = await this._fetch(`${parent}:/${path}:/createUploadSession`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename", name: file.name } }),
    });
    let start = 0, result = null;
    while (start < file.size) {
      const end = Math.min(start + CHUNK, file.size);
      // Sin cabecera Authorization: la uploadUrl ya viene preautenticada.
      const res = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: { "Content-Range": `bytes ${start}-${end - 1}/${file.size}` },
        body: file.slice(start, end),
      });
      if (!res.ok) {
        const body = await res.json().catch(() => null);
        throw new GraphError(res.status, body);
      }
      if (res.status === 200 || res.status === 201) result = await res.json();
      start = end;
      onProgress(start / file.size);
    }
    return result;
  }

  // URL de descarga preautenticada y de corta duración.
  async downloadUrl(itemId) {
    const r = await this._fetch(`/drives/${this.drive.id}/items/${itemId}?$select=id,@microsoft.graph.downloadUrl`);
    return r["@microsoft.graph.downloadUrl"];
  }
}

// ---------------------------------------------------------------------------
// Biblioteca simulada para ?demo=1 (sin tenant). Vive sólo en memoria.
export class MockLibrary {
  constructor() {
    const now = Date.now();
    const d = (days) => new Date(now - days * 864e5).toISOString();
    let n = 0;
    const mk = (parent, name, extra = {}) => {
      const it = {
        id: "m" + ++n, parent, name, isFolder: false, size: 0, mimeType: "",
        webUrl: "#", modified: d(Math.random() * 30), modifiedBy: "Ana Pérez",
        version: "1.0", status: "", reviewer: "", ...extra,
      };
      this.items.push(it);
      return it;
    };
    this.items = [];
    const ing = mk(null, "Ingeniería", { isFolder: true, version: "", modifiedBy: "Carlos Ruiz" });
    const qa = mk(null, "Calidad", { isFolder: true, version: "" });
    mk(null, "Contratos", { isFolder: true, version: "" });
    const planos = mk(ing.id, "Planos", { isFolder: true, version: "" });
    mk(null, "Procedimiento general PR-001.pdf", { size: 482133, mimeType: "application/pdf", version: "3.0", status: "Aprobado", reviewer: "María López" });
    mk(null, "Matriz de riesgos.xlsx", { size: 88211, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", version: "1.4", status: "En revisión", reviewer: "Carlos Ruiz" });
    mk(ing.id, "Memoria de cálculo MC-104.pdf", { size: 2311200, mimeType: "application/pdf", version: "2.1", status: "En revisión", reviewer: "María López" });
    mk(ing.id, "Especificación técnica ET-22.docx", { size: 145002, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", version: "0.3", status: "Borrador", reviewer: "" });
    mk(planos.id, "P-001 Planta general.pdf", { size: 5120333, mimeType: "application/pdf", version: "4.0", status: "Aprobado", reviewer: "Jorge Díaz" });
    mk(planos.id, "P-002 Cortes.pdf", { size: 3220111, mimeType: "application/pdf", version: "1.0", status: "Rechazado", reviewer: "Jorge Díaz" });
    mk(qa.id, "Plan de calidad PC-01.pdf", { size: 901233, mimeType: "application/pdf", version: "2.0", status: "Aprobado", reviewer: "Ana Pérez" });
    this._n = () => "m" + ++n;
  }
  async connect() {
    return {
      site: { displayName: "Documentación (demo)", webUrl: "#" },
      drive: { name: "Documentos", webUrl: "#" },
    };
  }
  _count(id) { return this.items.filter((i) => i.parent === id).length; }
  async listChildren(folderId) {
    await new Promise((r) => setTimeout(r, 150));
    return this.items.filter((i) => i.parent === (folderId || null))
      .map((i) => ({ ...i, childCount: i.isFolder ? this._count(i.id) : null }));
  }
  async createFolder(parentId, name) {
    const it = { id: this._n(), parent: parentId || null, name, isFolder: true, size: 0, mimeType: "",
      webUrl: "#", modified: new Date().toISOString(), modifiedBy: "Usuario Demo", version: "", status: "", reviewer: "" };
    this.items.push(it);
    return it;
  }
  async upload(parentId, file, onProgress = () => {}) {
    for (let p = 0.25; p <= 1; p += 0.25) { await new Promise((r) => setTimeout(r, 120)); onProgress(p); }
    const it = { id: this._n(), parent: parentId || null, name: file.name, isFolder: false, size: file.size,
      mimeType: file.type, webUrl: "#", modified: new Date().toISOString(), modifiedBy: "Usuario Demo",
      version: "1.0", status: "Borrador", reviewer: "", _blob: file };
    this.items.push(it);
    return it;
  }
  async downloadUrl(itemId) {
    const it = this.items.find((i) => i.id === itemId);
    const blob = it?._blob || new Blob([`Archivo de demostración: ${it?.name}\n`], { type: "text/plain" });
    return URL.createObjectURL(blob);
  }
}
