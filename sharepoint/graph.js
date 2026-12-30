// Cliente mínimo de Microsoft Graph para una biblioteca de documentos de SharePoint.
import { CONFIG } from "./config.js";
import { deLista, pdfDemo } from "/compartido/pdf-comentarios.js";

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

// Error sin red y sin copia guardada en el equipo.
function sinConexion(causa) {
  const e = new Error("Sin conexión: esto no está guardado en el equipo");
  e.offline = true; e.cause = causa;
  return e;
}

export class GraphLibrary {
  constructor(auth) {
    this.auth = auth;
    this.site = null;
    this.drive = null;
    this.list = null;
    this._people = new Map();
  }

  // Token para Graph. Sin red no se pide (MSAL intentaría renovarlo y fallaría o
  // redirigiría al login): se devuelve null y la petición va sin token al service
  // worker, que responde con la copia guardada en el equipo si la hay.
  async _token() {
    if (!navigator.onLine) return null;
    try {
      return await Promise.race([
        this.auth.getToken(CONFIG.scopes),
        new Promise((_, rej) => setTimeout(() => rej(Object.assign(new Error("tiempo agotado al pedir el token"), { red: true })), 10000)),
      ]);
    } catch (e) {
      if (!navigator.onLine || e.red || e instanceof TypeError || /network|red|conexi|fetch/i.test(`${e.errorCode || ""} ${e.message}`)) return null;
      throw e;
    }
  }

  async _fetch(url, opts = {}) {
    const full = url.startsWith("http") ? url : GRAPH + url;
    const token = await this._token();
    let res;
    try {
      res = await fetch(full, {
        ...opts,
        headers: { ...(token ? { Authorization: `Bearer ${token}` } : {}), ...(opts.headers || {}) },
      });
    } catch (e) {
      throw sinConexion(e);
    }
    this.sinConexion = res.headers.has("X-Absolute-Sin-Conexion");
    if (!token && !res.ok) throw sinConexion();
    if (res.status === 204) return null;
    const json = res.headers.get("content-type")?.includes("json");
    // "Guardar sin conexión" registra aquí las respuestas que necesita conservar.
    if (this.alResponder && res.ok && json && (!opts.method || opts.method === "GET")) {
      await this.alResponder(full, res.clone());
    }
    const body = json ? await res.json() : null;
    if (!res.ok) throw new GraphError(res.status, body);
    return body;
  }

  // Llamada genérica a Graph (la usa el registro de proyectos).
  api(url, opts) { return this._fetch(url, opts); }

  // Proyecto guardado en la lista: ya trae los ids de biblioteca y carpeta.
  async _connectByIds(project) {
    this.drive = await this._fetch(`/drives/${project.driveId}?$select=id,name,webUrl`);
    try {
      this.list = await this._fetch(`/drives/${this.drive.id}/list?$select=id,displayName,parentReference`);
    } catch { this.list = null; }
    const siteId = project.siteId || this.list?.parentReference?.siteId;
    this.site = siteId ? await this._fetch(`/sites/${siteId}?$select=id,displayName,webUrl`) : { id: null, displayName: "" };
    let it;
    try {
      it = await this._fetch(`/drives/${this.drive.id}/items/${project.itemId}?$select=id,name,folder,parentReference`);
    } catch (e) {
      if (e.status === 404) throw new Error(`La carpeta del proyecto "${project.nombre}" ya no existe o fue movida. Edita el proyecto y pega su URL nueva.`);
      throw e;
    }
    const parent = (it.parentReference?.path || "").replace(/^.*?root:\/?/, "");
    let folder = parent ? `${parent}/${it.name}` : it.name;
    try { folder = decodeURIComponent(folder); } catch { /* ya decodificada */ }
    this.rootId = it.id; this.rootPath = folder;
    return { site: this.site, drive: this.drive, folder };
  }

  // Resuelve sitio -> biblioteca (drive) -> lista asociada -> carpeta raíz del proyecto.
  // project = { driveId, itemId, siteId? } (lista de proyectos) o
  //           { sitio?, biblioteca?, carpeta? } (archivo /config/proyectos.js); null = toda la biblioteca.
  async connect(project = null) {
    if (project?.driveId && project?.itemId) return this._connectByIds(project);
    const sitePath = (project?.sitio || CONFIG.sitePath || "").replace(/\/+$/, "");
    const libraryName = project?.biblioteca || CONFIG.libraryName;
    const siteRef = sitePath ? `${CONFIG.siteHostname}:${sitePath}` : CONFIG.siteHostname;
    this.site = await this._fetch(`/sites/${siteRef}?$select=id,displayName,webUrl`);
    const drives = await this._fetch(`/sites/${this.site.id}/drives?$select=id,name,webUrl,driveType`);
    // La biblioteca se reconoce por su nombre visible o por el último tramo de su URL
    // ("Documentos compartidos" en la URL puede llamarse "Documentos" en Graph).
    const want = libraryName.toLowerCase();
    const urlName = (d) => { try { return decodeURIComponent(new URL(d.webUrl).pathname.split("/").filter(Boolean).pop() || ""); } catch { return ""; } };
    this.drive = drives.value.find((d) => d.name.toLowerCase() === want) ||
      drives.value.find((d) => urlName(d).toLowerCase() === want);
    if (!this.drive) {
      const names = drives.value.map((d) => d.name).join(", ");
      throw new Error(`No se encontró la biblioteca "${libraryName}". Disponibles: ${names}`);
    }
    try {
      this.list = await this._fetch(`/drives/${this.drive.id}/list?$select=id,displayName`);
    } catch { this.list = null; }
    this.rootId = null; this.rootPath = "";
    const folder = (project?.carpeta || "").replace(/^\/+|\/+$/g, "");
    if (folder) {
      const path = folder.split("/").map(encodeURIComponent).join("/");
      try {
        const it = await this._fetch(`/drives/${this.drive.id}/root:/${path}?$select=id,name,folder`);
        this.rootId = it.id; this.rootPath = folder;
      } catch (e) {
        if (e.status === 404) throw new Error(`No existe la carpeta "${folder}" en la biblioteca "${this.drive.name}". Créala en SharePoint o corrige /config/proyectos.js.`);
        throw e;
      }
    }
    return { site: this.site, drive: this.drive, folder };
  }

  // Ruta de la API para una carpeta (null = raíz del proyecto o de la biblioteca).
  _folderBase(folderId) {
    const id = folderId || this.rootId;
    return id ? `/drives/${this.drive.id}/items/${id}` : `/drives/${this.drive.id}/root`;
  }

  // Ruta relativa a la carpeta del proyecto ("" si está fuera de ella o en la raíz).
  _relPath(fullPath) {
    if (!this.rootPath) return fullPath;
    if (fullPath === this.rootPath) return "";
    return fullPath.startsWith(this.rootPath + "/") ? fullPath.slice(this.rootPath.length + 1) : null;
  }

  // Lista hijos de una carpeta (null = raíz) con columnas de la biblioteca.
  async listChildren(folderId) {
    if (String(folderId).startsWith("local-")) return []; // carpeta creada sin señal, aún no está en SharePoint
    const base = this._folderBase(folderId);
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
      parentPath: (item.parentReference?.path || "").replace(/^.*?root:\/?/, ""),
      version: f[c.version] ?? "",
      status: f[c.status] ?? "",
      reviewer: await this._person(f, c.reviewer),
      description: (c.description || []).map((k) => f[k]).find((v) => typeof v === "string" && v.trim()) || "",
      revision: f.Revision ?? "",
      code: f[CONFIG.codeColumn] ?? "",
      listItemId: item.listItem?.id ?? null,
      fields: f,
    };
  }

  // Nombre visible de una columna de persona (para el panel de propiedades).
  personName(fields, col) { return this._person(fields, col); }

  // Definición de columnas de la biblioteca: name -> { choices, readOnly }.
  async columnDefs() {
    if (!this._cols) {
      this._cols = (async () => {
        const map = new Map();
        if (!this.list) return map;
        const r = await this._fetch(`/sites/${this.site.id}/lists/${this.list.id}/columns?$select=name,displayName,choice,readOnly`);
        for (const c of r.value || []) map.set(c.name, { choices: c.choice?.choices || null, readOnly: !!c.readOnly, displayName: c.displayName || "" });
        return map;
      })().catch(() => new Map());
    }
    return this._cols;
  }

  // Crea una columna de texto de varias líneas (p. ej. "Descripción" si la biblioteca no la tiene).
  // Necesita permiso para administrar la biblioteca; si no, Graph responde 403.
  async addTextColumn(name, displayName) {
    if (!this.list) throw new Error("no hay biblioteca");
    await this._fetch(`/sites/${this.site.id}/lists/${this.list.id}/columns`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name, displayName, text: { allowMultipleLines: true, linesForEditing: 4 } }),
    });
    this._cols = null;
  }

  // Actualiza columnas del elemento de lista asociado al archivo.
  async updateFields(item, patch) {
    if (!this.list || !item.listItemId) throw new Error("el archivo no tiene elemento de lista asociado");
    return this._fetch(`/sites/${this.site.id}/lists/${this.list.id}/items/${item.listItemId}/fields`, {
      method: "PATCH", headers: { "Content-Type": "application/json" }, body: JSON.stringify(patch),
    });
  }

  // Igual que updateFields, pero sólo con el id del archivo (p. ej. recién subido).
  async setFieldsById(itemId, patch) {
    if (!this.list) return null;
    const li = await this._fetch(`/drives/${this.drive.id}/items/${itemId}/listItem?$select=id`);
    return this.updateFields({ listItemId: li.id }, patch);
  }

  // Lecturas que no aceptan la copia guardada en el equipo (compartir con clientes: ./compartir.js).
  async fresco(url) {
    const res = await fetch(GRAPH + url, { headers: { Authorization: `Bearer ${await this._token()}` } });
    if (res.headers.has("X-Absolute-Sin-Conexion")) throw sinConexion();
    const body = await res.json().catch(() => null);
    if (!res.ok) throw new GraphError(res.status, body);
    return body;
  }
  async blobFresco(driveId, itemId) {
    const res = await fetch(`${GRAPH}/drives/${driveId}/items/${itemId}/content`, { headers: { Authorization: `Bearer ${await this._token()}` } });
    if (res.headers.has("X-Absolute-Sin-Conexion")) throw sinConexion();
    if (!res.ok) throw new GraphError(res.status, await res.json().catch(() => null));
    return res.blob();
  }

  // Carpeta raíz del proyecto (o de la biblioteca), con su URL para la API de permisos de SharePoint.
  async rootItem() {
    return this._fetch(`${this._folderBase(null)}?$select=id,name,webUrl`);
  }

  // "Enviar a revisión": Borrador -> En revisión. El flujo de Power Automate
  // se dispara con ese cambio. [SUPUESTO: el archivo no está desprotegido (check-out)]
  submitForReview(item) {
    return this.updateFields(item, { [CONFIG.columns.status]: CONFIG.workflow.review });
  }

  async rename(itemId, name) {
    return this._fetch(`/drives/${this.drive.id}/items/${itemId}`, {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name, "@microsoft.graph.conflictBehavior": "fail" }),
    });
  }

  // Mueve a otra carpeta de la misma biblioteca. El elemento conserva su id, así que los
  // comentarios del visor PDF (DocumentoId = sp:<driveId>:<itemId>), el historial, las versiones
  // y las copias sin conexión lo siguen. Si en el destino ya hay uno con el mismo nombre, falla (409).
  async move(itemId, parentId) {
    return this._fetch(`/drives/${this.drive.id}/items/${itemId}`, {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ parentReference: { id: parentId || this.rootId || (await this.rootItem()).id },
        "@microsoft.graph.conflictBehavior": "fail" }),
    });
  }

  // En SharePoint va a la papelera de reciclaje del sitio (recuperable).
  async remove(itemId) {
    return this._fetch(`/drives/${this.drive.id}/items/${itemId}`, { method: "DELETE" });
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
    return this.createFolderIn(this.drive.id, parentId || this.rootId, name);
  }
  // Igual, pero en una biblioteca y carpeta explícitas (cola de lo agregado sin señal).
  async createFolderIn(driveId, parentId, name) {
    const base = parentId ? `/drives/${driveId}/items/${parentId}` : `/drives/${driveId}/root`;
    return this._fetch(`${base}/children`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "rename" }),
    });
  }

  // Sube un archivo. onProgress(0..1).
  async upload(parentId, file, onProgress = () => {}) {
    return this.uploadTo(this.drive.id, parentId || this.rootId, file, onProgress);
  }
  async uploadTo(driveId, parentId, file, onProgress = () => {}) {
    const parent = parentId ? `/drives/${driveId}/items/${parentId}` : `/drives/${driveId}/root`;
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
    return this._uploadChunks(session, file, onProgress);
  }

  // Sube un archivo encima de uno existente (mismo driveItem): SharePoint guarda
  // la versión anterior en el historial y crea la siguiente. Conserva nombre y columnas.
  async uploadVersion(itemId, file, onProgress = () => {}) {
    return this.replaceIn(this.drive.id, itemId, file, onProgress);
  }
  async replaceIn(driveId, itemId, file, onProgress = () => {}) {
    const base = `/drives/${driveId}/items/${itemId}`;
    if (file.size <= CONFIG.simpleUploadMaxBytes) {
      const r = await this._fetch(`${base}/content`, {
        method: "PUT",
        headers: { "Content-Type": file.type || "application/octet-stream" },
        body: file,
      });
      onProgress(1);
      return r;
    }
    const session = await this._fetch(`${base}/createUploadSession`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "replace" } }),
    });
    return this._uploadChunks(session, file, onProgress);
  }

  // Registra una acción en la lista de historial del control documental (HistorialDocumental,
  // en el sitio del proyecto). Si la lista no existe, no hace nada. Columnas: ver control-documental/store.js.
  async addHistory(e) {
    if (this._history === undefined) {
      try { this._history = (await this._fetch(`/sites/${this.site.id}/lists/${encodeURIComponent(CONFIG.historyListName)}?$select=id`)).id; }
      catch (err) { if (err.status === 404) this._history = null; else throw err; }
    }
    if (!this._history) return false;
    await this._fetch(`/sites/${this.site.id}/lists/${this._history}/items`, {
      method: "POST", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ fields: {
        Title: e.title || e.action, DocumentoId: e.docId, Accion: e.action, EstadoAnterior: e.from || "",
        EstadoNuevo: e.to || "", Revision: e.revision || "", Comentario: e.comment || "", UsuarioCorreo: e.email || "",
      } }),
    });
    return true;
  }

  async _uploadChunks(session, file, onProgress) {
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

  // Varias peticiones GET en una sola llamada ($batch, máx. 20 por lote).
  // Devuelve Map id -> cuerpo (sólo respuestas correctas).
  async _batch(requests) {
    const out = new Map();
    for (let i = 0; i < requests.length; i += 20) {
      const chunk = requests.slice(i, i + 20).map((r) => ({ method: "GET", ...r }));
      const res = await this._fetch("/$batch", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ requests: chunk }),
      });
      for (const r of res.responses || []) if (r.status < 300) out.set(r.id, r.body);
    }
    return out;
  }

  // Búsqueda en toda la biblioteca (nombre, contenido y metadatos indexados).
  async search(text) {
    const q = text.replace(/'/g, "''");
    const r = await this._fetch(`/drives/${this.drive.id}/root/search(q='${encodeURIComponent(q)}')?$select=id&$top=50`);
    const ids = (r.value || []).map((i) => i.id);
    // La búsqueda no expande columnas: se piden los elementos completos por lote.
    const full = await this._batch(ids.map((id) => ({
      id, url: `/drives/${this.drive.id}/items/${id}?$select=${ITEM_SELECT}&$expand=listItem($expand=fields)`,
    })));
    const items = await Promise.all(ids.filter((id) => full.has(id)).map((id) => this._normalize(full.get(id))));
    // La búsqueda es de toda la biblioteca: se dejan sólo los resultados dentro del proyecto.
    return items.filter((i) => i.id !== this.rootId).flatMap((i) => {
      let p = i.parentPath;
      try { p = decodeURIComponent(p); } catch { /* ruta sin codificar */ }
      const rel = this._relPath(p);
      return rel === null ? [] : [{ ...i, parentPath: rel }];
    });
  }

  // URL embebible de vista previa (Office, PDF, imágenes...). Caduca a los pocos minutos.
  async previewUrl(itemId) {
    const r = await this._fetch(`/drives/${this.drive.id}/items/${itemId}/preview`, {
      method: "POST", headers: { "Content-Type": "application/json" }, body: "{}",
    });
    return r.getUrl ? r.getUrl + (r.getUrl.includes("?") ? "&" : "?") + "nb=true" : null;
  }

  // Número de comentarios del visor PDF por archivo. Lee la lista del sitio
  // CONFIG.comments.listName, donde cada comentario guarda
  // DocumentoId = "sp:<driveId>:<itemId>". Devuelve Map itemId -> número.
  async commentCounts(itemIds) {
    const counts = new Map();
    if (!itemIds.length) return counts;
    const { listName, docIdColumn } = CONFIG.comments;
    if (this._commentsListId === undefined) {
      try {
        const l = await this._fetch(`/sites/${this.site.id}/lists/${encodeURIComponent(listName)}?$select=id`);
        this._commentsListId = l.id;
      } catch { this._commentsListId = null; } // la lista aún no existe
    }
    if (!this._commentsListId) return counts;
    const res = await this._batch(itemIds.map((id) => {
      const key = `sp:${this.drive.id}:${id}`.replace(/'/g, "''");
      return {
        id,
        url: `/sites/${this.site.id}/lists/${this._commentsListId}/items?$select=id&$expand=fields($select=Estado)&$top=999&$filter=fields/${docIdColumn} eq '${encodeURIComponent(key)}'`,
        // Necesario si la columna no está indexada (conviene indexarla en SharePoint).
        headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" },
      };
    }));
    // { total, open }: los comentarios con Estado "Resuelto" (lo marca el visor) no cuentan como abiertos.
    for (const [id, body] of res) {
      const all = body.value || [];
      counts.set(id, { total: all.length, open: all.filter((c) => c.fields?.Estado !== "Resuelto").length });
    }
    return counts;
  }

  // Comentarios completos de un PDF (formas, destacador, lápiz, respuestas) para
  // descargarlo "con comentarios". Ver /compartido/pdf-comentarios.js.
  async commentsFor(itemId) {
    if (this._commentsListId === undefined) {
      try {
        const l = await this._fetch(`/sites/${this.site.id}/lists/${encodeURIComponent(CONFIG.comments.listName)}?$select=id`);
        this._commentsListId = l.id;
      } catch { this._commentsListId = null; }
    }
    if (!this._commentsListId) return [];
    const key = `sp:${this.drive.id}:${itemId}`.replace(/'/g, "''");
    let url = `/sites/${this.site.id}/lists/${this._commentsListId}/items?$expand=fields&$top=500&$filter=fields/${CONFIG.comments.docIdColumn} eq '${encodeURIComponent(key)}'`;
    const out = [];
    while (url) {
      const r = await this._fetch(url, { headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" } });
      out.push(...(r.value || []).map(deLista));
      url = r["@odata.nextLink"];
    }
    return out;
  }

  // Historial de versiones (la más reciente primero).
  async versions(itemId) {
    const r = await this._fetch(`/drives/${this.drive.id}/items/${itemId}/versions`);
    return (r.value || []).map((v) => ({
      id: v.id, modified: v.lastModifiedDateTime, size: v.size ?? 0,
      modifiedBy: v.lastModifiedBy?.user?.displayName || "",
    }));
  }

  // Descarga una versión anterior. Graph responde con una redirección a una URL
  // de descarga; se baja como blob. [SUPUESTO: la redirección permite CORS]
  async versionBlob(itemId, versionId) {
    return this._blob(`/drives/${this.drive.id}/items/${itemId}/versions/${encodeURIComponent(versionId)}/content`);
  }
  async versionBlobUrl(itemId, versionId) { return URL.createObjectURL(await this.versionBlob(itemId, versionId)); }

  // Contenido del archivo como blob (lo usa la descarga en el celular). Pasa por el
  // service worker, que guarda una copia para verlo sin conexión.
  async fileBlob(itemId) { return this._blob(`/drives/${this.drive.id}/items/${itemId}/content`); }

  async _blob(path) {
    const token = await this._token();
    let res;
    try {
      res = await fetch(`${GRAPH}${path}`, { headers: token ? { Authorization: `Bearer ${token}` } : {} });
    } catch (e) { throw sinConexion(e); }
    if (!token && !res.ok) throw sinConexion();
    if (!res.ok) throw new GraphError(res.status, await res.json().catch(() => null));
    return res.blob();
  }

  // URL de descarga preautenticada y de corta duración.
  async downloadUrl(itemId) {
    const r = await this._fetch(`/drives/${this.drive.id}/items/${itemId}?$select=id,@microsoft.graph.downloadUrl`);
    return r["@microsoft.graph.downloadUrl"];
  }
}

const DEMO_DESC = {
  "Procedimiento general PR-001.pdf": "Procedimiento general de control documental",
  "Matriz de riesgos.xlsx": "Matriz de riesgos del proyecto y medidas de control",
  "Memoria de cálculo MC-104.pdf": "Memoria de cálculo estructural soporte bombas",
  "Especificación técnica ET-22.docx": "Especificación técnica de tableros eléctricos",
  "P-001 Planta general.pdf": "Plano de planta general, disposición de equipos",
  "P-002 Cortes.pdf": "Cortes y elevaciones sala de bombas",
  "Plan de calidad PC-01.pdf": "Plan de calidad del proyecto",
  "Estudio de cargas EC-01.pdf": "Estudio de cargas subestación",
  "Diagrama unilineal DU-01.pdf": "Diagrama unilineal de media tensión",
  "Política de calidad.pdf": "Política de calidad de la empresa",
};

// ---------------------------------------------------------------------------
// Biblioteca simulada para ?demo=1 (sin tenant). Vive sólo en memoria.
// Plano DXF de muestra para la demo: planta con muros, puertas, tableros (bloque) y textos.
function dxfDemo() {
  const L = [];
  const e = (...kv) => L.push(...kv.map(String));
  e(0, "SECTION", 2, "HEADER", 9, "$INSUNITS", 70, 6, 0, "ENDSEC");
  e(0, "SECTION", 2, "TABLES", 0, "TABLE", 2, "LAYER");
  for (const [n, c] of [["MUROS", 7], ["PUERTAS", 3], ["EQUIPOS", 1], ["CANALIZACION", 4], ["TEXTOS", 2], ["COTAS", 8]]) e(0, "LAYER", 2, n, 70, 0, 62, c);
  e(0, "ENDTAB", 0, "ENDSEC");
  e(0, "SECTION", 2, "BLOCKS", 0, "BLOCK", 2, "TABLERO", 70, 0, 10, 0, 20, 0);
  e(0, "LWPOLYLINE", 8, 0, 90, 4, 70, 1, 10, 0, 20, 0, 10, 1.2, 20, 0, 10, 1.2, 20, 0.6, 10, 0, 20, 0.6);
  e(0, "LINE", 8, 0, 10, 0, 20, 0, 11, 1.2, 21, 0.6, 0, "LINE", 8, 0, 10, 0, 20, 0.6, 11, 1.2, 21, 0);
  e(0, "ENDBLK", 0, "ENDSEC");
  e(0, "SECTION", 2, "ENTITIES");
  const muro = (pts) => { e(0, "LWPOLYLINE", 8, "MUROS", 90, pts.length / 2, 70, 1); for (let i = 0; i < pts.length; i += 2) e(10, pts[i], 20, pts[i + 1]); };
  muro([0, 0, 24, 0, 24, 14, 0, 14]); muro([0.25, 0.25, 23.75, 0.25, 23.75, 13.75, 0.25, 13.75]);
  e(0, "LINE", 8, "MUROS", 10, 12, 20, 0.25, 11, 12, 21, 9, 0, "LINE", 8, "MUROS", 10, 12, 20, 10.2, 11, 12, 21, 13.75);
  e(0, "LINE", 8, "PUERTAS", 10, 12, 20, 9, 11, 13.2, 21, 9, 0, "ARC", 8, "PUERTAS", 10, 12, 20, 9, 40, 1.2, 50, 0, 51, 90);
  e(0, "LINE", 8, "PUERTAS", 10, 3, 20, 0, 11, 3, 21, 1.4, 0, "ARC", 8, "PUERTAS", 10, 3, 20, 0, 40, 1.4, 50, 0, 51, 90);
  for (let k = 0; k < 6; k++) e(0, "INSERT", 8, "EQUIPOS", 2, "TABLERO", 10, 14 + k * 1.5, 20, 12.6, 41, 1, 42, 1, 50, 0);
  e(0, "INSERT", 8, "EQUIPOS", 2, "TABLERO", 10, 1, 20, 6, 41, 2, 42, 2, 50, 90);
  e(0, "CIRCLE", 8, "EQUIPOS", 10, 6, 20, 7, 40, 1.5, 0, "CIRCLE", 8, "EQUIPOS", 10, 6, 20, 7, 40, 0.3);
  e(0, "LWPOLYLINE", 8, "CANALIZACION", 90, 4, 70, 0, 10, 0.6, 20, 7, 10, 4.5, 20, 7, 42, -0.4, 10, 8, 20, 9, 10, 18, 20, 12);
  e(0, "TEXT", 8, "TEXTOS", 10, 4, 20, 11.5, 40, 0.6, 1, "SALA ELÉCTRICA");
  e(0, "TEXT", 8, "TEXTOS", 10, 16, 20, 11.2, 40, 0.35, 1, "TABLEROS TD-01 A TD-06");
  e(0, "MTEXT", 8, "TEXTOS", 10, 14, 20, 6, 40, 0.3, 71, 1, 1, "NOTAS:\\P1. Canalización EMT 3/4\"\\P2. Altura tableros 1,8 m");
  e(0, "LINE", 8, "COTAS", 10, 0, 20, -1, 11, 24, 21, -1, 0, "TEXT", 8, "COTAS", 10, 12, 20, -0.8, 11, 12, 21, -0.8, 72, 1, 40, 0.35, 1, "24,00");
  e(0, "ENDSEC", 0, "EOF");
  return L.join("\n");
}

export class MockLibrary {
  constructor() {
    this.demo = true; // "Guardar sin conexión" no pasa el PDF al visor en la demo
    const now = Date.now();
    const d = (days) => new Date(now - days * 864e5).toISOString();
    let n = 0;
    const mk = (parent, name, extra = {}) => {
      const it = {
        id: "m" + ++n, parent, name, isFolder: false, size: 0, mimeType: "",
        webUrl: "#", modified: d(Math.random() * 30), modifiedBy: ["Ana Pérez", "Carlos Ruiz", "María López", "Jorge Díaz"][n % 4],
        version: "1.0", status: "", reviewer: "", ...extra,
      };
      this.items.push(it);
      return it;
    };
    this.items = [];
    // Carpetas de proyecto (ids "p…" para no mover los ids "m…" de los documentos).
    const fold = (id, parent, name) => this.items.push({ id, parent, name, isFolder: true, size: 0, mimeType: "",
      webUrl: "#", modified: d(40), modifiedBy: "Ana Pérez", version: "", status: "", reviewer: "" });
    fold("p1", null, "Proyectos"); fold("p2", "p1", "PRY01"); fold("p3", "p1", "PRY02"); fold("p4", null, "General");
    const P1 = "p2";
    const ing = mk(P1, "Ingeniería", { isFolder: true, version: "", modifiedBy: "Carlos Ruiz" });
    const qa = mk(P1, "Calidad", { isFolder: true, version: "" });
    mk(P1, "Contratos", { isFolder: true, version: "" });
    const planos = mk(ing.id, "Planos", { isFolder: true, version: "" });
    mk(P1, "Procedimiento general PR-001.pdf", { size: 482133, mimeType: "application/pdf", version: "3.0", status: "Aprobado", reviewer: "María López" });
    mk(P1, "Matriz de riesgos.xlsx", { size: 88211, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", version: "1.4", status: "En revisión", reviewer: "Carlos Ruiz" });
    mk(ing.id, "Memoria de cálculo MC-104.pdf", { size: 2311200, mimeType: "application/pdf", version: "2.1", status: "En revisión", reviewer: "María López" });
    mk(ing.id, "Especificación técnica ET-22.docx", { size: 145002, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", version: "0.3", status: "Borrador", reviewer: "" });
    mk(planos.id, "P-001 Planta general.pdf", { size: 5120333, mimeType: "application/pdf", version: "4.0", status: "Aprobado", reviewer: "Jorge Díaz" });
    mk(planos.id, "P-002 Cortes.pdf", { size: 3220111, mimeType: "application/pdf", version: "1.0", status: "Obsoleto", reviewer: "Jorge Díaz" });
    mk(qa.id, "Plan de calidad PC-01.pdf", { size: 901233, mimeType: "application/pdf", version: "2.0", status: "Aprobado", reviewer: "Ana Pérez" });
    mk("p3", "Estudio de cargas EC-01.pdf", { size: 733001, mimeType: "application/pdf", version: "1.0", status: "En revisión", reviewer: "Jorge Díaz" });
    mk("p3", "Diagrama unilineal DU-01.pdf", { size: 1290001, mimeType: "application/pdf", version: "0.2", status: "Borrador", reviewer: "" });
    mk("p4", "Política de calidad.pdf", { size: 210443, mimeType: "application/pdf", version: "5.0", status: "Aprobado", reviewer: "Ana Pérez" });
    const dxf = dxfDemo();
    mk(planos.id, "P-003 Planta eléctrica.dxf", { size: dxf.length, mimeType: "image/vnd.dxf", version: "1.0", status: "En revisión", reviewer: "Jorge Díaz", _blob: new Blob([dxf], { type: "image/vnd.dxf" }) });
    mk(planos.id, "P-004 Layout sala eléctrica.dwg", { size: 149218, mimeType: "image/vnd.dwg", version: "2.0", status: "Aprobado", reviewer: "Jorge Díaz", _url: "/sharepoint/demo/plano-ejemplo.dwg" });
    this._n = () => "m" + ++n;
  }
  async connect(project = null) {
    await new Promise((r) => setTimeout(r, 60));
    this.rootId = null;
    const folder = (project?.carpeta || "").replace(/^\/+|\/+$/g, "");
    if (folder) {
      let cur = null;
      for (const part of folder.split("/")) {
        const next = this.items.find((i) => i.parent === cur && i.isFolder && i.name.toLowerCase() === part.toLowerCase());
        if (!next) throw new Error(`No existe la carpeta "${folder}" en la biblioteca "Documentos". Créala en SharePoint o corrige /config/proyectos.js.`);
        cur = next.id;
      }
      this.rootId = cur;
    }
    return { site: { displayName: "Documentación (demo)", webUrl: "#" }, drive: { name: "Documentos", webUrl: "#" }, folder };
  }
  // Carpeta simulada cuya ruta completa termina igual que `path` (para "pegar la URL").
  folderBySuffix(path) {
    const clean = path.replace(/\/+$/, "").toLowerCase();
    const full = (it) => { const parts = [it.name]; for (let p = this.items.find((i) => i.id === it.parent); p; p = this.items.find((i) => i.id === p.parent)) parts.unshift(p.name); return parts.join("/"); };
    const hits = this.items.filter((i) => i.isFolder).map((i) => ({ ...i, path: full(i) }))
      .filter((i) => clean.endsWith("/" + i.path.toLowerCase()))
      .sort((a, b) => b.path.length - a.path.length);
    return hits[0] || null;
  }
  _inRoot(it) {
    if (!this.rootId) return true;
    for (let p = it.parent; p; p = this.items.find((i) => i.id === p)?.parent) if (p === this.rootId) return true;
    return false;
  }
  _count(id) { return this.items.filter((i) => i.parent === id).length; }
  async listChildren(folderId) {
    await new Promise((r) => setTimeout(r, 150));
    if (String(folderId).startsWith("local-")) return [];
    return this.items.filter((i) => i.parent === (folderId || this.rootId || null)).map((i) => this._pub(i));
  }
  async createFolder(parentId, name) {
    const it = { id: this._n(), parent: parentId || this.rootId || null, name, isFolder: true, size: 0, mimeType: "",
      webUrl: "#", modified: new Date().toISOString(), modifiedBy: "Usuario Demo", version: "", status: "", reviewer: "" };
    this.items.push(it);
    return it;
  }
  createFolderIn(_drive, parentId, name) { return this.createFolder(parentId, name); }
  uploadTo(_drive, parentId, file, onProgress) { return this.upload(parentId, file, onProgress); }
  async upload(parentId, file, onProgress = () => {}) {
    for (let p = 0.25; p <= 1; p += 0.25) { await new Promise((r) => setTimeout(r, 120)); onProgress(p); }
    // Como SharePoint con conflictBehavior=rename: "nombre 1.ext", "nombre 2.ext"…
    const parent = parentId || this.rootId || null, taken = (n) => this.items.some((i) => i.parent === parent && i.name.toLowerCase() === n.toLowerCase());
    let name = file.name;
    for (let k = 1; taken(name); k++) name = file.name.replace(/(\.[^.]*)?$/, (ext) => ` ${k}${ext}`);
    const it = { id: this._n(), parent, name, isFolder: false, size: file.size,
      mimeType: file.type, webUrl: "#", modified: new Date().toISOString(), modifiedBy: "Usuario Demo",
      version: "1.0", status: "Borrador", reviewer: "", _blob: file };
    this.items.push(it);
    return it;
  }
  async addHistory(e) { (this.history ||= []).push(e); console.info("[demo] historial", e.action, e.from, "→", e.to, e.comment); return true; }
  async uploadVersion(itemId, file, onProgress = () => {}) {
    for (let p = 0.25; p <= 1; p += 0.25) { await new Promise((r) => setTimeout(r, 120)); onProgress(p); }
    const it = this.items.find((i) => i.id === itemId);
    const major = parseInt(String(it.version || "1.0"), 10) || 1;
    Object.assign(it, { version: `${major + 1}.0`, size: file.size, mimeType: file.type || it.mimeType, _blob: file,
      modified: new Date().toISOString(), modifiedBy: "Usuario Demo" });
    return this._pub(it);
  }
  _pathOf(it) {
    const parts = [];
    for (let p = this.items.find((i) => i.id === it.parent); p && p.id !== this.rootId; p = this.items.find((i) => i.id === p.parent)) parts.unshift(p.name);
    return parts.join("/");
  }
  async search(text) {
    await new Promise((r) => setTimeout(r, 150));
    const q = text.toLowerCase();
    return this.items.filter((i) => this._inRoot(i) && [i.name, i.status, i.reviewer].some((v) => String(v).toLowerCase().includes(q)))
      .map((i) => ({ ...this._pub(i), parentPath: this._pathOf(i) }));
  }
  async commentCounts(ids) {
    const preset = { m5: [4, 1], m7: [2, 2], m9: [7, 0], m11: [1, 1] };
    return new Map(ids.map((id) => [id, { total: preset[id]?.[0] || 0, open: preset[id]?.[1] || 0 }]));
  }
  // Demo: comentarios de ejemplo en los PDF con contador, repartidos entre la versión 1.0 y la actual.
  async commentsFor(itemId) {
    const n = { m5: 4, m7: 2, m9: 7, m11: 1 }[itemId] || 0;
    const it = this.items.find((i) => i.id === itemId);
    const who = ["Ana Pérez", "Carlos Ruiz", "María López", "Jorge Díaz"];
    const out = [];
    for (let k = 0; k < n; k++) out.push({
      id: `${itemId}-c${k}`, page: 1 + (k % 2), x: 0.12 + 0.18 * (k % 4), y: 0.3 + 0.12 * (k % 3), w: 0.14, h: 0.2,
      shape: ["rect", "ellipse", "arrow", null][k % 4], text: `Comentario de ejemplo ${k + 1}`, author: who[k % 4],
      status: k % 3 === 2 ? "Resuelto" : "Abierto", version: k % 2 ? "1.0" : it?.version || null, created: new Date(Date.now() - k * 36e5).toISOString(),
    });
    if (n) out.push({ id: `${itemId}-hl`, page: 1, shape: "highlight", points: [[0.05, 0.1], [0.42, 0.1]], width: 18, author: who[0], version: "1.0" },
      { id: `${itemId}-ink`, page: 1, shape: "ink", points: [[0.55, 0.85], [0.65, 0.92], [0.78, 0.84]], color: "#e03131", width: 3, author: who[1], version: it?.version || null });
    return out;
  }
  async previewUrl(itemId) {
    const it = this.items.find((i) => i.id === itemId);
    if (it?._blob) return URL.createObjectURL(it._blob);
    const html = `<!doctype html><meta charset="utf-8"><body style="font:16px system-ui;padding:40px;color:#333">
      <h2>${it?.name}</h2><p>Vista previa simulada (modo demo).</p>
      <p>Versión ${it?.version} · ${it?.status || "Sin estado"} · Revisor: ${it?.reviewer || "—"}</p></body>`;
    return URL.createObjectURL(new Blob([html], { type: "text/html" }));
  }
  _fields(it) {
    if (!it.fields) {
      const tipos = { pdf: "Plano", docx: "Procedimiento", xlsx: "Informe" };
      const ext = it.name.split(".").pop().toLowerCase();
      const n = Number(it.id.slice(1));
      it.fields = it.isFolder ? {} : {
        Codigo: `ABS-PRY01-${["MEC", "ELE", "CIV"][n % 3]}-${ext === "pdf" ? "PL" : "DOC"}-${String(n).padStart(4, "0")}`,
        Title: it.name.replace(/\.[^.]+$/, ""), Revision: it.status === "Aprobado" ? String(Math.max(0, Math.floor(Number(it.version)) - 1)) : "A",
        Proyecto: "PRY01", Disciplina: ["Mecánica", "Eléctrica", "Civil"][n % 3], TipoDocumento: tipos[ext] || "Informe",
        Descripcion: DEMO_DESC[it.name] || "", MotivoRevision: "", Aprobador: it.status === "Aprobado" ? "jorge.diaz@abscontrol.cl" : "", Revisor: it.reviewer,
        FechaAprobacion: it.status === "Aprobado" ? it.modified : null,
      };
    }
    return it.fields;
  }
  _pub(i) {
    const f = this._fields(i);
    return { ...i, fields: f, code: f.Codigo || "", listItemId: i.isFolder ? null : i.id,
      description: f.Descripcion || "", revision: f.Revision || "",
      childCount: i.isFolder ? this._count(i.id) : null };
  }
  async personName(fields, col) { const v = fields[col]; return v?.LookupValue || ""; }
  async columnDefs() {
    return new Map([
      ["Proyecto", { choices: ["PRY01", "PRY02", "PRY03"] }],
      ["Disciplina", { choices: ["Mecánica", "Eléctrica", "Civil"] }],
      ["TipoDocumento", { choices: ["Plano", "Procedimiento", "Informe"] }],
      ["Descripcion", { choices: null, displayName: "Descripción" }],
    ]);
  }
  async setFieldsById(itemId, patch) { return this.updateFields({ id: itemId }, patch); }
  async rootItem() { return { id: this.rootId, webUrl: "#" }; }
  async updateFields(item, patch) {
    await new Promise((r) => setTimeout(r, 150));
    const it = this.items.find((i) => i.id === item.id);
    Object.assign(this._fields(it), patch);
    if ("Estado" in patch) it.status = patch.Estado;
    it.modified = new Date().toISOString(); it.modifiedBy = "Usuario Demo";
  }
  submitForReview(item) { return this.updateFields(item, { Estado: CONFIG.workflow.review }); }
  async rename(itemId, name) {
    const it = this.items.find((i) => i.id === itemId);
    if (this.items.some((i) => i !== it && i.parent === it.parent && i.name.toLowerCase() === name.toLowerCase()))
      throw new Error("ya existe un elemento con ese nombre");
    it.name = name;
  }
  async move(itemId, parentId) {
    const it = this.items.find((i) => i.id === itemId), parent = parentId || this.rootId || null;
    if (this.items.some((i) => i !== it && i.parent === parent && i.name.toLowerCase() === it.name.toLowerCase()))
      throw Object.assign(new Error("ya existe un elemento con ese nombre en la carpeta de destino"), { status: 409 });
    for (let p = parent; p; p = this.items.find((i) => i.id === p)?.parent)
      if (p === itemId) throw new Error("no se puede mover una carpeta dentro de sí misma");
    it.parent = parent;
    return this._pub(it);
  }
  async remove(itemId) {
    const kill = (id) => { this.items.filter((i) => i.parent === id).forEach((c) => kill(c.id)); this.items = this.items.filter((i) => i.id !== id); };
    kill(itemId);
  }
  async versions(itemId) {
    const it = this.items.find((i) => i.id === itemId);
    const [maj, min] = String(it?.version || "1.0").split(".").map(Number);
    const out = []; let t = new Date(it?.modified || Date.now()).getTime();
    const who = ["Ana Pérez", "Carlos Ruiz", "María López", "Jorge Díaz"];
    for (let M = maj, m = min, k = 0; M >= 1 && k < 6; k++) {
      out.push({ id: `${M}.${m}`, modified: new Date(t).toISOString(), size: Math.max(1000, (it?.size || 50000) - k * 4321),
        modifiedBy: k === 0 ? it?.modifiedBy : who[k % who.length] });
      t -= 3 * 864e5 * (k + 1);
      if (m > 0) m--; else { M--; m = 0; }
    }
    return out;
  }
  async versionBlob(itemId, versionId) {
    const it = this.items.find((i) => i.id === itemId);
    if (/\.pdf$/i.test(it?.name || "")) return new Blob([await pdfDemo(`${it.name} (v${versionId})`)], { type: "application/pdf" });
    return new Blob([`${it?.name} — versión ${versionId} (demo)\n`], { type: "text/plain" });
  }
  async versionBlobUrl(itemId, versionId) { return URL.createObjectURL(await this.versionBlob(itemId, versionId)); }
  async fileBlob(itemId) {
    const it = this.items.find((i) => i.id === itemId);
    if (!it?._blob && /\.pdf$/i.test(it?.name || "")) return new Blob([await pdfDemo(it.name)], { type: "application/pdf" });
    if (!it?._blob && it?._url) return (await fetch(it._url)).blob();
    return it?._blob || new Blob([`Archivo de demostración: ${it?.name}\n`], { type: "text/plain" });
  }
  async downloadUrl(itemId) { return URL.createObjectURL(await this.fileBlob(itemId)); }
}
