// Plantillas de carpetas ISO editadas por el administrador.
//
// Las plantillas de fábrica están en /config/iso.js (plantillas). Lo que el administrador edita o crea desde
// el panel ✓ ISO › "Editar plantillas" se guarda en la lista "PlantillasCarpetas" del sitio de administración
// (/config/sitio-admin.js), una fila por plantilla:
//   Title        nombre de la plantilla
//   Codigo       código corto (AEI, GENERAL…). Si coincide con una de /config/iso.js, la reemplaza.
//   Estructura   JSON { descripcion, porDefecto, estructura: [carpetas] } (texto de varias líneas)
//
// Parte pura (se prueba con node --test sharepoint/tests/plantillas.test.mjs): templateFromFields, templateToFields.
// Parte SharePoint: TemplateStore. Demo: MockTemplateStore.
import { SpList, adminSiteConfig } from "./roles.js";
import { cleanStructure, normTemplate } from "./iso.js";

export const LISTA_PLANTILLAS = "PlantillasCarpetas";
export const COLS = ["Codigo", "Estructura"];
export const MULTILINEA = ["Estructura"];

// Fila de la lista -> plantilla. Devuelve null si el JSON no se puede leer (se ignora y se avisa en consola).
export function templateFromFields(fields = {}, id = null) {
  let data;
  try { data = JSON.parse(fields.Estructura || "{}"); } catch { return null; }
  const estructura = Array.isArray(data) ? data : data.estructura;
  if (!Array.isArray(estructura)) return null;
  return { ...normTemplate({ codigo: fields.Codigo, nombre: fields.Title, descripcion: data.descripcion, estructura }, "lista"),
    porDefecto: !!data.porDefecto, id };
}

// Plantilla -> columnas de la lista.
export function templateToFields(t) {
  return {
    Title: String(t.nombre || "").trim(),
    Codigo: String(t.codigo || "").trim().toUpperCase(),
    Estructura: JSON.stringify({ descripcion: t.descripcion || "", porDefecto: !!t.porDefecto, estructura: cleanStructure(t.estructura) }),
  };
}

export class TemplateStore {
  constructor(graph, cfg = adminSiteConfig()) {
    this.list = new SpList(graph, cfg.hostname, cfg.sitio, LISTA_PLANTILLAS, COLS, MULTILINEA);
    this.location = `${cfg.hostname}${cfg.sitio} › ${LISTA_PLANTILLAS}`;
    this.status = "unknown"; this.error = null;
  }

  // Plantillas guardadas. Si la lista no existe devuelve [] (se usan las de /config/iso.js).
  async load() {
    try {
      const rows = await this.list.items((it) => templateFromFields(it.fields, it.id) || (console.warn("Plantilla ilegible en la lista", it.fields?.Codigo), null));
      this.status = this.list.status === "missing" ? "missing" : "ok";
      return rows.filter(Boolean);
    } catch (e) {
      this.status = "error"; this.error = e.message;
      return [];
    }
  }

  // Crea o actualiza la plantilla (por código). Si queda como porDefecto, se la quita a las demás guardadas.
  // all = plantillas guardadas actuales (de load()).
  async save(t, all = []) {
    await this.list.create();
    const fields = templateToFields(t);
    const prev = all.find((x) => x.origen === "lista" && x.codigo === fields.Codigo && x.id);
    let id = prev?.id;
    if (id) await this.list.patch(id, fields);
    else id = (await this.list.add(fields)).id;
    if (t.porDefecto) {
      for (const o of all) if (o.origen === "lista" && o.id && o.id !== id && o.porDefecto) await this.list.patch(o.id, templateToFields({ ...o, porDefecto: false }));
    }
    this.status = "ok";
    return { ...templateFromFields(fields, id) };
  }

  // Borra la plantilla guardada (si era una de /config/iso.js, vuelve la de fábrica).
  async remove(id) { await this.list.remove(id); }
}

// Demo: plantillas en memoria.
export class MockTemplateStore {
  constructor() { this.rows = []; this.n = 0; this.status = "ok"; this.location = "Demo › PlantillasCarpetas"; }
  async load() { return this.rows.map((r) => templateFromFields(r.fields, r.id)); }
  async save(t, all = []) {
    const fields = templateToFields(t);
    let row = this.rows.find((r) => r.fields.Codigo === fields.Codigo);
    if (row) row.fields = fields; else this.rows.push(row = { id: "t" + ++this.n, fields });
    if (t.porDefecto) for (const r of this.rows) if (r !== row) r.fields = templateToFields({ ...templateFromFields(r.fields), porDefecto: false });
    return templateFromFields(fields, row.id);
  }
  async remove(id) { this.rows = this.rows.filter((r) => r.id !== id); }
}
