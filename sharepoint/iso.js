// Reglas ISO 9001 (cláusula 7.5) de la plataforma: código de documento, carpetas estándar y matriz de acceso.
//
// Sólo lógica pura (sin red ni DOM); se prueba con `node --test sharepoint/tests/iso.test.mjs`.
// La configuración vive en /config/iso.js (window.ABSOLUTE_ISO); ISO_DEFAULTS es el respaldo.
//
// Lo importan el explorador y el control documental:  import { ... } from "/sharepoint/iso.js";

export const ISO_DEFAULTS = {
  codigo: {
    empresa: "ABS", separador: "-", digitos: 4, modo: "avisar",
    disciplinas: [
      { codigo: "GES", nombre: "Gestión" }, { codigo: "MEC", nombre: "Mecánica" }, { codigo: "ELE", nombre: "Eléctrica" },
      { codigo: "CIV", nombre: "Civil" }, { codigo: "INS", nombre: "Instrumentación" }, { codigo: "CAL", nombre: "Calidad" },
    ],
    tipos: [
      { codigo: "PL", nombre: "Plano" }, { codigo: "PR", nombre: "Procedimiento" }, { codigo: "IN", nombre: "Informe" },
      { codigo: "ET", nombre: "Especificación técnica" }, { codigo: "MC", nombre: "Memoria de cálculo" },
      { codigo: "RG", nombre: "Registro" }, { codigo: "AC", nombre: "Acta" }, { codigo: "CT", nombre: "Carta" },
      { codigo: "TR", nombre: "Transmittal" },
    ],
    senalesCopia: ["\\bcopia\\b", "\\bcopy( of)?\\b", "\\(\\d+\\)", "\\bfinal\\b", "\\bv\\d+\\b", "\\bver(si[oó]n)?\\s?\\d+\\b",
      "\\brev\\.?\\s?[A-Z0-9]\\b", "\\bR\\d\\b", "\\bnuevo\\b", "\\bold\\b", "\\bborrador\\b"],
    ignorar: ["tmp", "lnk", "ini", "db"],
  },
  estructura: [],
  acceso: {
    normal: { "Visita": "Leer", "Ingeniero": "Colaborar sin eliminar", "Jefe de proyecto": "Editar", "Administrador": "Control total" },
    restringida: { "Visita": null, "Ingeniero": null, "Jefe de proyecto": "Editar", "Administrador": "Control total" },
    "solo-lectura": { "Visita": "Leer", "Ingeniero": "Leer", "Jefe de proyecto": "Editar", "Administrador": "Control total" },
  },
};

export function isoConfig(w = typeof window !== "undefined" ? window : {}) {
  const c = w.ABSOLUTE_ISO || {};
  return {
    codigo: { ...ISO_DEFAULTS.codigo, ...(c.codigo || {}) },
    estructura: Array.isArray(c.estructura) ? c.estructura : ISO_DEFAULTS.estructura,
    acceso: { ...ISO_DEFAULTS.acceso, ...(c.acceso || {}) },
  };
}

// Problemas que bloquean la subida cuando codigo.modo = "bloquear".
export const BLOCKING = new Set(["sin-codigo", "codigo-invalido", "proyecto", "duplicado"]);

const reEsc = (s) => String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
const up = (s) => String(s || "").trim().toUpperCase();
export const splitExt = (name) => {
  const m = /^(.*?)(\.[^./]{1,8})?$/.exec(String(name || ""));
  return { base: m[1], ext: (m[2] || "").slice(1).toLowerCase() };
};

// ---------- código ----------
export function codePrefix(cfg, { project, discipline, docType }) {
  const k = cfg.codigo;
  return [k.empresa, up(project), up(discipline), up(docType)].join(k.separador);
}
export function buildCode(cfg, parts, number) {
  return codePrefix(cfg, parts) + cfg.codigo.separador + String(number).padStart(cfg.codigo.digitos, "0");
}

// Busca un código al comienzo del nombre. Devuelve { code, project, discipline, docType, number, title } o null.
// Admite cualquier texto después del código separado por espacio, "_" o " - ".
export function parseNameCode(cfg, name) {
  const k = cfg.codigo, sep = reEsc(k.separador);
  const { base } = splitExt(name);
  const re = new RegExp(`^\\s*(${reEsc(k.empresa)})${sep}([A-Z0-9]+)${sep}([A-Z0-9]+)${sep}([A-Z0-9]+)${sep}(\\d+)(?=$|[\\s_]|\\s?-\\s)(.*)$`, "i");
  const m = re.exec(base);
  if (!m) return null;
  return {
    code: [m[1], m[2], m[3], m[4], m[5]].map(up).join(k.separador),
    project: up(m[2]), discipline: up(m[3]), docType: up(m[4]), number: parseInt(m[5], 10), digits: m[5].length,
    title: m[6].replace(/^[\s_-]+/, "").trim(),
  };
}

// ¿El nombre empieza con algo que parece un código pero no cumple el formato? (ej. "ABS-TOV-MEC-1")
export function looksLikeCode(cfg, name) {
  const { base } = splitExt(name);
  return new RegExp(`^\\s*${reEsc(cfg.codigo.empresa)}${reEsc(cfg.codigo.separador)}`, "i").test(base);
}

export function copySignals(cfg, name) {
  const p = parseNameCode(cfg, name);
  const text = p ? p.title : splitExt(name).base;
  const hits = [];
  for (const src of cfg.codigo.senalesCopia || []) {
    let re;
    try { re = new RegExp(src, "i"); } catch { continue; }
    const m = re.exec(text);
    if (m) hits.push(m[0].trim());
  }
  return [...new Set(hits)];
}

// ---------- carpetas ----------
const norm = (s) => String(s || "").trim().toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");

// Recorre la plantilla siguiendo la ruta (relativa a la carpeta del proyecto) y devuelve las reglas que aplican:
// { disciplina, acceso, externo, nodes: [plantilla en cada nivel] }. Lo más profundo gana.
export function folderRules(cfg, relPath) {
  const parts = String(relPath || "").split("/").filter(Boolean);
  let level = cfg.estructura || [];
  const out = { disciplina: null, acceso: "normal", externo: false, nodes: [] };
  for (const part of parts) {
    const node = level.find((n) => norm(n.nombre) === norm(part));
    if (!node) break;
    out.nodes.push(node);
    if (node.disciplina) out.disciplina = up(node.disciplina);
    if (node.acceso) out.acceso = node.acceso;
    if (node.externo) out.externo = true;
    level = node.subcarpetas || [];
  }
  return out;
}

// Lista plana de la plantilla: [{ path: "01 Ingeniería/MEC Mecánica", acceso, disciplina, externo }].
export function templatePaths(cfg) {
  const out = [];
  const walk = (nodes, prefix, inherited) => {
    for (const n of nodes || []) {
      const path = prefix ? `${prefix}/${n.nombre}` : n.nombre;
      const acceso = n.acceso || inherited.acceso;
      out.push({ path, acceso, disciplina: n.disciplina ? up(n.disciplina) : inherited.disciplina, externo: !!(n.externo || inherited.externo) });
      walk(n.subcarpetas, path, { acceso, disciplina: n.disciplina ? up(n.disciplina) : inherited.disciplina, externo: !!(n.externo || inherited.externo) });
    }
  };
  walk(cfg.estructura, "", { acceso: "normal", disciplina: null, externo: false });
  return out;
}

// Carpetas de la plantilla que faltan. existing = rutas relativas que ya hay (sin distinguir mayúsculas ni tildes).
// Devuelve las rutas en orden (padres antes que hijos).
export function missingFolders(cfg, existing) {
  const have = new Set((existing || []).map(norm));
  return templatePaths(cfg).map((t) => t.path).filter((p) => !have.has(norm(p)));
}

// Nivel de permiso de cada rol en una carpeta: { "Visita": "Leer" | null, ... }.
export function accessFor(cfg, relPath) {
  const r = folderRules(cfg, relPath);
  return cfg.acceso[r.acceso] || cfg.acceso.normal;
}

// ---------- validación de un archivo ----------
// ctx = { projectCode, folderPath (relativa al proyecto), others: [{ id, name, code?, parentPath }] (otros archivos del proyecto), selfId? }
// Devuelve { parsed, issues: [{ kind, msg, ref? }], blocking }.
export function checkFile(cfg, name, ctx = {}) {
  const k = cfg.codigo;
  const { ext } = splitExt(name);
  const issues = [];
  if ((k.ignorar || []).includes(ext)) return { parsed: null, issues, blocking: false };
  const rules = folderRules(cfg, ctx.folderPath);
  const parsed = parseNameCode(cfg, name);
  const fmt = `${k.empresa}${k.separador}PROYECTO${k.separador}DISC${k.separador}TIPO${k.separador}${"0".repeat(k.digitos)}`;
  if (!parsed) {
    if (!rules.externo) {
      issues.push(looksLikeCode(cfg, name)
        ? { kind: "codigo-invalido", msg: `El código del nombre no cumple el formato ${fmt}.` }
        : { kind: "sin-codigo", msg: `El nombre no empieza con un código de documento (${fmt}).` });
    }
  } else {
    if (ctx.projectCode && parsed.project !== up(ctx.projectCode)) {
      issues.push({ kind: "proyecto", msg: `El código es del proyecto ${parsed.project}, pero la carpeta es del proyecto ${up(ctx.projectCode)}.` });
    }
    if (!k.disciplinas.some((d) => up(d.codigo) === parsed.discipline)) {
      issues.push({ kind: "disciplina-desconocida", msg: `La disciplina ${parsed.discipline} no está en la lista (${k.disciplinas.map((d) => d.codigo).join(", ")}).` });
    } else if (rules.disciplina && rules.disciplina !== parsed.discipline) {
      issues.push({ kind: "disciplina", msg: `La carpeta es de ${rules.disciplina} y el código dice ${parsed.discipline}.` });
    }
    if (!k.tipos.some((t) => up(t.codigo) === parsed.docType)) {
      issues.push({ kind: "tipo-desconocido", msg: `El tipo ${parsed.docType} no está en la lista (${k.tipos.map((t) => t.codigo).join(", ")}).` });
    }
    if (parsed.digits !== k.digitos) {
      issues.push({ kind: "codigo-invalido", msg: `El correlativo debe tener ${k.digitos} dígitos (${String(parsed.number).padStart(k.digitos, "0")}).` });
    }
    const dup = (ctx.others || []).find((o) => o.id !== ctx.selfId && !o.isFolder &&
      (up(o.code) === parsed.code || parseNameCode(cfg, o.name)?.code === parsed.code));
    if (dup) {
      const where = dup.parentPath ? ` en "${dup.parentPath}"` : "";
      issues.push({ kind: "duplicado", msg: `El código ${parsed.code} ya lo usa "${dup.name}"${where}. Si es el mismo documento, súbelo como versión nueva.`, ref: dup });
    }
  }
  const signals = copySignals(cfg, name);
  if (signals.length) {
    issues.push({ kind: "copia", msg: `El nombre parece de una copia o versión suelta ("${signals.join('", "')}"). La revisión se registra en la columna Revisión y en el historial, no en el nombre.` });
  }
  const blocking = k.modo === "bloquear" && issues.some((i) => BLOCKING.has(i.kind));
  return { parsed, issues, blocking };
}

// Siguiente correlativo libre para un prefijo, mirando nombres y columnas Codigo.
export function nextNumber(cfg, files, parts) {
  const prefix = codePrefix(cfg, parts);
  let max = 0;
  for (const f of files || []) {
    for (const c of [parseNameCode(cfg, f.name)?.code, up(f.code)]) {
      if (!c || !c.startsWith(prefix + cfg.codigo.separador)) continue;
      const n = parseInt(c.slice(prefix.length + 1), 10);
      if (Number.isFinite(n)) max = Math.max(max, n);
    }
  }
  return max + 1;
}

// Pone (o reemplaza) el código al inicio del nombre, conservando el resto y la extensión.
export function withCode(cfg, name, code) {
  const { base, ext } = splitExt(name);
  const p = parseNameCode(cfg, name);
  const rest = (p ? p.title : base).trim();
  return `${code}${rest ? " " + rest : ""}${ext ? "." + ext : ""}`;
}

// Columnas que se completan al subir un archivo con código válido.
export function codeFields(parsed) {
  if (!parsed) return {};
  return { Codigo: parsed.code, Proyecto: parsed.project, Disciplina: parsed.discipline, TipoDocumento: parsed.docType };
}

// ---------- informe del proyecto ----------
// files = [{ id, name, code?, parentPath }] de todo el proyecto (parentPath relativa).
// Devuelve { total, ok, sinCodigo: [], invalidos: [], duplicados: [[f, f…]], copias: [], fueraDeCarpeta: [] }.
export function reviewReport(cfg, files, projectCode) {
  const out = { total: 0, ok: 0, sinCodigo: [], invalidos: [], duplicados: [], copias: [], fueraDeCarpeta: [] };
  const byCode = new Map();
  for (const f of files || []) {
    if (f.isFolder) continue;
    if ((cfg.codigo.ignorar || []).includes(splitExt(f.name).ext)) continue;
    out.total++;
    const r = checkFile(cfg, f.name, { projectCode, folderPath: f.parentPath });
    const kinds = new Set(r.issues.map((i) => i.kind));
    if (kinds.has("sin-codigo")) out.sinCodigo.push({ ...f, issues: r.issues });
    if (kinds.has("codigo-invalido") || kinds.has("proyecto") || kinds.has("disciplina-desconocida") || kinds.has("tipo-desconocido")) out.invalidos.push({ ...f, issues: r.issues });
    if (kinds.has("disciplina")) out.fueraDeCarpeta.push({ ...f, issues: r.issues });
    if (kinds.has("copia")) out.copias.push({ ...f, issues: r.issues });
    if (r.parsed) {
      if (!byCode.has(r.parsed.code)) byCode.set(r.parsed.code, []);
      byCode.get(r.parsed.code).push(f);
    }
    if (!r.issues.length) out.ok++;
  }
  for (const [code, list] of byCode) if (list.length > 1) out.duplicados.push({ code, files: list });
  out.ok -= out.duplicados.reduce((n, d) => n + d.files.filter((f) => !checkFile(cfg, f.name, { projectCode, folderPath: f.parentPath }).issues.length).length, 0);
  return out;
}
