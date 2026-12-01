// Reglas ISO 9001 (cláusula 7.5) de la plataforma: código de documento, plantillas de carpetas y matriz de acceso.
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

// Formato antiguo expresado como segmentos: ABS-PROYECTO-DISC-TIPO-0001.
function legacySegments(k) {
  return [
    { clave: "empresa", tipo: "fijo", valor: k.empresa },
    { clave: "proyecto", etiqueta: "Proyecto", tipo: "texto", obligatorio: true, columna: "Proyecto", placeholder: "PROYECTO" },
    { clave: "disciplina", etiqueta: "Disciplina", tipo: "lista", obligatorio: true, columna: "Disciplina", opciones: k.disciplinas, placeholder: "DISC" },
    { clave: "tipo", etiqueta: "Tipo de documento", tipo: "lista", obligatorio: true, columna: "TipoDocumento", opciones: k.tipos, placeholder: "TIPO" },
    { clave: "correlativo", etiqueta: "Correlativo", tipo: "numero", obligatorio: true, digitos: k.digitos },
  ];
}

// Deja cada segmento con códigos en mayúsculas y texto (los WBS vienen como números).
function normSegments(list) {
  return list.map((sg) => ({
    ...sg,
    tipo: sg.tipo || (sg.opciones ? "lista" : "texto"),
    valor: sg.valor != null ? up(sg.valor) : undefined,
    opciones: sg.opciones ? sg.opciones.map((o) => ({ ...o, codigo: up(o.codigo), nombre: o.nombre || String(o.codigo) })) : undefined,
  }));
}

export function isoConfig(w = typeof window !== "undefined" ? window : {}) {
  const c = w.ABSOLUTE_ISO || {};
  const codigo = { ...ISO_DEFAULTS.codigo, ...(c.codigo || {}) };
  codigo.segmentos = normSegments(Array.isArray(codigo.segmentos) && codigo.segmentos.length ? codigo.segmentos : legacySegments(codigo));
  const corr = codigo.segmentos.find((sg) => sg.tipo === "numero");
  if (corr) codigo.digitos = corr.digitos || codigo.digitos;
  // disciplinas y tipos del formato activo (los usa el diálogo de revisión y los avisos).
  const seg = (k) => codigo.segmentos.find((sg) => sg.clave === k);
  if (seg("disciplina")?.opciones) codigo.disciplinas = seg("disciplina").opciones;
  if (seg("tipo")?.opciones) codigo.tipos = seg("tipo").opciones;
  codigo.revision = codigo.revision || null;
  // Plantillas de carpetas. Un /config/iso.js antiguo con sólo "estructura" queda como la plantilla GENERAL.
  let plantillas = Array.isArray(c.plantillas) && c.plantillas.length ? c.plantillas
    : [{ codigo: "GENERAL", nombre: "General", estructura: Array.isArray(c.estructura) ? c.estructura : ISO_DEFAULTS.estructura }];
  plantillas = plantillas.map((t) => normTemplate(t, "config"));
  const has = (k) => k && plantillas.some((t) => t.codigo === up(k));
  const porDefecto = has(c.plantillaPorDefecto) ? up(c.plantillaPorDefecto) : plantillas[0].codigo;
  const sinAsignar = has(c.plantillaSinAsignar) ? up(c.plantillaSinAsignar) : porDefecto;
  const cfg = {
    codigo,
    plantillas, plantillasBase: plantillas, plantillaPorDefecto: porDefecto, plantillaSinAsignar: sinAsignar,
    acceso: { ...ISO_DEFAULTS.acceso, ...(c.acceso || {}) },
  };
  cfg.estructura = findTemplate(cfg, sinAsignar).estructura;
  cfg.plantillaActiva = sinAsignar;
  return cfg;
}

// ---------- plantillas de carpetas por proyecto ----------
// Plantilla: { codigo, nombre, descripcion, estructura: [carpeta], porDefecto?, origen: "config" | "lista", id? }.
export function normTemplate(t, origen = t?.origen || "config") {
  return {
    ...t, origen,
    codigo: up(t?.codigo), nombre: String(t?.nombre || t?.codigo || "").trim(), descripcion: String(t?.descripcion || "").trim(),
    estructura: Array.isArray(t?.estructura) ? t.estructura : [],
  };
}

// Junta las plantillas de /config/iso.js con las guardadas por el administrador (lista PlantillasCarpetas).
// Una guardada con el mismo código reemplaza a la del archivo (queda "editada" y se puede restablecer).
// Devuelve un cfg nuevo con plantillas y plantillaPorDefecto al día (la guardada marcada porDefecto gana).
export function withStoredTemplates(cfg, stored = []) {
  const out = new Map(cfg.plantillasBase.map((t) => [t.codigo, t]));
  for (const t of stored || []) {
    const n = normTemplate(t, "lista");
    if (!n.codigo) continue;
    n.base = out.get(n.codigo)?.origen === "config" ? out.get(n.codigo) : out.get(n.codigo)?.base || null;
    out.set(n.codigo, n);
  }
  const plantillas = [...out.values()];
  const marked = plantillas.find((t) => t.origen === "lista" && t.porDefecto);
  return { ...cfg, plantillas, plantillaPorDefecto: marked ? marked.codigo : cfg.plantillaPorDefecto };
}

export function findTemplate(cfg, codigo) {
  const c = up(codigo);
  return cfg.plantillas.find((t) => t.codigo === c)
    || cfg.plantillas.find((t) => t.codigo === cfg.plantillaSinAsignar) || cfg.plantillas[0] || normTemplate({ codigo: "VACIA", estructura: [] });
}

// Plantilla de un proyecto: la que tiene asignada o, si no tiene (proyectos que ya existían), plantillaSinAsignar.
export const projectTemplateCode = (cfg, project) => {
  const c = up(project?.plantilla);
  return c && cfg.plantillas.some((t) => t.codigo === c) ? c : cfg.plantillaSinAsignar;
};

// "a;b" <-> ["a", "b"] (carpetas opcionales activadas en un proyecto, por ruta).
export const parseOptionals = (s) => (Array.isArray(s) ? s : String(s || "").split(";")).map((x) => String(x).trim()).filter(Boolean);
export const joinOptionals = (list) => parseOptionals(list).join(";");

// Carpetas opcionales de una estructura: [{ path, nombre, nota }].
export function optionalPaths(estructura) {
  const out = [];
  const walk = (nodes, prefix) => {
    for (const n of nodes || []) {
      const path = prefix ? `${prefix}/${n.nombre}` : n.nombre;
      if (n.opcional) out.push({ path, nombre: n.nombre, nota: n.nota || "" });
      walk(n.subcarpetas, path);
    }
  };
  walk(estructura, "");
  return out;
}

// Estructura que se crea en un proyecto: la plantilla sin las opcionales que el proyecto no activó.
export function resolveStructure(estructura, opcionales = []) {
  const on = new Set(parseOptionals(opcionales).map(norm));
  const walk = (nodes, prefix) => (nodes || []).flatMap((n) => {
    const path = prefix ? `${prefix}/${n.nombre}` : n.nombre;
    if (n.opcional && !on.has(norm(path))) return [];
    const { subcarpetas, ...rest } = n;
    return [subcarpetas?.length ? { ...rest, subcarpetas: walk(subcarpetas, path) } : rest];
  });
  return walk(estructura, "");
}

// Deja cfg apuntando a la estructura del proyecto (plantilla + opcionales activadas). Muta cfg y lo devuelve.
export function useProjectStructure(cfg, project) {
  const t = findTemplate(cfg, projectTemplateCode(cfg, project));
  cfg.plantillaActiva = t.codigo;
  cfg.estructura = resolveStructure(t.estructura, project?.opcionales);
  return cfg;
}

// Caracteres que SharePoint no admite en nombres de carpeta.
const BAD_CHARS = /["*:<>?/\\|#%]/;
const ACCESOS = ["normal", "restringida", "solo-lectura"];

// Problemas de una plantilla antes de guardarla: [mensaje]. Vacío = se puede guardar.
export function checkTemplate(t, cfg = null) {
  const errs = [];
  if (!/^[A-Z0-9_-]{2,20}$/.test(up(t?.codigo))) errs.push("El código de la plantilla debe tener de 2 a 20 letras o números, sin espacios.");
  if (!String(t?.nombre || "").trim()) errs.push("Falta el nombre de la plantilla.");
  if (!(t?.estructura || []).length) errs.push("La plantilla no tiene carpetas.");
  const accesos = cfg ? Object.keys(cfg.acceso) : ACCESOS;
  const walk = (nodes, prefix, depth) => {
    const seen = new Set();
    for (const n of nodes || []) {
      const name = String(n.nombre ?? "");
      const where = prefix ? ` (en "${prefix}")` : "";
      if (!name.trim()) { errs.push(`Hay una carpeta sin nombre${where}.`); continue; }
      if (name !== name.trim() || name.endsWith(".")) errs.push(`"${name}" no puede empezar o terminar con espacio ni terminar en punto.`);
      if (BAD_CHARS.test(name)) errs.push(`"${name}" tiene caracteres que SharePoint no admite (" * : < > ? / \\ | # %).`);
      if (seen.has(norm(name))) errs.push(`La carpeta "${name}" está repetida${where}.`);
      seen.add(norm(name));
      if (n.acceso && !accesos.includes(n.acceso)) errs.push(`"${name}": acceso "${n.acceso}" no existe.`);
      if (n.disciplina && !/^[A-Z0-9]{1,8}$/.test(up(n.disciplina))) errs.push(`"${name}": la disciplina debe ser un código (ej. AT).`);
      if (depth >= 5 && n.subcarpetas?.length) errs.push(`"${name}": máximo 5 niveles de carpetas.`);
      walk(n.subcarpetas, prefix ? `${prefix}/${name}` : name, depth + 1);
    }
  };
  walk(t?.estructura, "", 1);
  return [...new Set(errs)];
}

// Copia limpia de una estructura para guardar: sin campos vacíos ni desconocidos.
export function cleanStructure(nodes) {
  return (nodes || []).map((n) => {
    const o = { nombre: String(n.nombre || "").trim() };
    if (n.acceso && n.acceso !== "normal") o.acceso = n.acceso;
    if (n.disciplina) o.disciplina = up(n.disciplina);
    if (n.externo) o.externo = true;
    if (n.opcional) o.opcional = true;
    if (n.nota && String(n.nota).trim()) o.nota = String(n.nota).trim();
    if (n.subcarpetas?.length) o.subcarpetas = cleanStructure(n.subcarpetas);
    return o;
  });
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
// El código se arma con codigo.segmentos (en orden, unidos por el separador; el correlativo va al final).
export const segments = (cfg) => cfg.codigo.segmentos;
export const segment = (cfg, clave) => cfg.codigo.segmentos.find((sg) => sg.clave === clave);
const isNum = (sg) => sg.tipo === "numero";

// Admite { proyecto, fase, … } (claves de los segmentos) o el formato antiguo { project, discipline, docType }.
function valuesOf(parts = {}) {
  return { proyecto: parts.project, disciplina: parts.discipline, tipo: parts.docType, ...parts };
}

// Todo el código salvo el correlativo, o null si falta algún segmento.
export function codePrefix(cfg, parts) {
  const v = valuesOf(parts), out = [];
  for (const sg of segments(cfg)) {
    if (isNum(sg)) continue;
    const val = sg.tipo === "fijo" ? sg.valor : up(v[sg.clave]);
    if (!val) return null;
    out.push(val);
  }
  return out.join(cfg.codigo.separador);
}
export function buildCode(cfg, parts, number) {
  const prefix = codePrefix(cfg, parts);
  if (prefix == null) return null;
  const sg = segments(cfg).find(isNum);
  return sg ? prefix + cfg.codigo.separador + String(number).padStart(sg.digitos || cfg.codigo.digitos, "0") : prefix;
}

const segRe = (sg) => sg.tipo === "fijo" ? `(${reEsc(sg.valor)})` : isNum(sg) ? "(\\d+)" : "([A-Z0-9]+)";

// Busca un código al comienzo del nombre. Devuelve { code, values, project, discipline, docType, number, digits, title } o null.
// Admite cualquier texto después del código separado por espacio, "_" o " - ".
export function parseNameCode(cfg, name) {
  const k = cfg.codigo, segs = segments(cfg);
  const { base } = splitExt(name);
  const re = new RegExp(`^\\s*${segs.map(segRe).join(reEsc(k.separador))}(?=$|[\\s_]|\\s?-\\s)(.*)$`, "i");
  const m = re.exec(base);
  if (!m) return null;
  const values = {};
  let number = null, digits = 0;
  segs.forEach((sg, i) => {
    values[sg.clave] = up(m[i + 1]);
    if (isNum(sg)) { number = parseInt(m[i + 1], 10); digits = m[i + 1].length; }
  });
  return {
    code: segs.map((sg) => values[sg.clave]).join(k.separador), values,
    project: values.proyecto || null, discipline: values.disciplina || null, docType: values.tipo || null, number, digits,
    title: m[segs.length + 1].replace(/^[\s_-]+/, "").trim(),
  };
}

// ¿El nombre empieza con algo que parece un código pero no cumple el formato? (ej. "ABS-TOV-MEC-1" o "TO-FS-12")
export function looksLikeCode(cfg, name) {
  const { base } = splitExt(name);
  const first = segments(cfg)[0], sep = reEsc(cfg.codigo.separador);
  if (first?.tipo === "fijo") return new RegExp(`^\\s*${reEsc(first.valor)}${sep}`, "i").test(base);
  if (first?.opciones) return new RegExp(`^\\s*(${first.opciones.map((o) => reEsc(o.codigo)).join("|")})${sep}[A-Z0-9]+${sep}`, "i").test(base);
  return new RegExp(`^\\s*[A-Z0-9]+${sep}[A-Z0-9]+${sep}`, "i").test(base);
}

// Valor del segmento "proyecto" que corresponde a un proyecto de la plataforma (ej. TOVAKU -> TO), o null si no se sabe.
export function projectSegmentValue(cfg, projectCode) {
  const sg = segment(cfg, "proyecto");
  if (!sg || !projectCode) return null;
  const pc = up(projectCode);
  if (sg.opciones) {
    const o = sg.opciones.find((x) => (x.proyectos || []).map(up).includes(pc)) || sg.opciones.find((x) => x.codigo === pc);
    return o ? o.codigo : null;
  }
  return pc;
}

// Problemas de un juego de valores (pantalla de carga): { clave: "mensaje" } por cada casilla mal o vacía.
export function checkValues(cfg, values = {}) {
  const errs = {};
  for (const sg of segments(cfg)) {
    if (sg.tipo === "fijo") continue;
    const v = String(values[sg.clave] ?? "").trim().toUpperCase();
    if (!v) { if (sg.obligatorio !== false) errs[sg.clave] = "Obligatorio"; continue; }
    if (isNum(sg)) {
      const d = sg.digitos || cfg.codigo.digitos;
      if (!/^\d+$/.test(v) || parseInt(v, 10) < 1) errs[sg.clave] = "Solo números (desde 1)";
      else if (v.length > d) errs[sg.clave] = `Máximo ${d} dígitos`;
    } else if (sg.opciones && !sg.libre) {
      if (!sg.opciones.some((o) => o.codigo === v)) errs[sg.clave] = "No está en la lista";
    } else {
      const pat = sg.patron || "[A-Z0-9]+";
      if (!new RegExp(`^(?:${pat})$`).test(v)) errs[sg.clave] = "Solo letras y números, sin guiones ni espacios";
    }
  }
  return errs;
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
  const fmt = formatHint(cfg);
  if (!parsed) {
    if (!rules.externo) {
      issues.push(looksLikeCode(cfg, name)
        ? { kind: "codigo-invalido", msg: `El código del nombre no cumple el formato ${fmt}.` }
        : { kind: "sin-codigo", msg: `El nombre no empieza con un código de documento (${fmt}).` });
    }
  } else {
    const expected = projectSegmentValue(cfg, ctx.projectCode);
    if (expected && parsed.project && parsed.project !== expected) {
      issues.push({ kind: "proyecto", msg: `El código es del proyecto ${parsed.project}, pero la carpeta es del proyecto ${expected}.` });
    }
    const short = (l) => l.length > 12 ? l.slice(0, 12).map((x) => x.codigo).join(", ") + "…" : l.map((x) => x.codigo).join(", ");
    for (const sg of segments(cfg)) {
      const v = parsed.values[sg.clave];
      if (sg.opciones && !sg.libre && !sg.opciones.some((o) => o.codigo === v)) {
        const kind = sg.clave === "disciplina" ? "disciplina-desconocida" : sg.clave === "tipo" ? "tipo-desconocido" : "valor-desconocido";
        issues.push({ kind, msg: `${sg.etiqueta || sg.clave} ${v} no está en la lista (${short(sg.opciones)}).` });
      } else if ((sg.tipo === "texto" || sg.libre) && sg.patron && !new RegExp(`^(?:${sg.patron})$`).test(v)) {
        issues.push({ kind: "codigo-invalido", msg: `${sg.etiqueta || sg.clave} ${v} no cumple el formato.` });
      } else if (sg.clave === "disciplina" && rules.disciplina && rules.disciplina !== v) {
        issues.push({ kind: "disciplina", msg: `La carpeta es de ${rules.disciplina} y el código dice ${v}.` });
      }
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

// "TO-FS-XXXXXXXX-WBS-…-0000": cómo se ve el formato, para los mensajes.
export function formatHint(cfg) {
  const k = cfg.codigo;
  return segments(cfg).map((sg) => sg.tipo === "fijo" ? sg.valor : isNum(sg) ? "0".repeat(sg.digitos || k.digitos)
    : sg.formato ? up(sg.formato) : sg.placeholder || up(sg.clave)).join(k.separador);
}

// Siguiente correlativo libre para un prefijo, mirando nombres y columnas Codigo.
// taken = códigos ya reservados (otros archivos de la misma carga).
export function nextNumber(cfg, files, parts, taken = []) {
  const prefix = codePrefix(cfg, parts);
  if (prefix == null) return null;
  let max = 0;
  for (const c of taken) {
    if (!c || !up(c).startsWith(prefix + cfg.codigo.separador)) continue;
    const n = parseInt(up(c).slice(prefix.length + 1), 10);
    if (Number.isFinite(n)) max = Math.max(max, n);
  }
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

// Columnas que se completan al subir un archivo con código válido: Codigo y la columna de cada segmento.
export function codeFields(parsed, cfg = null) {
  if (!parsed) return {};
  const out = { Codigo: parsed.code };
  const segs = cfg ? segments(cfg) : null;
  if (segs) {
    for (const sg of segs) if (sg.columna && parsed.values?.[sg.clave]) out[sg.columna] = parsed.values[sg.clave];
  } else {
    Object.assign(out, { Proyecto: parsed.project, Disciplina: parsed.discipline, TipoDocumento: parsed.docType });
  }
  return out;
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
    if (kinds.has("codigo-invalido") || kinds.has("proyecto") || kinds.has("disciplina-desconocida") || kinds.has("tipo-desconocido") || kinds.has("valor-desconocido")) out.invalidos.push({ ...f, issues: r.issues });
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
