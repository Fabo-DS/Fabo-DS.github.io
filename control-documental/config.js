// Configuración del módulo de control documental.
// Todo lo marcado [SUPUESTO] es una conjetura: ajústalo a tu tenant y a tu norma interna.
export const CONFIG = {
  // Respaldo: normalmente clientId/tenantId vienen de /config/auth.js
  // (window.ABSOLUTE_AUTH_CONFIG), compartido con /plataforma/, /sharepoint/ y /visor-pdf/.
  clientId: "",              // vacío = sólo funciona el modo demo
  tenantId: "organizations", // [SUPUESTO] o el GUID del tenant

  // Sitio y biblioteca de SharePoint (diseño: biblioteca "Documentos controlados").
  // Confirmado por Fabian (2026-11-29): sitio Tovaku, biblioteca "Documentos compartidos".
  // Es el valor por defecto; cada proyecto puede indicar su propio sitio/biblioteca en /config/proyectos.js.
  siteHostname: "abscontrolcl.sharepoint.com",
  sitePath: "/sites/Tovaku",               // "" = sitio raíz
  libraryName: "Documentos compartidos",   // en Graph suele llamarse "Documentos"; se aceptan ambos
  historyListName: "HistorialDocumental",  // [SUPUESTO] lista para el historial de acciones

  scopes: ["Files.ReadWrite.All", "Sites.ReadWrite.All"],

  // Nombres INTERNOS de las columnas (Configuración de biblioteca > columna > URL "Field=").
  columns: {
    code: "Codigo",              // texto, único e indexado
    title: "Title",              // columna estándar Título
    revision: "Revision",        // texto: 0, 1, 2… (o A, B…)
    status: "Estado",            // elección
    project: "Proyecto",         // elección
    discipline: "Disciplina",    // elección
    docType: "TipoDocumento",    // elección
    // [SUPUESTO] Revisores y Aprobador como TEXTO con correos separados por ";".
    // Es lo que espera la acción "Iniciar y esperar una aprobación" de Power Automate y
    // evita resolver ids de persona desde una página estática. Si prefieres columnas de
    // tipo Persona, la app las seguirá leyendo pero no podrá escribirlas.
    reviewers: "Revisor",     // mismo nombre interno que usa el explorador
    approver: "Aprobador",
    approvedOn: "FechaAprobacion", // fecha
    reason: "MotivoRevision",      // texto multilínea
    version: "_UIVersionString",   // estándar de SharePoint (sólo lectura)
  },

  // Valores de la columna Estado, en el orden del flujo.
  statuses: ["Borrador", "En revisión", "Aprobado", "Obsoleto"],

  // Quién aprueba:
  //  "app"           → los botones Aceptar/Rechazar de esta página cambian el Estado (v1, sin flujo).
  //  "powerAutomate" → la página sólo pide la revisión; el flujo envía las aprobaciones por
  //                    Teams/correo y escribe el resultado. Los botones se ocultan.
  approvalMode: "app",

  // ---- Codificación ------------------------------------------------------------
  // Formato: {empresa}-{proyecto}-{disciplina}-{tipo}-{número}  →  ABS-PRY01-MEC-PL-0001
  // [SUPUESTO] Basado en el ejemplo del documento de diseño; falta la regla real de Absolute.
  coding: {
    company: "ABS",
    separator: "-",
    numberDigits: 4,
    // Lista única de proyectos: si existe /config/proyectos.js (window.ABSOLUTE_PROYECTOS,
    // compartido con el explorador) se usa esa; si no, esta de respaldo.
    // folder = carpeta del proyecto dentro de la biblioteca; ahí se suben sus documentos.
    projects: sharedProjects() || [
      // Carpeta confirmada por Fabian; el código "PROYECTO" es un [SUPUESTO].
      { code: "PROYECTO", name: "1.- PROYECTO", folder: "1.- PROYECTO", site: "/sites/Tovaku", library: "Documentos compartidos" },
    ],
    disciplines: [
      { code: "MEC", name: "Mecánica" },
      { code: "ELE", name: "Eléctrica" },
      { code: "CIV", name: "Civil" },
      { code: "INS", name: "Instrumentación" },
      { code: "CAL", name: "Calidad" },
    ],
    types: [
      { code: "PL", name: "Plano" },
      { code: "PR", name: "Procedimiento" },
      { code: "IN", name: "Informe" },
      { code: "ET", name: "Especificación técnica" },
      { code: "MC", name: "Memoria de cálculo" },
    ],
  },

  // Revisión: "numerica" (0, 1, 2…) o "letras" (A, B, C…). [SUPUESTO] pregunta abierta del diseño.
  revisionScheme: "numerica",

  // Enlaces a los otros módulos del sitio.
  pdfViewerUrl: "/visor-pdf/",       // ?drive=<driveId>&item=<itemId>
  explorerUrl: "/sharepoint/explorador.html",
};

// El formato del código, las disciplinas y los tipos los manda /config/iso.js (window.ABSOLUTE_ISO.codigo),
// compartido con el explorador, que valida los nombres de archivo con las mismas reglas.
const ISO = globalThis.ABSOLUTE_ISO?.codigo;
if (ISO) {
  const c = CONFIG.coding;
  if (ISO.empresa) c.company = ISO.empresa;
  if (ISO.separador) c.separator = ISO.separador;
  if (ISO.digitos) c.numberDigits = ISO.digitos;
  const map = (l) => l.map((x) => ({ code: String(x.codigo).toUpperCase(), name: x.nombre || x.codigo }));
  if (Array.isArray(ISO.disciplinas) && ISO.disciplinas.length) c.disciplines = map(ISO.disciplinas);
  if (Array.isArray(ISO.tipos) && ISO.tipos.length) c.types = map(ISO.tipos);
}

// window.ABSOLUTE_PROYECTOS = [{ codigo, nombre, carpeta, sitio?, biblioteca? }] (/config/proyectos.js)
function sharedProjects() {
  const list = globalThis.ABSOLUTE_PROYECTOS;
  if (!Array.isArray(list) || !list.length) return null;
  return list.filter((p) => p && p.codigo).map((p) => ({
    code: String(p.codigo).toUpperCase(), name: p.nombre || p.codigo, folder: p.carpeta || "",
    site: p.sitio || "", library: p.biblioteca || "",
  }));
}
