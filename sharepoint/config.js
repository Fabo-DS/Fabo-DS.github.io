// Configuración del explorador de biblioteca SharePoint.
// Todos los valores marcados [SUPUESTO] son conjeturas: ajústalos a tu tenant.
export const CONFIG = {
  // Respaldo: normalmente clientId/tenantId vienen de /config/auth.js
  // (window.ABSOLUTE_AUTH_CONFIG), compartido con la base de login /plataforma/.
  clientId: "00000000-0000-0000-0000-000000000000", // [SUPUESTO] reemplazar
  tenantId: "organizations",                        // [SUPUESTO] o el GUID del tenant

  // Sitio y biblioteca de SharePoint.
  siteHostname: "abscontrolcl.sharepoint.com",      // confirmado por el usuario
  sitePath: "/sites/Tovaku",                        // confirmado por el usuario
  libraryName: "Documentos compartidos",            // confirmado; acepta el nombre visible o el de la URL

  // Proyectos: normalmente vienen de /config/proyectos.js (window.ABSOLUTE_PROYECTOS),
  // compartido con el control documental. Esta lista es sólo respaldo.
  projects: [],
  // "Toda la biblioteca" en el selector de proyecto: true la muestra a los administradores.
  allowWholeLibrary: false, // sin "Toda la biblioteca" en el selector (sólo aparece si no hay proyectos)

  // Permisos delegados de Microsoft Graph.
  scopes: ["Files.ReadWrite.All", "Sites.ReadWrite.All"],

  // Nombres INTERNOS de las columnas de metadatos en la biblioteca.
  // Mira el nombre interno en Configuración de biblioteca > columna > URL (Field=...).
  columns: {
    version: "_UIVersionString", // columna estándar de SharePoint
    status: "Estado",            // [SUPUESTO] columna de opción
    reviewer: "Revisor",         // texto: correos separados por ";" (acordado con el flujo)
    // Descripción del documento: se usa la primera columna con valor. _ExtendedDescription es la
    // columna "Descripción" estándar de las bibliotecas modernas. [SUPUESTO] "Descripcion" propia.
    description: ["Descripcion", "_ExtendedDescription", "Description"],
  },

  // Propiedades del panel, según el diseño de control documental.
  // key = nombre INTERNO de la columna [SUPUESTO: sin tildes ni espacios].
  // editable = la llena el autor desde la app; el resto lo pone el flujo de Power Automate.
  properties: [
    { key: "Codigo", label: "Código", editable: true },
    { key: "Title", label: "Título", editable: true },
    { key: "Descripcion", label: "Descripción", editable: true, multiline: true },
    { key: "Revision", label: "Revisión", editable: false },
    { key: "Proyecto", label: "Proyecto", editable: true },
    { key: "Disciplina", label: "Disciplina", editable: true },
    { key: "TipoDocumento", label: "Tipo de documento", editable: true },
    { key: "Revisor", label: "Revisores (correos separados por ;)", editable: true },
    { key: "MotivoRevision", label: "Motivo de la revisión", editable: true, multiline: true },
    { key: "Aprobador", label: "Aprobador (correo)", editable: true },
    { key: "FechaAprobacion", label: "Fecha de aprobación", editable: false, date: true },
  ],
  codeColumn: "Codigo", // se muestra junto al nombre del archivo

  // Flujo: la web sólo pasa de Borrador a En revisión; Power Automate hace el resto.
  // Lista de historial del control documental (mismo nombre que control-documental/config.js).
  historyListName: "HistorialDocumental",
  workflow: { draft: "Borrador", review: "En revisión" },

  // Archivos por encima de este tamaño se suben en fragmentos (upload session).
  simpleUploadMaxBytes: 4 * 1024 * 1024,

  // Visor PDF con comentarios del proyecto. Los PDF muestran "Ver" y abren
  // <pdfViewerUrl>?drive=<driveId>&item=<itemId>. Vacío = sin enlace.
  pdfViewerUrl: "/visor-pdf/",

  // Lista de comentarios del visor PDF (para el contador por archivo).
  comments: {
    listName: "ComentariosPDF", // acordado con el hilo del visor
    docIdColumn: "DocumentoId", // nombre interno; valor "sp:<driveId>:<itemId>"
  },
};
