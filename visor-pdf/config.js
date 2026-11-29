// Configuración del visor. Si clientId queda vacío, el visor funciona en
// "modo local": los comentarios se guardan solo en este navegador.
// SUPUESTO: estos valores son ejemplos; hay que reemplazarlos por los reales
// de Absolute (registro de app en Entra ID y sitio de SharePoint).
window.VISOR_CONFIG = {
  // Registro de aplicación en Microsoft Entra ID (tipo SPA).
  clientId: "",                       // p. ej. "00000000-0000-0000-0000-000000000000"
  tenantId: "organizations",          // o el GUID / dominio del tenant
  redirectUri: window.location.origin + window.location.pathname,

  // Sitio de SharePoint donde viven los documentos y la lista de comentarios.
  siteHostname: "abscontrolcl.sharepoint.com", // confirmado por Fabian
  sitePath: "/sites/Tovaku",                 // confirmado por Fabian ("" = sitio raíz)
  // Biblioteca de documentos de la que se listan los PDF ("" = biblioteca por defecto).
  // "" usa la biblioteca por defecto del sitio ("Documentos compartidos").
  libraryName: "",
  // Carpeta donde empieza el explorador de PDF ("" = raíz de la biblioteca).
  startFolder: "1.- PROYECTO",
  // Lista donde se guardan los comentarios (se puede crear desde el visor).
  commentsListName: "ComentariosPDF",
};
