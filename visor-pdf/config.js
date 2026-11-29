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
  sitePath: "",                              // SUPUESTO: sitio raíz ("" ). Ej.: "/sites/Documentacion"
  // Biblioteca de documentos de la que se listan los PDF ("" = biblioteca por defecto).
  libraryName: "",
  // Lista donde se guardan los comentarios (se puede crear desde el visor).
  commentsListName: "ComentariosPDF",
};
