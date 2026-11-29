/*
 * Configuración compartida de Microsoft Entra ID para todas las páginas del sitio
 * (/plataforma/, /sharepoint/, etc.). Se carga como script clásico:
 *   <script src="/config/auth.js"></script>
 *
 * El Client ID y el Tenant ID NO son secretos: identifican la app pública (SPA).
 * Nunca pongas aquí un "client secret".
 *
 * Rellena estos valores tras registrar la app (ver docs/REGISTRO-ENTRA-ID.md).
 */
window.ABSOLUTE_AUTH_CONFIG = {
  // Application (client) ID de la app registrada en Entra ID
  clientId: "",
  // Directory (tenant) ID de la organización Absolute
  tenantId: "",
  // Normalmente no hace falta tocarlo: se calcula a partir de tenantId
  authority: "",
};
