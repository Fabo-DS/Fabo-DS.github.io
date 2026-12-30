/*
 * Documentos compartidos con clientes (Gestión documental › ⋮ › Compartir con cliente).
 * Se carga como script clásico:  <script src="/config/compartidos.js"></script>
 *
 * Pedido de Fabian (2026-12-30): el cliente ve y descarga la última versión, sólo lectura, máximo 3 semanas,
 * sin enlaces que se puedan vulnerar.
 *
 * Regla de CLAUDE.md: lo que ven los clientes va en un sitio PROPIO, nunca en Tovaku ni en Administración.
 * Por eso no se comparte el documento original: se comparte una COPIA guardada en este sitio, y así los sitios
 * de los proyectos pueden seguir con el uso compartido externo apagado. La copia tampoco lleva el historial de
 * versiones del original (en SharePoint, quien puede leer un archivo puede ver sus versiones anteriores).
 *
 * El registro (quién compartió qué, con quién y hasta cuándo) es la lista DocumentosCompartidos del sitio de
 * administración (/config/sitio-admin.js). El enlace NO se guarda en ninguna parte.
 */
window.ABSOLUTE_COMPARTIDOS = {
  hostname: "abscontrolcl.sharepoint.com",
  // Sitio de SharePoint sólo para estas copias. Hay que crearlo una vez (ver sharepoint/README.md).
  sitio: "/sites/DocumentosClientes",
  lista: "DocumentosCompartidos",
  // Días que se pueden elegir. Nunca más de 21: el tope está fijo en sharepoint/compartir.js.
  dias: [3, 7, 14, 21],
  diasPorDefecto: 7,
};
