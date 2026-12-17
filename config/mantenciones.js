/*
 * Mantenciones para clientes (/mantenciones/): bitácora técnica e informes mensuales de los servicios de mantención
 * de sistemas de control (PLC, HMI, comunicaciones). Se carga como script clásico:
 *   <script src="/config/mantenciones.js"></script>
 *
 * Pedido de Ignacio (2026-12-15): un módulo de SÓLO CONSULTA al que entran los clientes para buscar temas técnicos,
 * ver en qué mes se trataron y abrir el informe mensual en PDF.
 *
 * Dónde se guarda (regla de CLAUDE.md): en un sitio de SharePoint PROPIO, distinto de Tovaku y de Administración,
 * porque a este sitio entran personas de fuera (invitados del cliente). Aquí no van montos ni datos internos.
 * Cada sitio de la lista "sitios" tiene:
 *   ContratosMantencion   contrato, cliente, servicio y planta
 *   BitacoraMantencion    un registro por mes: N° de informe, palabras clave, trabajos realizados por área y el PDF
 *   Biblioteca del sitio  carpeta "Informes de mantención/<contrato>/" con los PDF
 *
 * Un cliente ve lo que SharePoint le deja leer: se le invita sólo al sitio de su contrato (Lectura). Para que un
 * cliente no vea a otro, cada cliente va en su propio sitio: crea el sitio, agrégalo aquí y sus contratos aparecen
 * en el módulo para el equipo de Absolute (que tiene acceso a todos).
 */
window.ABSOLUTE_MANTENCIONES = {
  hostname: "abscontrolcl.sharepoint.com",
  // Sitios con contratos de mantención (uno por cliente). El primero es donde se crean los contratos nuevos;
  // al crear un contrato se elige el sitio. /sites/Mantenciones es el de PUCOBRE (2026-12-17).
  sitios: ["/sites/Mantenciones", "/sites/MantencionesOxiquim"],
  listas: { contratos: "ContratosMantencion", bitacora: "BitacoraMantencion" },
  carpeta: "Informes de mantención",
};
