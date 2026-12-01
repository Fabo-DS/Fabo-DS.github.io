/*
 * Sitio SharePoint de FINANZAS: el más privado del tenant.
 * Se carga como script clásico:
 *   <script src="/config/sitio-finanzas.js"></script>
 *
 * REGLA DEL PROYECTO (Fabian, 2026-12-01): toda lista o dato NUEVO sobre presupuesto, dinero, costos, precios,
 * gastos, utilidad, facturas o finanzas en general se crea en este sitio. Nunca en:
 *   /sites/Tovaku          documentos de proyectos; entra mucha gente (público interno)
 *   /sites/Administracion  usuarios, roles, proyectos y métricas (/config/sitio-admin.js)
 * Ver CLAUDE.md y CONTRIBUTING.md.
 *
 * Las listas con montos que ya existían antes de la regla (Cotizaciones, PlantillasCotizacion, CentrosCosto y
 * GastosCC, en /sites/Cotizaciones, ver /config/cotizaciones.js) siguen donde están hasta que Fabian decida
 * moverlas. No mover datos sin su confirmación.
 */
window.ABSOLUTE_SITIO_FINANZAS = {
  hostname: "abscontrolcl.sharepoint.com",
  // [PENDIENTE] ruta del sitio de Finanzas, p. ej. "/sites/Finanzas". Mientras sea null, el código que
  // necesite el sitio debe detenerse con un error claro, nunca usar Tovaku ni Administracion como respaldo.
  sitio: null,
};
