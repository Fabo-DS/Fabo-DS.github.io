/*
 * Gestión de cotizaciones (/cotizaciones/). Se carga como script clásico:
 *   <script src="/config/cotizaciones.js"></script>
 *
 * Los datos se guardan en listas del sitio SharePoint "Cotizaciones" (pedido de Fabian 2026-12-01: no en Tovaku).
 * Se crean desde la propia app, botón "Crear listas", la primera vez que entra un administrador.
 * Los usuarios y roles de la plataforma están en el sitio de administración (/config/sitio-admin.js).
 *   Clientes               clientes con logo, RUT, dirección y contactos
 *   PlantillasCotizacion   bases de cotización (secciones, ítems de precio, hitos)
 *   Cotizaciones           cada cotización con su estado, fechas, montos y alertas
 *   CotizacionesEquipo     quién puede crear cotizaciones (Cotizador) o llevarlas todas (Supervisor)
 * y los Word generados en la biblioteca de documentos del mismo sitio (carpeta carpetaDocumentos).
 */
window.ABSOLUTE_COTIZACIONES = {
  hostname: "abscontrolcl.sharepoint.com",
  // [SUPUESTO] ruta del sitio: https://abscontrolcl.sharepoint.com/sites/Cotizaciones
  sitio: "/sites/Cotizaciones",
  listas: {
    clientes: "Clientes",
    plantillas: "PlantillasCotizacion",
    cotizaciones: "Cotizaciones",
    equipo: "CotizacionesEquipo",
  },

  // Número de oferta: correlativo simple como en las ofertas de Absolute (N°6926 Rev.0).
  // La app usa el mayor número ya registrado + 1; numeroInicial sirve para empezar la numeración.
  // [SUPUESTO] seguir desde la oferta de ejemplo N°6926.
  numeroInicial: 6927,

  // Monedas disponibles (decimales con que se muestran y se escriben en el Word).
  monedas: [
    { codigo: "CLP", nombre: "Pesos chilenos", simbolo: "$", decimales: 0 },
    { codigo: "UF", nombre: "Unidades de fomento", simbolo: "UF", decimales: 2 },
    { codigo: "USD", nombre: "Dólares", simbolo: "US$", decimales: 2 },
    { codigo: "EUR", nombre: "Euros", simbolo: "€", decimales: 2 },
  ],
  monedaPorDefecto: "UF",
  iva: 19, // %; cada cotización puede cambiarlo (0 = exenta)
  validezDias: 30,

  // Alertas automáticas del resumen.
  alertas: {
    sinRespuestaDias: 7,     // Enviada hace más de N días sin fecha de seguimiento futura
    validezAvisoDias: 5,     // avisa N días antes de que venza la validez
    borradorAntiguoDias: 14, // borrador sin enviar hace más de N días
  },

  // Datos de Absolute para la sección "Recepción Orden de Compra" del Word
  // (tomados de la oferta N°6926). Los teléfonos y correos salen del equipo (responsable y aprobador).
  empresa: {
    nombre: "Absolute Control",
    razonSocial: "Absolute Control Spa",
    rut: "77.756.597-4",
    direccion: "Av. Juanita 0322 DP 12 B, Puente Alto, Región Metropolitana.",
    giro: "711002 - EMPRESAS DE SERVICIOS DE INGENIERIA Y ACTIVIDADES CONEXAS DE CONSULTORIA TÉCNICA",
  },

  // Plantilla Word con el formato Absolute y marcadores {{...}} (ver cotizaciones/README.md).
  plantillaWord: "/cotizaciones/plantilla-absolute.docx",

  // Cada Word generado se guarda también en la biblioteca de documentos del sitio Cotizaciones:
  //   <carpetaDocumentos>/<Cliente>/<N° RevX - Proyecto>/Oferta_….docx
  carpetaDocumentos: "Ofertas",
};
