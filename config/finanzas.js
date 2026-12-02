/*
 * Finanzas (/finanzas/): facturas emitidas a clientes por cada centro de costo, pagos confirmados a mano
 * y avisos por correo de vencimientos. Se carga como script clásico, DESPUÉS de /config/sitio-admin.js:
 *   <script src="/config/finanzas.js"></script>
 *
 * Todas las listas van en el sitio de ADMINISTRACIÓN (window.ABSOLUTE_SITIO_ADMIN.sitio), por la regla de CLAUDE.md:
 * son datos de dinero. Se crean desde la app con el botón "Crear listas" (lo ve un administrador).
 *   FacturasCC      una fila por factura (o por estado de pago aún sin facturar) de cada centro de costo
 *   PagosCC         cada pago confirmado por el administrador o por finanzas
 *   ConfigFinanzas  una sola fila: quién recibe los avisos, cuántos días antes, cada cuánto se repite y
 *                   quién más (además de los administradores) puede entrar a Finanzas
 *
 * Los correos de las personas (destinatarios y acceso) NO van en este archivo: se guardan en ConfigFinanzas y
 * se editan en Finanzas > Avisos y acceso. Así no quedan datos personales en el repositorio.
 *
 * Reglas acordadas con Ignacio (2026-12-02): las facturas salen de los Estados de Pago de la oferta ganada (o una
 * sola por el proyecto completo); "Vencida" se marca sola al pasar la fecha con saldo y se avisa por correo; los
 * avisos salen desde el correo de finanzas con un flujo de Power Automate (ver /finanzas/AVISOS-POWER-AUTOMATE.md);
 * sólo los administradores y finanzas ven el módulo.
 */
window.ABSOLUTE_FINANZAS = {
  listas: { facturas: "FacturasCC", pagos: "PagosCC", config: "ConfigFinanzas" },

  // Plazo de pago por defecto desde la emisión (Ley 21.131, pago a 30 días). Cada factura puede cambiarlo.
  plazoPagoDias: 30,

  // Valores iniciales de los avisos (se cambian en la app y se guardan en ConfigFinanzas).
  avisos: {
    diasAntes: 3,        // aviso "por vencer" N días antes del vencimiento de una factura
    repetirCadaDias: 7,  // una factura u oferta vencida se vuelve a avisar cada N días
  },

  // Medios de pago que se pueden elegir al registrar un pago.
  medios: ["Transferencia", "Cheque", "Vale vista", "Depósito", "Factoring", "Otro"],

  // PDF de la factura y comprobantes de pago: biblioteca del sitio de administración,
  //   Centros de costo/<CC - nombre>/<carpetaFacturas | carpetaPagos>/
  carpetaFacturas: "Facturas emitidas",
  carpetaPagos: "Pagos",
};
