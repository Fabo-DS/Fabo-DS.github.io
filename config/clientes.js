/*
 * Cartera de clientes (/clientes/): la lista ÚNICA de clientes de la plataforma. Se carga como script clásico:
 *   <script src="/config/clientes.js"></script>
 *
 * Pedido de Fabian (2026-12-06): la cartera está en el portal, la ven y modifican los jefes de proyecto y los
 * administradores, y la usan Cotizaciones, Centros de costo y los proyectos de Gestión documental.
 *
 * Dónde se guarda: la lista "Clientes" que ya usaba Cotizaciones (sitio /sites/Cotizaciones). Es la misma lista,
 * no una copia: no se movieron datos. Guarda nombre, iniciales, RUT, giro, dirección, ciudad, web, logo, contactos
 * y notas; NO es un dato financiero, por eso no va en /sites/Administracion.
 * REGLA (CLAUDE.md): no agregues aquí montos, crédito, precios ni condiciones de pago. Si algún día hacen falta,
 * van en una lista nueva del sitio de administración (/config/sitio-admin.js).
 *
 * Para cambiar la cartera de sitio basta con cambiar "sitio" (y copiar la lista con su dueño de acuerdo).
 */
window.ABSOLUTE_CLIENTES = {
  hostname: "abscontrolcl.sharepoint.com",
  // Sin "sitio" usa el de Cotizaciones (/config/cotizaciones.js).
  sitio: "/sites/Cotizaciones",
  lista: "Clientes",
};
