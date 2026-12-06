/*
 * Cartera de proveedores (/proveedores/): proveedores, sus contactos y el historial de lo que se les compra.
 * Se carga como script clásico, DESPUÉS de /config/sitio-admin.js:
 *   <script src="/config/proveedores.js"></script>
 *
 * Pedido de Fabian (2026-12-06): hermana de la Cartera de clientes. La ven y modifican los jefes de proyecto y los
 * administradores; sólo un administrador elimina.
 *
 * Dónde se guarda (regla de CLAUDE.md): las dos listas van en el sitio de ADMINISTRACIÓN, el que fija
 * /config/sitio-admin.js (no se escribe aquí la ruta). Son dos listas separadas a propósito:
 *   Proveedores          nombre, RUT, giro, dirección, rubros, contactos y notas. SIN montos.
 *   ComprasProveedores   compras con sus materiales, cantidades, precios y totales (dato financiero).
 * Las compras de un proyecto ganado NO se registran aquí: son gastos de Centros de costo (lista GastosCC, también en
 * Administración) y aparecen solas en el historial del proveedor por su RUT o nombre. Así no se duplican.
 */
window.ABSOLUTE_PROVEEDORES = {
  hostname: "abscontrolcl.sharepoint.com",
  listas: { proveedores: "Proveedores", compras: "ComprasProveedores" },
};
