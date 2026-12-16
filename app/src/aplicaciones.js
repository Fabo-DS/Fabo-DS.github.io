/**
 * Aplicaciones que muestra el portal (/plataforma/) en la grilla de inicio.
 *
 * Para agregar una aplicación nueva, suma un objeto a esta lista:
 *   id           identificador único (sin espacios)
 *   titulo       nombre corto que ve el usuario
 *   descripcion  una línea que explica para qué sirve
 *   href         dirección de la aplicación en el sitio (o https://... externa)
 *   icono        nombre de un icono de ICONOS_APP (mismo trazo que /compartido/iconos.js)
 *   soloAdmin    true = sólo la ven los administradores (rol de /sharepoint/roles.js)
 *   requiere     acceso que hace falta para verla ("centros" = jefe de proyecto o administrador;
 *                "clientes" = jefe de proyecto, administrador o ingeniero con acceso a Cotizaciones;
 *                "proveedores" = jefe de proyecto o administrador;
 *                "cotizaciones" = asignado en Gestión de usuarios;
 *                "finanzas" = administrador o en el acceso de Finanzas, lista ConfigFinanzas)
 *                "mantenciones" = todos (cada uno ve en la app sólo los contratos que SharePoint le deja leer)
 *   clientes     true = también la ven los clientes invitados (quien entra y no está en Gestión de usuarios).
 *                A ellos el portal les muestra SÓLO estas aplicaciones.
 *   etiqueta     texto pequeño opcional junto al título (p. ej. "Administración")
 *
 * El control documental (/control-documental/) sigue publicado, pero no aparece en el
 * portal por ahora (pedido 2026-12-01). Para volver a mostrarlo, agrégalo aquí.
 */
export const APLICACIONES = [
  {
    id: "gestion-documental",
    titulo: "Gestión documental",
    descripcion: "Documentos de los proyectos en SharePoint: consulta, carga y revisión.",
    href: "/sharepoint/explorador.html",
    icono: "carpetas",
  },
  {
    // Cartera única de clientes que usan Cotizaciones, Centros de costo y los proyectos (pedido de Fabian, 2026-12-06).
    // La ven y modifican jefes de proyecto y administradores.
    id: "clientes",
    titulo: "Cartera de clientes",
    descripcion: "Clientes con RUT, contactos y logo, compartidos por todas las aplicaciones.",
    href: "/clientes/",
    icono: "clientes",
    requiere: "clientes",
  },
  {
    // Proveedores, contactos e historial de materiales comprados (pedido de Fabian, 2026-12-06). Mismo acceso que la
    // Cartera de clientes: jefes de proyecto y administradores. Datos en el sitio de administración.
    id: "proveedores",
    titulo: "Cartera de proveedores",
    descripcion: "Proveedores con sus contactos y el historial de materiales comprados.",
    href: "/proveedores/",
    icono: "proveedores",
    requiere: "proveedores",
  },
  {
    id: "cotizaciones",
    titulo: "Cotizaciones",
    descripcion: "Ofertas técnico-económicas: clientes, precios, plazos, Word y seguimiento.",
    href: "/cotizaciones/",
    icono: "cotizaciones",
    requiere: "cotizaciones",
  },
  {
    // Sólo jefes de proyecto y administradores (pedido de Fabian, 2026-12-03).
    id: "centros-costo",
    titulo: "Centros de costo",
    descripcion: "Proyectos ganados: gastos, utilidad y carpetas de cada proyecto.",
    href: "/centros-costo/",
    icono: "centros",
    requiere: "centros",
  },
  {
    // Sólo administradores y las personas con acceso a finanzas (pedido de Ignacio, 2026-12-02).
    id: "finanzas",
    titulo: "Finanzas",
    descripcion: "Facturas por estado de pago, pagos recibidos y avisos de vencimiento.",
    href: "/finanzas/",
    icono: "finanzas",
    requiere: "finanzas",
    etiqueta: "Administración",
  },
  {
    // Bitácora técnica e informes mensuales de mantención (pedido de Ignacio, 2026-12-15). Única app para los
    // clientes invitados: consultan sólo los contratos de los sitios de SharePoint a los que se les invitó.
    id: "mantenciones",
    titulo: "Mantenciones",
    descripcion: "Bitácora técnica e informes mensuales de los servicios de mantención.",
    href: "/mantenciones/",
    icono: "mantenciones",
    requiere: "mantenciones",
    clientes: true,
  },
  {
    id: "gestion-usuarios",
    titulo: "Gestión de usuarios",
    descripcion: "Usuarios, roles y acceso a cada proyecto.",
    href: "/usuarios/",
    icono: "usuarios",
    soloAdmin: true,
    etiqueta: "Administración",
  },
];

/** Trazos de los iconos de línea (24×24, stroke currentColor). */
export const ICONOS_APP = {
  carpetas:
    "M8.5 4h3.2l1.6 1.6h5.2A1.5 1.5 0 0 1 20 7.1v6.4a1.5 1.5 0 0 1-1.5 1.5h-10A1.5 1.5 0 0 1 7 13.5v-8A1.5 1.5 0 0 1 8.5 4zM4 8.5v9A1.5 1.5 0 0 0 5.5 19H16",
  usuarios:
    "M9 4.5a3.5 3.5 0 1 0 0 7 3.5 3.5 0 0 0 0-7zM2.5 20a6.5 6.5 0 0 1 13 0M16 4.5a3.5 3.5 0 0 1 0 7M18 14.2a6.5 6.5 0 0 1 3.5 5.8",
  cotizaciones: "M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6M9 16h3.5",
  centros: "M4 20h16M6.5 16.5v-5M11 16.5V7.5M15.5 16.5v-3.5M19.5 4.5l-4 4-3-2.5-5.5 5",
  finanzas: "M4 6.5h16v11H4zM4 10h16M7.5 14h3M15 14h1.5",
  clientes: "M3.5 8.5h17v11h-17zM8.5 8.5V6a1.5 1.5 0 0 1 1.5-1.5h4A1.5 1.5 0 0 1 15.5 6v2.5M3.5 13.5h17M10.5 13.5v2h3v-2",
  proveedores: "M3 6.5h11v9H3zM14 9.5h3.5l3 3v3H14M5 17.5a1.75 1.75 0 1 0 3.5 0 1.75 1.75 0 1 0-3.5 0M15.5 17.5a1.75 1.75 0 1 0 3.5 0 1.75 1.75 0 1 0-3.5 0",
  mantenciones: "M14.5 5.5a4 4 0 0 0-5.2 5.2L4 16v4h4l5.3-5.3a4 4 0 0 0 5.2-5.2l-2.5 2.5-2.5-.5-.5-2.5z",
  flecha: "m9.5 6 6 6-6 6",
};
