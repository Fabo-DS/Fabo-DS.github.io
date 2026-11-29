/*
 * Proyectos de la plataforma documental: cada uno apunta a su carpeta raíz en SharePoint.
 * Lo comparten el explorador (/sharepoint/) y el control documental (/control-documental/).
 * Se carga como script clásico:  <script src="/config/proyectos.js"></script>
 *
 * Campos:
 *   codigo     Código corto del proyecto (el mismo que se usa en la codificación ABS-PRY01-...).
 *   nombre     Nombre visible.
 *   carpeta    Ruta de la carpeta raíz dentro de la biblioteca, sin "/" inicial.
 *              El explorador sólo muestra esa carpeta y sus subcarpetas.
 *   sitio      (opcional) Ruta del sitio, p. ej. "/sites/Proyectos". Vacío = el de la configuración general.
 *   biblioteca (opcional) Nombre de la biblioteca. Vacío = la de la configuración general.
 *
 * Carpeta real indicada por Fabian (2026-11-29). [SUPUESTO] el código "PROYECTO" y si hay más proyectos.
 */
window.ABSOLUTE_PROYECTOS = [
  {
    codigo: "PROYECTO",
    nombre: "1.- PROYECTO",
    sitio: "/sites/Tovaku",
    biblioteca: "Documentos compartidos",
    carpeta: "1.- PROYECTO",
  },
];
