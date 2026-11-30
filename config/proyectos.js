/*
 * Proyectos de la plataforma documental: cada uno apunta a su carpeta raíz en SharePoint.
 * Lo comparten el explorador (/sharepoint/) y el control documental (/control-documental/).
 *
 * Los proyectos se agregan desde la plataforma (botón ⚙ Proyectos del explorador) y se guardan
 * en la lista de SharePoint indicada en ABSOLUTE_PROYECTOS_LISTA. Los de ABSOLUTE_PROYECTOS
 * son un respaldo de sólo lectura (si un código existe en la lista, gana la lista).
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
 * Carpeta real indicada por Fabian (2026-11-29): Tovaku es un proyecto. [SUPUESTO] el código "TOVAKU".
 */
// Dónde se guarda la lista de proyectos (Title, Codigo, CarpetaUrl, SitioId, BibliotecaId, CarpetaId).
// [SUPUESTO] el sitio Tovaku; puede ser cualquier sitio donde los usuarios de la plataforma puedan escribir.
window.ABSOLUTE_PROYECTOS_LISTA = {
  hostname: "abscontrolcl.sharepoint.com",
  sitio: "/sites/Tovaku",
  lista: "Proyectos",
};

window.ABSOLUTE_PROYECTOS = [
  {
    codigo: "TOVAKU",
    nombre: "Tovaku",
    sitio: "/sites/Tovaku",
    biblioteca: "Documentos compartidos",
    carpeta: "1.- PROYECTO",
    // Cliente y sus 2 iniciales: inician el código de documentos (TO-FS-…).
    cliente: "Tovaku",
    iniciales: "TO",
  },
];
