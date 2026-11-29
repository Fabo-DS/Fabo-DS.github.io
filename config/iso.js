/*
 * Reglas ISO 9001 (cláusula 7.5, control de la información documentada) de la plataforma.
 * Lo leen el explorador (/sharepoint/) y el control documental (/control-documental/).
 * Se carga como script clásico:  <script src="/config/iso.js"></script>
 *
 * Tres partes:
 *   codigo      Formato del código de documento que va al inicio del nombre del archivo.
 *               Ej.: "ABS-TOVAKU-MEC-PL-0001 Plano disposición general.pdf"
 *   estructura  Carpetas estándar de cada proyecto. "Aplicar estructura ISO" crea las que falten;
 *               nunca borra ni mueve nada.
 *   acceso      Qué puede hacer cada rol en cada tipo de carpeta (matriz de acceso).
 *
 * Todo se puede cambiar aquí sin tocar el código de la plataforma.
 */
window.ABSOLUTE_ISO = {
  codigo: {
    empresa: "ABS",
    separador: "-",
    digitos: 4,
    // "avisar": muestra los problemas y deja subir igual.
    // "bloquear": no deja subir un archivo sin código válido o con código duplicado.
    modo: "avisar",
    disciplinas: [
      { codigo: "GES", nombre: "Gestión" },
      { codigo: "MEC", nombre: "Mecánica" },
      { codigo: "ELE", nombre: "Eléctrica" },
      { codigo: "CIV", nombre: "Civil" },
      { codigo: "INS", nombre: "Instrumentación" },
      { codigo: "CAL", nombre: "Calidad" },
    ],
    tipos: [
      { codigo: "PL", nombre: "Plano" },
      { codigo: "PR", nombre: "Procedimiento" },
      { codigo: "IN", nombre: "Informe" },
      { codigo: "ET", nombre: "Especificación técnica" },
      { codigo: "MC", nombre: "Memoria de cálculo" },
      { codigo: "RG", nombre: "Registro" },
      { codigo: "AC", nombre: "Acta" },
      { codigo: "CT", nombre: "Carta" },
      { codigo: "TR", nombre: "Transmittal" },
    ],
    // Palabras que delatan una copia o una versión suelta en el nombre (la revisión va en la columna).
    // Son expresiones regulares, sin distinguir mayúsculas.
    senalesCopia: [
      "\\bcopia\\b", "\\bcopy( of)?\\b", "\\(\\d+\\)", "\\bfinal\\b", "\\bv\\d+\\b", "\\bver(si[oó]n)?\\s?\\d+\\b",
      "\\brev\\.?\\s?[A-Z0-9]\\b", "\\bR\\d\\b", "\\bnuevo\\b", "\\bold\\b", "\\bborrador\\b",
    ],
    // Extensiones que no se validan (archivos de sistema o temporales).
    ignorar: ["tmp", "lnk", "ini", "db"],
  },

  // acceso: "normal" | "restringida" | "solo-lectura" (ver matriz más abajo).
  // disciplina: código que deben tener los documentos guardados en esa carpeta o debajo.
  estructura: [
    { nombre: "00 Gestión del proyecto", acceso: "restringida", disciplina: "GES",
      subcarpetas: [{ nombre: "Contrato y alcance" }, { nombre: "Presupuesto y costos" }, { nombre: "Actas internas" }] },
    { nombre: "01 Ingeniería",
      subcarpetas: [
        { nombre: "MEC Mecánica", disciplina: "MEC" },
        { nombre: "ELE Eléctrica", disciplina: "ELE" },
        { nombre: "CIV Civil", disciplina: "CIV" },
        { nombre: "INS Instrumentación", disciplina: "INS" },
      ] },
    { nombre: "02 Calidad", disciplina: "CAL",
      subcarpetas: [{ nombre: "Plan de calidad" }, { nombre: "Inspecciones y ensayos" }, { nombre: "No conformidades" }, { nombre: "Auditorías" }] },
    { nombre: "03 Construcción y montaje" },
    { nombre: "04 Comunicaciones", subcarpetas: [{ nombre: "Enviados" }, { nombre: "Recibidos" }] },
    // Información de origen externo (7.5.3.2): normas, documentos del cliente y de proveedores. No exige código ABS.
    { nombre: "05 Documentos externos", externo: true },
    { nombre: "99 Obsoletos", acceso: "solo-lectura" },
  ],

  // Matriz de acceso: nivel de permiso de SharePoint por rol y tipo de carpeta. null = sin acceso.
  acceso: {
    normal:         { "Visita": "Leer", "Ingeniero": "Colaborar sin eliminar", "Jefe de proyecto": "Editar", "Administrador": "Control total" },
    restringida:    { "Visita": null,   "Ingeniero": null,                     "Jefe de proyecto": "Editar", "Administrador": "Control total" },
    "solo-lectura": { "Visita": "Leer", "Ingeniero": "Leer",                   "Jefe de proyecto": "Editar", "Administrador": "Control total" },
  },
};
