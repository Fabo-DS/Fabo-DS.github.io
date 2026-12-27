// Iconos de línea, minimalistas y monocromáticos, compartidos por todos los módulos.
//
// Todos usan stroke="currentColor": toman el color del texto que los rodea, así que
// funcionan igual en tema claro y oscuro, y en botones de peligro (rojo) o primarios.
//
// Uso:
//   <script src="/compartido/iconos.js"></script>          (en el <head>, sin defer)
//   HTML estático:  <svg class="ic" aria-hidden="true"><use href="#ic-trash"/></svg>
//   Desde JS:       el.innerHTML = absIc("trash") + " Eliminar";
//
// El script inserta una sola vez un "sprite" oculto con los símbolos al cargar la página.
(function () {
  const P = {
    // Carpetas y archivos
    folder: '<path d="M3 7.5A1.5 1.5 0 0 1 4.5 6h4.3l2 2h8.7A1.5 1.5 0 0 1 21 9.5v8a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z"/>',
    "folder-move": '<path d="M3 17.5v-10A1.5 1.5 0 0 1 4.5 6h4.3l2 2h8.7A1.5 1.5 0 0 1 21 9.5v8a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5"/><path d="M8 13.5h7.5M13 11l2.5 2.5L13 16"/>',
    "folder-open": '<path d="M3 17.5V7.5A1.5 1.5 0 0 1 4.5 6h4.3l2 2h7.7A1.5 1.5 0 0 1 20 9.5V11"/><path d="M3 17.5 5.4 12a1.5 1.5 0 0 1 1.4-1h13.7a1 1 0 0 1 .9 1.4l-2.3 5.7a1.5 1.5 0 0 1-1.4.9H4.5A1.5 1.5 0 0 1 3 17.5"/>',
    folders: '<path d="M8.5 4h3.2l1.6 1.6h5.2A1.5 1.5 0 0 1 20 7.1v6.4a1.5 1.5 0 0 1-1.5 1.5h-10A1.5 1.5 0 0 1 7 13.5v-8A1.5 1.5 0 0 1 8.5 4z"/><path d="M4 8.5v9A1.5 1.5 0 0 0 5.5 19H16"/>',
    file: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>',
    "file-text": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5M8.5 12.5h7M8.5 16h7"/>',
    "file-sheet": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><rect x="8" y="11.5" width="8" height="6.5" rx=".5"/><path d="M8 14.75h8M12 11.5V18"/>',
    image: '<rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><circle cx="9" cy="9.5" r="1.6"/><path d="m20.5 15.5-5-5L5 19.5"/>',
    camera: '<path d="M4 8.5A1.5 1.5 0 0 1 5.5 7h2.3l1.5-2.5h5.4L16.2 7h2.3A1.5 1.5 0 0 1 20 8.5v9a1.5 1.5 0 0 1-1.5 1.5h-13A1.5 1.5 0 0 1 4 17.5z"/><circle cx="12" cy="12.5" r="3.5"/>',
    crop: '<path d="M7 2.5V15.5A1.5 1.5 0 0 0 8.5 17H21.5"/><path d="M2.5 7H15.5A1.5 1.5 0 0 1 17 8.5V21.5"/>',
    // Acciones
    plus: '<path d="M12 5v14M5 12h14"/>',
    x: '<path d="M6 6l12 12M18 6 6 18"/>',
    check: '<path d="m5 12.5 4.5 4.5L19 7.5"/>',
    download: '<path d="M12 4v11M7 10.5l5 5 5-5M5 20h14"/>',
    upload: '<path d="M12 20V9M7 13.5l5-5 5 5M5 4h14"/>',
    offline: '<path d="M4 14v4.5A1.5 1.5 0 0 0 5.5 20h13a1.5 1.5 0 0 0 1.5-1.5V14"/><path d="M12 3.5v11M7.5 10l4.5 4.5 4.5-4.5"/>',
    link: '<path d="M10 14a4.5 4.5 0 0 0 6.4 0l3-3a4.5 4.5 0 0 0-6.4-6.4l-1 1"/><path d="M14 10a4.5 4.5 0 0 0-6.4 0l-3 3a4.5 4.5 0 0 0 6.4 6.4l1-1"/>',
    external: '<path d="M14 4h6v6M20 4l-9 9"/><path d="M18 14v4.5a1.5 1.5 0 0 1-1.5 1.5h-11A1.5 1.5 0 0 1 4 18.5v-11A1.5 1.5 0 0 1 5.5 6H10"/>',
    eye: '<path d="M2.5 12S6 5.5 12 5.5 21.5 12 21.5 12 18 18.5 12 18.5 2.5 12 2.5 12z"/><circle cx="12" cy="12" r="3"/>',
    pencil: '<path d="M15.5 4.5l4 4L8 20H4v-4z"/><path d="m13.5 6.5 4 4"/>',
    note: '<path d="M6.5 3.5h11A1.5 1.5 0 0 1 19 5v10.5L14.5 20h-8A1.5 1.5 0 0 1 5 18.5V5a1.5 1.5 0 0 1 1.5-1.5z"/><path d="M19 15.5h-3.5a1 1 0 0 0-1 1V20M8.5 8h7M8.5 11.5h7M8.5 15H12"/>',
    mic: '<rect x="9" y="3" width="6" height="11" rx="3"/><path d="M5.5 11a6.5 6.5 0 0 0 13 0M12 17.5V21M8.5 21h7"/>',
    undo: '<path d="M9 14 4 9l5-5"/><path d="M4 9h10.5a5.5 5.5 0 0 1 0 11H11"/>',
    redo: '<path d="m15 14 5-5-5-5"/><path d="M20 9H9.5a5.5 5.5 0 0 0 0 11H13"/>',
    type: '<path d="M5 7V5h14v2M12 5v14M9 19h6"/>',
    calculadora: '<rect x="5" y="3" width="14" height="18" rx="2"/><path d="M8 7h8v3H8zM8.5 13.5h.01M12 13.5h.01M15.5 13.5h.01M8.5 17h.01M12 17h.01M15.5 17h.01"/>',
    ortografia: '<path d="M3 16 7 5l4 11M4.4 12.5h5.2"/><path d="m13 15.5 3 3 5.5-6.5"/>',
    pen: '<path d="M3 21c3-1 4-4 7-4s2 3 5 3 3-2 4-3"/><path d="m14 4 3 3-7 7H7v-3z"/>',
    marker: '<path d="m9 15 7.5-7.5a2.1 2.1 0 0 0-3-3L6 12l-1 4 4-1Z"/><path d="M4 20h16" stroke-width="3"/>',
    eraser: '<path d="m7 21-4-4a2 2 0 0 1 0-2.8L13.2 4a2 2 0 0 1 2.8 0l4 4a2 2 0 0 1 0 2.8L10 21Z"/><path d="M7 21h13M8.5 8.5l7 7"/>',
    space: '<path d="M4 4h16M4 20h16M12 7.5v9M9 10l3-3 3 3M9 14l3 3 3-3"/>',
    minus: '<path d="M5 12h14"/>',
    move: '<path d="M12 3v18M3 12h18M9 6l3-3 3 3M9 18l3 3 3-3M6 9l-3 3 3 3M18 9l3 3-3 3"/>',
    comment: '<path d="M4 5.5A1.5 1.5 0 0 1 5.5 4h13A1.5 1.5 0 0 1 20 5.5v10a1.5 1.5 0 0 1-1.5 1.5H9l-5 4z"/>',
    trash: '<path d="M4 7h16M9.5 7V4.5h5V7"/><path d="m6 7 1 12.5A1.5 1.5 0 0 0 8.5 21h7a1.5 1.5 0 0 0 1.5-1.5L18 7"/><path d="M10 11v6M14 11v6"/>',
    info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5.5M12 7.75v.01"/>',
    history: '<path d="M3.5 12a8.5 8.5 0 1 0 2.5-6"/><path d="M3.5 4v4h4M12 8v4.5l3 2"/>',
    clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3.2 2"/>',
    refresh: '<path d="M20 12a8 8 0 0 1-14.3 4.9M4 12a8 8 0 0 1 14.3-4.9"/><path d="M18.5 3.5v4h-4M5.5 20.5v-4h4"/>',
    lock: '<rect x="5" y="10.5" width="14" height="10" rx="1.5"/><path d="M8 10.5v-3a4 4 0 0 1 8 0v3"/>',
    search: '<circle cx="10.5" cy="10.5" r="6.5"/><path d="m15.5 15.5 5 5"/>',
    // Navegación
    home: '<path d="M4 10.5 12 4l8 6.5V19a1 1 0 0 1-1 1h-4.5v-5.5h-5V20H5a1 1 0 0 1-1-1z"/>',
    "arrow-left": '<path d="M19 12H5M11 6l-6 6 6 6"/>',
    "arrow-up": '<path d="M12 19V5M6 11l6-6 6 6"/>',
    "arrow-down": '<path d="M12 5v14M6 13l6 6 6-6"/>',
    "chevron-right": '<path d="m9.5 6 6 6-6 6"/>',
    "chevron-down": '<path d="m6 9.5 6 6 6-6"/>',
    spinner: '<path d="M12 3.5a8.5 8.5 0 1 0 8.5 8.5"/>',
    // Administración
    settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 13.5a7.6 7.6 0 0 0 0-3l2-1.5-2-3.4-2.3.9a7.5 7.5 0 0 0-2.6-1.5L14 2.5h-4l-.5 2.5a7.5 7.5 0 0 0-2.6 1.5l-2.3-.9-2 3.4 2 1.5a7.6 7.6 0 0 0 0 3l-2 1.5 2 3.4 2.3-.9a7.5 7.5 0 0 0 2.6 1.5l.5 2.5h4l.5-2.5a7.5 7.5 0 0 0 2.6-1.5l2.3.9 2-3.4z"/>',
    users: '<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20a6.5 6.5 0 0 1 13 0M16 4.5a3.5 3.5 0 0 1 0 7M18 14.2a6.5 6.5 0 0 1 3.5 5.8"/>',
    shield: '<path d="M12 3l7.5 3v5.5c0 4.5-3.2 8-7.5 9.5-4.3-1.5-7.5-5-7.5-9.5V6z"/><path d="m8.8 12 2.3 2.3 4.3-4.6"/>',
  };
  window.ABSOLUTE_ICONOS = P;

  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  // Devuelve el <svg> que referencia al símbolo del sprite.
  window.absIc = function (nombre, clase = "") {
    if (!P[nombre]) console.warn("Icono desconocido:", nombre);
    return `<svg class="ic${clase ? " " + esc(clase) : ""}" aria-hidden="true" focusable="false"><use href="#ic-${esc(nombre)}"/></svg>`;
  };

  // Icono de archivo según su extensión: hoja con la sigla del tipo (PDF, DOC, XLS…), todo
  // en el color del texto. La carpeta lleva un relleno muy suave para distinguirla de un vistazo.
  window.absFileIc = function (nombre, esCarpeta) {
    if (esCarpeta) return `<svg class="fico" viewBox="0 0 48 48" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linejoin="round"><path d="M5 13a3 3 0 0 1 3-3h10l4 4h18a3 3 0 0 1 3 3v19a3 3 0 0 1-3 3H8a3 3 0 0 1-3-3z" fill="currentColor" fill-opacity=".08"/><path d="M5 19h38" opacity=".55"/></svg>`;
    const n = String(nombre || "").toLowerCase();
    const k = [[/\.pdf$/, "PDF"], [/\.(docx?|rtf)$/, "DOC"], [/\.(xlsx?|csv)$/, "XLS"], [/\.pptx?$/, "PPT"],
      [/\.(dwg|dxf)$/, "DWG"], [/\.(nwd|nwc|ifc|rvt)$/, "3D"], [/\.(png|jpe?g|gif|webp|svg|heic)$/, "IMG"], [/\.(zip|rar|7z)$/, "ZIP"]]
      .find(([re]) => re.test(n));
    const lbl = k ? k[1] : ((n.split(".").pop() || "").slice(0, 4).toUpperCase() || "DOC");
    return `<svg class="fico" viewBox="0 0 48 48" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linejoin="round"><path d="M28 4H13a4 4 0 0 0-4 4v32a4 4 0 0 0 4 4h22a4 4 0 0 0 4-4V15z"/><path d="M28 4v11h11" opacity=".55"/><text x="24" y="34" text-anchor="middle" font-size="${lbl.length > 3 ? 9 : 11}" font-weight="700" letter-spacing=".4" fill="currentColor" stroke="none" font-family="system-ui,-apple-system,'Segoe UI',sans-serif">${esc(lbl)}</text></svg>`;
  };

  function insertar() {
    if (document.getElementById("abs-iconos")) return;
    const ns = "http://www.w3.org/2000/svg";
    const svg = document.createElementNS(ns, "svg");
    svg.id = "abs-iconos";
    svg.setAttribute("aria-hidden", "true");
    svg.setAttribute("style", "position:absolute;width:0;height:0;overflow:hidden");
    svg.innerHTML = "<defs>" + Object.entries(P).map(([k, d]) =>
      `<symbol id="ic-${k}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round">${d}</symbol>`).join("") + "</defs>";
    document.body.prepend(svg);
    const css = document.createElement("style");
    css.textContent = `:where(svg.ic){width:1.15em;height:1.15em;flex:none;display:inline-block;vertical-align:-.2em;overflow:visible}
      .spin-ic{transform-origin:center;animation:abs-ic-spin 1s linear infinite}@keyframes abs-ic-spin{to{transform:rotate(360deg)}}`;
    document.head.prepend(css);
  }
  if (document.body) insertar();
  else document.addEventListener("DOMContentLoaded", insertar);
})();
