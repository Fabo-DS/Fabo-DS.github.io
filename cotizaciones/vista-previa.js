// Vista preliminar del Word al lado del editor (cotizaciones y plantillas).
//
// Genera el mismo .docx que se descarga (word.js) y lo dibuja con docx-preview, así lo que se ve
// es el documento real con el formato Absolute. Se actualiza poco después de cada cambio.
import { generarWord, cargarJSZip } from "./word.js?v=14";

const DOCX_PREVIEW_CDN = "https://cdn.jsdelivr.net/npm/docx-preview@0.3.7/dist/docx-preview.min.js";
const ESPERA_MS = 700;
const CLAVE_OCULTA = "cot.vistaPrevia.oculta";

let cargando = null;
function cargarDocxPreview() {
  if (window.docx?.renderAsync) return Promise.resolve(window.docx);
  // docx-preview toma JSZip del global al cargarse, por eso va primero.
  return (cargando ||= cargarJSZip().then(() => new Promise((ok, mal) => {
    const s = document.createElement("script");
    s.src = DOCX_PREVIEW_CDN;
    s.onload = () => ok(window.docx);
    s.onerror = () => { cargando = null; mal(new Error("No se pudo cargar el visor de Word (sin conexión).")); };
    document.head.appendChild(s);
  })));
}

const leerOculta = () => { try { return localStorage.getItem(CLAVE_OCULTA) === "1"; } catch { return false; } };
const guardarOculta = (v) => { try { localStorage.setItem(CLAVE_OCULTA, v ? "1" : "0"); } catch {} };
// En pantallas angostas la vista se abre encima del editor (no al lado).
const angosta = () => matchMedia("(max-width: 1100px)").matches;

// Arma el panel dentro de `split` (contenedor con el formulario y el <aside class="vista">).
// obtener(): devuelve lo que hay que pasar a generarWord: { cot, cliente, cfg, equipo }.
// boton: el botón que muestra u oculta la vista.
export function montarVistaPrevia({ split, aside, boton, obtener, nota = "" }) {
  aside.innerHTML = `
    <div class="vista-head">
      <b>Vista preliminar</b>
      <span class="muted vista-estado" role="status"></span>
      <span class="grow"></span>
      <button type="button" class="icon-btn sm" data-vista="refrescar" title="Actualizar" aria-label="Actualizar vista preliminar">${window.absIc ? window.absIc("refresh") : "↻"}</button>
      <button type="button" class="icon-btn sm" data-vista="cerrar" title="Ocultar" aria-label="Ocultar vista preliminar">${window.absIc ? window.absIc("x") : "×"}</button>
    </div>
    ${nota ? `<p class="note vista-nota">${nota}</p>` : ""}
    <div class="vista-hoja"><p class="muted vista-vacia">Preparando el documento…</p></div>`;
  const hoja = aside.querySelector(".vista-hoja"), estado = aside.querySelector(".vista-estado");
  let timer = 0, turno = 0, pendiente = true, render = null;

  const visible = () => (angosta() ? split.classList.contains("vista-abierta") : !split.classList.contains("sin-vista")) && document.body.contains(aside);
  const pintarBoton = () => {
    const v = visible();
    boton.setAttribute("aria-pressed", String(v));
    boton.title = v ? "Ocultar la vista preliminar" : "Ver cómo queda el Word";
  };

  // Escala las páginas (21 cm) al ancho del panel.
  const ajustar = () => {
    if (!render) return;
    const pag = render.querySelector("section.docx");
    if (!pag) return;
    render.style.zoom = "";
    const ancho = pag.offsetWidth + 24;
    const z = Math.min(1, (hoja.clientWidth - 8) / ancho);
    render.style.zoom = String(Math.max(0.3, z));
  };
  new ResizeObserver(() => { if (visible()) ajustar(); }).observe(hoja);

  async function dibujar() {
    clearTimeout(timer);
    if (!document.body.contains(aside)) return;
    if (!visible()) { pendiente = true; return; }
    pendiente = false;
    const mio = ++turno;
    estado.textContent = "Actualizando…";
    try {
      const o = obtener();
      const [docx, blob] = await Promise.all([cargarDocxPreview(), generarWord(o.cot, o)]);
      if (mio !== turno) return;
      // Se dibuja aparte y se cambia de una vez, para que no parpadee ni salte el scroll.
      const nuevo = document.createElement("div");
      nuevo.className = "vista-render";
      await docx.renderAsync(blob, nuevo, nuevo, {
        className: "docx", inWrapper: true, ignoreWidth: false, ignoreHeight: false, breakPages: true,
        ignoreLastRenderedPageBreak: true, renderHeaders: true, renderFooters: true, renderFootnotes: true,
        useBase64URL: true, experimental: true,
      });
      if (mio !== turno) return;
      const top = hoja.scrollTop;
      hoja.replaceChildren(nuevo);
      render = nuevo;
      ajustar();
      hoja.scrollTop = top;
      const n = nuevo.querySelectorAll("section.docx").length;
      estado.textContent = n ? `${n} página${n === 1 ? "" : "s"} aprox.` : "";
    } catch (e) {
      if (mio !== turno) return;
      console.warn(e);
      estado.textContent = "";
      hoja.innerHTML = `<p class="vista-vacia err">No se pudo mostrar la vista preliminar: ${String(e.message || e).replace(/[<>&]/g, "")}</p>`;
    }
  }
  const actualizar = () => { clearTimeout(timer); if (!visible()) { pendiente = true; return; } timer = setTimeout(dibujar, ESPERA_MS); };

  const mostrar = (v) => {
    if (angosta()) { split.classList.toggle("vista-abierta", v); document.body.classList.toggle("vista-modal", v); }
    else { split.classList.toggle("sin-vista", !v); guardarOculta(!v); }
    pintarBoton();
    if (v && pendiente) dibujar(); else if (v) ajustar();
  };
  boton.addEventListener("click", () => mostrar(!visible()));
  aside.addEventListener("click", (e) => {
    const b = e.target.closest("[data-vista]"); if (!b) return;
    if (b.dataset.vista === "refrescar") dibujar(); else mostrar(false);
  });
  addEventListener("keydown", function esc(e) {
    if (!document.body.contains(aside)) { removeEventListener("keydown", esc); return; }
    if (e.key === "Escape" && angosta() && visible()) mostrar(false);
  });

  split.classList.toggle("sin-vista", leerOculta());
  document.body.classList.remove("vista-modal");
  pintarBoton();
  dibujar();
  return { actualizar };
}
