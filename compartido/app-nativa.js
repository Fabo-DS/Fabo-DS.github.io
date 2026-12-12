/*
 * Integración con la app nativa Android/iOS (Capacitor, carpeta /app-nativa/ del repo) y con la
 * app de escritorio para Windows (Electron, carpeta /app-windows/, expone window.AbsoluteEscritorio).
 *
 * La app es un WebView que carga este mismo sitio (https://documentos.abscontrol.cl), así
 * que todo lo publicado llega solo a la app. Este script sólo actúa dentro de la app:
 * en el navegador no hace nada.
 *
 *  - Descargas: el WebView no descarga enlaces blob:/data: con atributo download. Se
 *    interceptan y se envían al plugin nativo, que guarda en Descargas (Android) o abre
 *    la hoja de Compartir con "Guardar en Archivos" (iOS).
 *  - PDF recibidos desde otras apps ("Abrir con" / Compartir): el visor los lee con
 *    AbsoluteNativo.leerCompartido(id) (ver visor-pdf/app.js, parámetro ?compartido=).
 *
 * Se carga como script clásico: <script src="/compartido/app-nativa.js"></script>
 */
(() => {
  const cap = window.Capacitor;
  const capNativo = !!(cap && typeof cap.isNativePlatform === "function" && cap.isNativePlatform());
  const escritorio = window.AbsoluteEscritorio || null; // app de Windows (app-windows/preload.js)
  const enApp = capNativo || !!escritorio;
  const PLUGIN = "AbsoluteNativo";
  const TROZO = 3 * 1024 * 1024; // igual que el máximo del plugin nativo

  const llamar = (metodo, datos = {}) => {
    if (!capNativo) return Promise.reject(new Error("Sólo disponible en la app"));
    const p = cap.Plugins && cap.Plugins[PLUGIN];
    if (p && typeof p[metodo] === "function") return p[metodo](datos);
    return cap.nativePromise(PLUGIN, metodo, datos);
  };

  const aBase64 = (bytes) => {
    let s = "";
    for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(s);
  };
  const deBase64 = (b64) => {
    const s = atob(b64), out = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i);
    return out;
  };

  // Guarda un Blob/File con el plugin nativo (por trozos para no saturar el puente).
  async function guardarArchivo(blob, nombre) {
    const { id } = await llamar("crearArchivo");
    for (let desde = 0; desde < blob.size; desde += TROZO) {
      const trozo = new Uint8Array(await blob.slice(desde, desde + TROZO).arrayBuffer());
      await llamar("agregarTrozo", { id, datos: aBase64(trozo) });
    }
    return llamar("terminarArchivo", { id, nombre: nombre || "archivo", tipo: blob.type || "application/octet-stream" });
  }

  // Lee un PDF recibido desde otra app y lo devuelve como File.
  async function leerCompartido(id) {
    if (escritorio) {
      const r = await escritorio.leerCompartido(id);
      return new File([r.datos], r.nombre || "documento.pdf", { type: "application/pdf" });
    }
    const info = await llamar("archivoCompartido", { id });
    const partes = [];
    for (let desde = 0; ; desde += TROZO) {
      const r = await llamar("leerTrozo", { id, desde, largo: TROZO });
      partes.push(deBase64(r.datos || ""));
      if (r.fin || !r.datos) break;
    }
    return new File(partes, info.nombre || "documento.pdf", { type: "application/pdf" });
  }

  const plataforma = escritorio ? "windows" : capNativo ? (typeof cap.getPlatform === "function" ? cap.getPlatform() : "nativo") : "web";
  window.AbsoluteNativo = Object.freeze({ enApp, plataforma, guardarArchivo, leerCompartido });
  if (!enApp) return;

  document.documentElement.classList.add("app-nativa");
  // En Windows las descargas las maneja la propia app (cuadro "Guardar como").
  if (!capNativo) return;

  // En la app, compartir archivos lo resuelve guardarArchivo (la Web Share API con
  // archivos no siempre existe en el WebView): así el código cae en el enlace de descarga.
  if (navigator.canShare) {
    const original = navigator.canShare.bind(navigator);
    navigator.canShare = (datos) => (datos && datos.files ? false : original(datos));
  }

  // Intercepta los enlaces de descarga (a.click() programático incluido).
  document.addEventListener("click", (e) => {
    const a = e.target && e.target.closest && e.target.closest("a[download]");
    if (!a || !/^(blob|data):/.test(a.href)) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    const nombre = a.getAttribute("download") || "archivo";
    fetch(a.href)
      .then((r) => r.blob())
      .then((blob) => guardarArchivo(blob, nombre))
      .catch((err) => {
        console.error(err);
        alert("No se pudo guardar el archivo: " + (err && err.message ? err.message : err));
      });
  }, true);
})();
