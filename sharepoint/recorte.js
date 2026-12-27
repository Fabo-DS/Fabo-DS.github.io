// Recorte de pantalla (Agregar → Recorte de pantalla), sólo en computador.
//
//   recorteDisponible()                 true si el equipo permite capturar la pantalla.
//   capturarPantalla()                  pide pantalla, ventana o pestaña y devuelve un canvas con UNA imagen.
//                                       null si la persona cancela. Debe llamarse directo desde un clic.
//   archivoPegado(evento) / imagenPegada(archivo)   imagen de un Ctrl+V (p. ej. tras Win+Shift+S) y su canvas.
//   elegirZona(canvas, { donde, pegada })  abre #cropDlg para marcar la zona; devuelve el canvas recortado,
//                                       "repetir" (volver a capturar) o null si se cierra sin guardar.
//   rectDe(a, b, w, h) / moverRect / estirarRect   geometría en píxeles de la imagen (pruebas en Node).
//
// La captura se detiene apenas se toma la imagen: no queda nada compartiéndose.

const $ = (id) => document.getElementById(id);
const lim = (v, min, max) => Math.min(max, Math.max(min, v));

// ---------- geometría ----------
export function rectDe(a, b, w, h) {
  const x0 = Math.round(lim(Math.min(a.x, b.x), 0, w)), x1 = Math.round(lim(Math.max(a.x, b.x), 0, w));
  const y0 = Math.round(lim(Math.min(a.y, b.y), 0, h)), y1 = Math.round(lim(Math.max(a.y, b.y), 0, h));
  return { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
}
export const moverRect = (r, dx, dy, w, h) =>
  ({ ...r, x: Math.round(lim(r.x + dx, 0, w - r.w)), y: Math.round(lim(r.y + dy, 0, h - r.h)) });
// esquina: "nw" | "ne" | "sw" | "se". La esquina opuesta queda fija.
export function estirarRect(r, esquina, p, w, h) {
  const fija = { x: esquina.includes("w") ? r.x + r.w : r.x, y: esquina.includes("n") ? r.y + r.h : r.y };
  return rectDe(fija, p, w, h);
}

// ---------- captura ----------
// App de Windows: marca la zona directo sobre todas las pantallas (app-windows/main.js). La 1.0.6 (recortes)
// mostraba un cuadro para elegir y usa el camino del navegador; las anteriores no saben capturar.
export const appRecorta = () => typeof window.AbsoluteEscritorio?.recortar === "function";
export const appSinRecorte = () => !!window.AbsoluteEscritorio && !appRecorta() && !window.AbsoluteEscritorio.recortes;
export const enWindows = () => /Windows/.test(navigator.userAgent);

export const recorteDisponible = () => (appRecorta() || !!navigator.mediaDevices?.getDisplayMedia) && !matchMedia("(pointer: coarse)").matches;

const esperar = (ms) => new Promise((r) => setTimeout(r, ms));
export async function capturarPantalla() {
  const opts = { video: { width: { ideal: 7680 }, height: { ideal: 4320 }, cursor: "never" }, audio: false, selfBrowserSurface: "include", surfaceSwitching: "exclude", monitorTypeSurfaces: "include" };
  // Al elegir una ventana o pestaña, Chrome salta a ella: aquí se pide quedarse para marcar la zona.
  try {
    opts.controller = new CaptureController();
    opts.controller.setFocusBehavior("no-focus-change");
  } catch { /* navegador sin CaptureController */ }
  let stream;
  try { stream = await navigator.mediaDevices.getDisplayMedia(opts); }
  catch (e) {
    if (e.name === "AbortError" && window.AbsoluteEscritorio) return null; // app de Windows: cerró el cuadro sin elegir
    if (e.name === "NotAllowedError" && !/system/i.test(e.message)) return null; // canceló
    throw e.name === "NotAllowedError" ? new Error("el sistema no da permiso al navegador para ver la pantalla") : e;
  }
  const v = document.createElement("video");
  try {
    v.muted = true; v.playsInline = true; v.srcObject = stream;
    await v.play();
    // Deja que se cierre el cuadro de elección, para que no salga en la imagen.
    await esperar(500);
    if (!v.videoWidth) throw new Error("no llegó la imagen");
    const cv = document.createElement("canvas");
    cv.width = v.videoWidth; cv.height = v.videoHeight;
    cv.getContext("2d").drawImage(v, 0, 0);
    return cv;
  } finally {
    stream.getTracks().forEach((t) => t.stop());
    v.srcObject = null;
  }
}

// ---------- imagen pegada ----------
export function archivoPegado(e) {
  const cd = e.clipboardData;
  // Word y Excel copian texto y además una imagen: eso no es un recorte.
  if (!cd || cd.types.includes("text/plain")) return null;
  return [...cd.files].find((f) => /^image\/(png|jpe?g|bmp|webp)$/.test(f.type)) || null;
}
export async function imagenPegada(archivo) {
  const bmp = await createImageBitmap(archivo), cv = document.createElement("canvas");
  cv.width = bmp.width; cv.height = bmp.height;
  cv.getContext("2d").drawImage(bmp, 0, 0);
  bmp.close();
  return cv;
}

// ---------- elección de la zona ----------
const MIN = 5; // menos que esto (px de la imagen) es un clic, no una zona
export function elegirZona(captura, { donde = "", pegada = false } = {}) {
  const dlg = $("cropDlg"), marco = $("cropStage"), caja = $("cropBox"), guardar = $("cropSave");
  const W = captura.width, H = captura.height;
  // Una imagen pegada ya viene recortada: parte elegida entera, lista para guardar.
  let sel = pegada ? { x: 0, y: 0, w: W, h: H } : null, gesto = null, salida = null;
  captura.id = "cropImg";
  $("cropImg").replaceWith(captura);
  $("cropWhere").textContent = donde;
  $("cropRetry").hidden = pegada;

  const pintar = () => {
    const hay = !!sel && sel.w >= MIN && sel.h >= MIN;
    guardar.disabled = !hay;
    caja.hidden = !sel;
    marco.classList.toggle("con-zona", !!sel);
    $("cropMsg").textContent = hay ? `${sel.w} × ${sel.h} px` : "Arrastra sobre la imagen para marcar la zona";
    if (!sel) return;
    for (const [k, v] of [["left", sel.x / W], ["top", sel.y / H], ["width", sel.w / W], ["height", sel.h / H]]) caja.style[k] = v * 100 + "%";
  };
  const punto = (e) => {
    const r = captura.getBoundingClientRect();
    return { x: (e.clientX - r.left) * W / r.width, y: (e.clientY - r.top) * H / r.height };
  };
  const baja = (e) => {
    if (e.button !== 0) return;
    e.preventDefault();
    const p = punto(e), esquina = e.target.dataset?.esq;
    const entera = sel && sel.w === W && sel.h === H; // no hay hacia dónde moverla: se marca otra
    gesto = esquina ? { tipo: "estirar", esquina, base: sel } : e.target === caja && !entera ? { tipo: "mover", p, base: sel } : { tipo: "nueva", p };
    if (gesto.tipo === "nueva") sel = null;
    marco.setPointerCapture(e.pointerId);
    pintar();
  };
  const mueve = (e) => {
    if (!gesto) return;
    const p = punto(e);
    sel = gesto.tipo === "nueva" ? rectDe(gesto.p, p, W, H)
      : gesto.tipo === "mover" ? moverRect(gesto.base, p.x - gesto.p.x, p.y - gesto.p.y, W, H)
      : estirarRect(gesto.base, gesto.esquina, p, W, H);
    pintar();
  };
  const sube = () => {
    if (!gesto) return;
    gesto = null;
    if (sel && (sel.w < MIN || sel.h < MIN)) sel = null;
    pintar();
  };
  const terminar = (v) => { salida = v; dlg.close(); };
  const aceptar = () => {
    if (guardar.disabled) return;
    const cv = document.createElement("canvas");
    cv.width = sel.w; cv.height = sel.h;
    cv.getContext("2d").drawImage(captura, sel.x, sel.y, sel.w, sel.h, 0, 0, sel.w, sel.h);
    terminar(cv);
  };
  const tecla = (e) => { if (e.key === "Enter" && !e.target.closest("button")) { e.preventDefault(); aceptar(); } };

  return new Promise((res) => {
    const ac = new AbortController(), on = (el, ev, fn) => el.addEventListener(ev, fn, { signal: ac.signal });
    on(marco, "pointerdown", baja); on(marco, "pointermove", mueve); on(marco, "pointerup", sube); on(marco, "pointercancel", sube);
    on(caja, "dblclick", aceptar);
    on(guardar, "click", aceptar);
    on($("cropAll"), "click", () => { sel = { x: 0, y: 0, w: W, h: H }; pintar(); });
    on($("cropRetry"), "click", () => terminar("repetir"));
    on($("cropClose"), "click", () => terminar(null));
    on(dlg, "keydown", tecla);
    on(dlg, "close", () => {
      ac.abort();
      // La captura puede ser de varios megas: no se deja en la página.
      const vacio = document.createElement("canvas"); vacio.id = "cropImg"; captura.replaceWith(vacio);
      res(salida);
    });
    pintar();
    dlg.showModal();
    marco.focus();
  });
}
