// Hoja de una nota (pantalla), como el visor PDF: texto donde se toca, lápiz, destacador, goma,
// abrir espacio para anotar a mano, deshacer/rehacer, zoom y transcripción de reuniones en vivo.
// Los datos y su formato están en notas.js; aquí sólo se dibuja y se edita.
//
//   const hoja = new NotaLienzo(host, { editable, onCambio, onError });
//   hoja.cargar(doc, trans);  …  hoja.doc / hoja.trans;  hoja.destruir();
//
// Lápiz y dedos (Tab S9 con S Pen y celulares): en cuanto se usa un lápiz, sólo el lápiz dibuja y el
// dedo desplaza la hoja (así la palma no raya). Sin lápiz, un dedo dibuja y dos dedos desplazan.
// El botón lateral del lápiz borra mientras se mantiene presionado, con cualquier herramienta.

import {
  ANCHO, RENGLON, MAS_HOJA, docVacio, nuevoId, empaquetar, desempaquetar, simplificar,
  tocaTrazo, tocaTexto, abrirEspacio, fondoContenido, altoTexto,
} from "./notas.js";
import { trazoSuave } from "/compartido/pdf-comentarios.js";
import { Transcriptor, soportaTranscripcion, fuentesDisponibles, entradasAudio, FUENTES } from "/compartido/transcribir.js";

const ic = (n) => window.absIc(n);
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const NS = "http://www.w3.org/2000/svg";
const HIST_MAX = 30;
// Agrega puntos en los tramos largos antes de suavizar: así las rectas siguen rectas y sólo se
// redondean las esquinas (el suavizado pasa por los puntos medios entre puntos).
function densificar(P, paso = 6) {
  const out = [];
  P.forEach((p, i) => {
    if (i) {
      const [ax, ay] = P[i - 1], n = Math.floor(Math.hypot(p[0] - ax, p[1] - ay) / paso);
      for (let j = 1; j < n; j++) out.push([ax + ((p[0] - ax) * j) / n, ay + ((p[1] - ay) * j) / n]);
    }
    out.push(p);
  });
  return out;
}
export const curva = (P) => trazoSuave(densificar(P), (p) => p, 1);

export const COLORES = {
  ink: ["#1f2937", "#1d4ed8", "#dc2626", "#15803d", "#ea580c", "#7c3aed"],
  hl: ["#facc15", "#4ade80", "#f472b6", "#38bdf8", "#fb923c"],
  text: ["#1f2937", "#1d4ed8", "#dc2626", "#15803d", "#ea580c", "#7c3aed"],
};
const GROSORES = { ink: [["Fino", 2], ["Medio", 3.5], ["Grueso", 6]], hl: [["Fino", 12], ["Medio", 20], ["Grueso", 32]] };
const TAMANOS = [["Pequeño", 15], ["Normal", 20], ["Grande", 28], ["Título", 38]];
const HERRAMIENTAS = [
  ["text", "type", "Texto: toca donde quieras empezar a escribir"],
  ["ink", "pen", "Lápiz"],
  ["hl", "marker", "Destacador"],
  ["eraser", "eraser", "Goma: pasa por encima de un trazo o de un texto para borrarlo"],
  ["space", "space", "Espacio: toca y arrastra hacia abajo para abrir espacio en blanco (hacia arriba lo cierra)"],
];
const PREFS_KEY = "notas.prefs";
const PEN_KEY = "notas.lapiz";
const FUENTE_KEY = "notas.fuente";
const MIC_KEY = "notas.micId";
const ZOOMS = [1, 1.25, 1.5, 2, 2.5, 3];

function cargarPrefs() {
  const def = { tool: "text", ink: { c: COLORES.ink[0], w: 3.5 }, hl: { c: COLORES.hl[0], w: 20 }, text: { c: COLORES.text[0], fs: 20 } };
  try { const p = JSON.parse(localStorage.getItem(PREFS_KEY) || "{}"); return { ...def, ...p, ink: { ...def.ink, ...p.ink }, hl: { ...def.hl, ...p.hl }, text: { ...def.text, ...p.text } }; }
  catch { return def; }
}
const horaCorta = (iso) => { try { return new Date(iso).toLocaleTimeString("es", { hour: "2-digit", minute: "2-digit" }); } catch { return ""; } };

export class NotaLienzo {
  // teams = getToken(scopes) de Microsoft 365 para traer la transcripción oficial de Teams (null = sin botón).
  constructor(host, { editable = true, onCambio = () => {}, onError = () => {}, teams = null } = {}) {
    Object.assign(this, { host, editable, onCambio, onError, teams });
    this.prefs = cargarPrefs();
    if (!editable) this.prefs.tool = null;
    this.penSeen = (() => { try { return localStorage.getItem(PEN_KEY) === "1"; } catch { return false; } })();
    this.d = docVacio(); this.t = [];
    this.hist = []; this.fut = [];
    this.zoom = 1; this.s = 1;
    this.textoAntes = null;
    this.parcial = "";
    this._construir();
  }

  get doc() { return this.d; }
  get trans() { return this.t; }

  cargar(doc, trans) {
    this.d = { ...docVacio(), ...(doc || {}) };
    this.d.textos = [...(this.d.textos || [])]; this.d.trazos = [...(this.d.trazos || [])];
    this.d.h = Math.max(this.d.h || 0, Math.ceil(fondoContenido(this.d) + RENGLON * 2));
    this.t = [...(trans || [])];
    this.hist = []; this.fut = [];
    this._render(); this._renderTrans(); this._estadoHist();
    this.el.panel.hidden = !this.t.length || matchMedia("(max-width: 720px)").matches;
    this._estadoTransBtn();
    this.el.scroll.scrollTop = 0;
  }

  destruir() {
    this.tr?.detener();
    this.ro?.disconnect();
    removeEventListener("keydown", this._teclas);
    this.host.innerHTML = "";
  }

  // ---------- construcción ----------
  _construir() {
    const ed = this.editable;
    this.host.innerHTML = `
      <div class="nl${ed ? "" : " ro"}">
        <div class="nl-bar" role="toolbar" aria-label="Herramientas de la nota">
          ${ed ? `<span class="nl-grp">
            <button type="button" class="nl-b" data-act="undo" title="Deshacer (Ctrl+Z)" aria-label="Deshacer" disabled>${ic("undo")}</button>
            <button type="button" class="nl-b" data-act="redo" title="Rehacer (Ctrl+Y)" aria-label="Rehacer" disabled>${ic("redo")}</button>
          </span>
          <span class="nl-grp nl-tools" role="group" aria-label="Herramientas">
            ${HERRAMIENTAS.map(([t, i, tit]) => `<button type="button" class="nl-b" data-tool="${t}" title="${esc(tit)}" aria-label="${esc(tit.split(":")[0])}" aria-pressed="false">${ic(i)}</button>`).join("")}
          </span>
          <span class="nl-grp"><button type="button" class="nl-b nl-color" data-act="color" title="Color y grosor" aria-label="Color y grosor" aria-haspopup="true"><span class="nl-dot"></span></button></span>` : ""}
          <span class="nl-grp nl-zoom">
            <button type="button" class="nl-b" data-act="zout" title="Alejar" aria-label="Alejar">${ic("minus")}</button>
            <span class="nl-zl">100%</span>
            <button type="button" class="nl-b" data-act="zin" title="Acercar" aria-label="Acercar">${ic("plus")}</button>
          </span>
          <span class="nl-fill"></span>
          <button type="button" class="nl-b nl-mic" data-act="mic" title="Transcribir la reunión en vivo">${ic("mic")}<span class="nl-micl">Transcribir</span></button>
        </div>
        <div class="nl-main">
          <div class="nl-scroll">
            <div class="nl-sheet">
              <svg class="nl-ink" xmlns="${NS}" aria-hidden="true"></svg>
              <div class="nl-texts"></div>
              <div class="nl-guide" hidden></div>
            </div>
            ${ed ? `<button type="button" class="nl-more" data-act="more">${ic("plus")} Más hoja</button>` : ""}
          </div>
          <aside class="nl-panel" hidden aria-label="Transcripción">
            <div class="nl-ph">
              <span class="nl-pt">${ic("mic")} Transcripción</span>
              <span class="nl-rec" hidden><span class="nl-recdot"></span>Escuchando</span>
              <span class="nl-fill"></span>
              <button type="button" class="nl-b" data-act="close-panel" title="Ocultar la transcripción" aria-label="Ocultar la transcripción">${ic("x")}</button>
            </div>
            <div class="nl-plist" aria-live="polite"></div>
            <div class="nl-pmsg" role="status"></div>
            ${ed && fuentesDisponibles().length > 1 ? `<label class="nl-fuente">Audio <select data-fuente aria-label="Fuente de audio">${fuentesDisponibles().map((f) => `<option value="${f}">${FUENTES[f]}</option>`).join("")}</select></label>
              <label class="nl-fuente nl-entrada" hidden>Entrada <select data-mic aria-label="Entrada de audio"><option value="">Micrófono predeterminado</option></select></label>` : ""}
            <div class="nl-pacts">
              ${ed ? `<button type="button" class="btn primary nl-startstop" data-act="toggle-rec">${ic("mic")} Empezar</button>` : ""}
              ${ed && this.teams ? `<button type="button" class="btn ghost" data-act="teams" title="Trae la transcripción oficial de una reunión de Teams, con el nombre de quien habla">Traer de Teams</button>` : ""}
              <button type="button" class="btn ghost" data-act="copy">Copiar</button>
              ${ed ? `<button type="button" class="btn ghost" data-act="to-sheet" title="Agrega la transcripción como texto al final de la hoja">Pasar a la hoja</button>` : ""}
            </div>
          </aside>
        </div>
      </div>`;
    const q = (s) => this.host.querySelector(s);
    this.el = {
      root: q(".nl"), bar: q(".nl-bar"), scroll: q(".nl-scroll"), sheet: q(".nl-sheet"), svg: q(".nl-ink"), texts: q(".nl-texts"),
      guide: q(".nl-guide"), panel: q(".nl-panel"), plist: q(".nl-plist"), pmsg: q(".nl-pmsg"), rec: q(".nl-rec"), zl: q(".nl-zl"),
      mic: q(".nl-mic"), startstop: q(".nl-startstop"), dot: q(".nl-dot"),
    };
    this.el.bar.addEventListener("click", (e) => this._clicBarra(e));
    this.el.panel.addEventListener("click", (e) => this._clicBarra(e));
    this.host.querySelector(".nl-more")?.addEventListener("click", () => this._masHoja());
    const fuente = this.host.querySelector("[data-fuente]");
    if (fuente) {
      fuente.value = this._fuente();
      fuente.addEventListener("change", () => {
        try { localStorage.setItem(FUENTE_KEY, fuente.value); } catch { /* sin almacenamiento */ }
        this.el.pmsg.textContent = this._ayudaFuente(fuente.value);
        this._verEntrada();
      });
      const mic = this.host.querySelector("[data-mic]");
      mic.addEventListener("change", () => {
        try { localStorage.setItem(MIC_KEY, mic.value); } catch { /* sin almacenamiento */ }
        const op = mic.selectedOptions[0];
        if (op?.dataset.salida) this.el.pmsg.textContent = "Esta entrada trae lo que suena en el notebook: se transcribe la reunión aunque uses la app de Teams.";
      });
      this._llenarEntradas();
      navigator.mediaDevices?.addEventListener?.("devicechange", () => this._llenarEntradas());
    }
    this.el.sheet.addEventListener("pointerdown", (e) => { if (e.pointerType === "pen") this.penDown = true; this._down(e); });
    for (const t of ["pointerup", "pointercancel"]) this.el.sheet.addEventListener(t, (e) => { if (e.pointerType === "pen") this.penDown = false; });
    this.el.sheet.addEventListener("contextmenu", (e) => { if (e.pointerType === "pen" || this.ultimo === "pen") e.preventDefault(); });
    this._dosDedos();
    this.el.texts.addEventListener("input", (e) => this._textoEditado(e));
    this.el.texts.addEventListener("focusin", (e) => { if (e.target.matches(".nl-tx")) { this.textoAntes = JSON.stringify(this.d); e.target.parentElement.classList.add("on"); } });
    this.el.texts.addEventListener("focusout", (e) => { if (e.target.matches(".nl-tx")) this._textoFin(e.target); });
    this._teclas = (e) => {
      if (!this.host.isConnected || !this.host.offsetParent || !this.editable) return;
      if (e.target.closest?.(".nl-tx, input, textarea")) return;
      const k = e.key.toLowerCase();
      if ((e.ctrlKey || e.metaKey) && k === "z") { e.preventDefault(); e.shiftKey ? this.rehacer() : this.deshacer(); }
      else if ((e.ctrlKey || e.metaKey) && k === "y") { e.preventDefault(); this.rehacer(); }
    };
    addEventListener("keydown", this._teclas);
    this.ro = new ResizeObserver(() => this._medir());
    this.ro.observe(this.el.scroll);
    this._herramienta(this.prefs.tool);
    this._estadoTransBtn();
  }

  _clicBarra(e) {
    const b = e.target.closest("button");
    if (!b) return;
    if (b.dataset.tool) return this._herramienta(b.dataset.tool);
    switch (b.dataset.act) {
      case "undo": return this.deshacer();
      case "redo": return this.rehacer();
      case "color": return this._popColor(b);
      case "zin": return this._zoom(+1);
      case "zout": return this._zoom(-1);
      case "mic": return this._clicMic();
      case "toggle-rec": return this.tr?.activo ? this.tr.detener() : this._empezarTrans();
      case "close-panel": this.el.panel.hidden = true; return this._estadoTransBtn();
      case "copy": return this._copiarTrans();
      case "teams": return this._elegirReunion();
      case "to-sheet": return this._transAHoja();
    }
  }

  _herramienta(t) {
    if (!this.editable) t = null;
    this.prefs.tool = t;
    this._guardarPrefs();
    for (const b of this.el.bar.querySelectorAll("[data-tool]")) b.setAttribute("aria-pressed", String(b.dataset.tool === t));
    this.el.root.dataset.tool = t || "";
    this._tactil();
    // Con la herramienta Texto los cuadros se pueden editar; con las demás se dibuja encima.
    for (const el of this.el.texts.querySelectorAll(".nl-tx")) this._editableTexto(el);
    const k = t === "hl" ? "hl" : t === "text" ? "text" : "ink";
    if (this.el.dot) {
      this.el.dot.style.background = this.prefs[k].c;
      this.el.dot.closest("button").disabled = !(t === "ink" || t === "hl" || t === "text");
    }
  }
  _editableTexto(el) {
    const on = this.editable && this.prefs.tool === "text";
    if (on) el.setAttribute("contenteditable", "plaintext-only"); else el.removeAttribute("contenteditable");
    // Navegadores sin "plaintext-only" lo ignoran: se usa "true" y se lee innerText.
    if (on && el.contentEditable !== "plaintext-only") el.contentEditable = "true";
  }
  // touch-action de la hoja: con herramienta de dibujo la hoja maneja todos los toques (touch-action: none),
  // como el visor PDF. Chrome en Android aplica touch-action también al S Pen: si el navegador pudiera
  // desplazar, cada trazo del lápiz se cancelaría como desplazamiento. El dedo desplaza a mano (_dosDedos).
  _tactil() {
    const t = this.prefs.tool, dibuja = t === "ink" || t === "hl" || t === "eraser" || t === "space";
    this.el.sheet.classList.toggle("tool-draws", !!dibuja);
  }
  _guardarPrefs() { try { localStorage.setItem(PREFS_KEY, JSON.stringify(this.prefs)); } catch { /* sin almacenamiento */ } }

  // ---------- tamaño y zoom ----------
  _medir() {
    const disp = this.el.scroll.clientWidth - 24;
    const base = Math.max(240, Math.min(disp, 900));
    const w = Math.round(base * this.zoom);
    this.s = w / ANCHO;
    this.el.sheet.style.width = w + "px";
    this.el.sheet.style.setProperty("--s", this.s);
    this.el.sheet.style.height = Math.round(this.d.h * this.s) + "px";
    this.el.zl.textContent = Math.round(this.zoom * 100) + "%";
    for (const el of this.el.texts.querySelectorAll(".nl-tx")) this._medirTexto(el);
  }
  _zoom(dir) {
    const i = Math.max(0, Math.min(ZOOMS.length - 1, ZOOMS.indexOf(this.zoom) + dir));
    if (ZOOMS[i] === this.zoom) return;
    const sc = this.el.scroll, cy = (sc.scrollTop + sc.clientHeight / 2) / sc.scrollHeight, cx = (sc.scrollLeft + sc.clientWidth / 2) / sc.scrollWidth;
    this.zoom = ZOOMS[i];
    this._medir();
    sc.scrollTop = cy * sc.scrollHeight - sc.clientHeight / 2;
    sc.scrollLeft = cx * sc.scrollWidth - sc.clientWidth / 2;
  }

  // ---------- dibujo de la hoja ----------
  _render() {
    this.el.svg.setAttribute("viewBox", `0 0 ${ANCHO} ${this.d.h}`);
    this.el.svg.innerHTML = this.d.trazos.map((tr) => this._pathHtml(tr)).join("");
    this.el.texts.innerHTML = "";
    for (const t of this.d.textos) this.el.texts.appendChild(this._textoEl(t));
    this._medir();
  }
  _pathHtml(tr) {
    const d = curva(desempaquetar(tr.p));
    const hl = tr.k === "hl";
    return `<path data-id="${esc(tr.id)}" class="${hl ? "hl" : "ink"}" d="${d}" stroke="${esc(tr.c)}" stroke-width="${tr.w}"${hl ? ' stroke-opacity=".38"' : ""}/>`;
  }
  _textoEl(t) {
    // Caja posicionada (.nl-txw) con el asa para moverla y el texto editable (.nl-tx) adentro.
    const w = document.createElement("div");
    w.className = "nl-txw"; w.dataset.id = t.id;
    w.style.cssText = `left:calc(var(--s) * ${t.x}px);top:calc(var(--s) * ${t.y}px);width:calc(var(--s) * ${t.w}px)`;
    const el = document.createElement("div");
    el.className = "nl-tx"; el.dataset.id = t.id;
    el.style.cssText = `font-size:calc(var(--s) * ${t.fs}px);color:${t.c}`;
    el.textContent = t.t || "";
    el.spellcheck = true;
    el.setAttribute("aria-label", "Texto de la nota");
    this._editableTexto(el);
    const grip = document.createElement("span");
    grip.className = "nl-grip"; grip.title = "Arrastra para mover el texto";
    grip.innerHTML = ic("move");
    grip.addEventListener("pointerdown", (e) => this._moverTexto(e, el));
    w.append(grip, el);
    return w;
  }
  _medirTexto(el) {
    const t = this.d.textos.find((x) => x.id === el.dataset.id);
    if (t && this.s) t.h = Math.round(el.offsetHeight / this.s);
  }
  _ajustarAlto(y) {
    if (y < this.d.h - RENGLON * 3) return;
    this.d.h = Math.ceil(y + MAS_HOJA / 2);
    this.el.svg.setAttribute("viewBox", `0 0 ${ANCHO} ${this.d.h}`);
    this.el.sheet.style.height = Math.round(this.d.h * this.s) + "px";
  }
  _masHoja() {
    const antes = JSON.stringify(this.d);
    this.d.h += MAS_HOJA;
    this._commit(antes, false);
    this._medir();
    this.el.scroll.scrollTo({ top: this.el.scroll.scrollHeight, behavior: "smooth" });
  }

  // ---------- historial ----------
  _commit(antes, render = true) {
    if (antes === JSON.stringify(this.d)) return;
    this.hist.push(antes); if (this.hist.length > HIST_MAX) this.hist.shift();
    this.fut = [];
    if (render) this._render();
    this._estadoHist();
    this.onCambio();
  }
  deshacer() { this._viaje(this.hist, this.fut); }
  rehacer() { this._viaje(this.fut, this.hist); }
  _viaje(de, a) {
    if (!de.length) return;
    document.activeElement?.blur?.();
    a.push(JSON.stringify(this.d));
    this.d = JSON.parse(de.pop());
    this._render(); this._estadoHist(); this.onCambio();
  }
  _estadoHist() {
    const u = this.el.bar.querySelector('[data-act="undo"]'), r = this.el.bar.querySelector('[data-act="redo"]');
    if (u) u.disabled = !this.hist.length;
    if (r) r.disabled = !this.fut.length;
  }

  // ---------- puntero ----------
  _pt(e) {
    const r = this.el.sheet.getBoundingClientRect();
    return [(e.clientX - r.left) / this.s, (e.clientY - r.top) / this.s];
  }
  _down(e) {
    this.ultimo = e.pointerType;
    if (!this.editable) return;
    if (e.pointerType === "pen" && !this.penSeen) {
      this.penSeen = true;
      try { localStorage.setItem(PEN_KEY, "1"); } catch { /* sin almacenamiento */ }
      this._tactil();
    }
    const borraLapiz = e.pointerType === "pen" && !!((e.buttons & 2) || (e.buttons & 32) || e.button === 2 || e.button === 5);
    const tool = borraLapiz ? "eraser" : this.prefs.tool;
    if (!tool) return;
    // Con lápiz detectado, el dedo sólo desplaza (no raya con la palma). La herramienta Texto sí acepta el dedo.
    if (e.pointerType === "touch" && (this.penSeen || this.dedos >= 2) && tool !== "text") return;
    if (e.button > 0 && !borraLapiz) return;
    if (tool === "text") return this._toqueTexto(e);
    if (e.target.closest(".nl-grip")) return;
    e.preventDefault();
    document.activeElement?.matches?.(".nl-tx") && document.activeElement.blur();
    if (tool === "eraser") return this._goma(e);
    if (tool === "space") return this._espacio(e);
    return this._trazo(e, tool);
  }
  _capturar(e, move, up) {
    const el = this.el.sheet;
    try { el.setPointerCapture(e.pointerId); } catch { /* sin captura */ }
    const fin = (ev) => {
      if (ev.pointerId !== e.pointerId) return;
      el.removeEventListener("pointermove", mv); el.removeEventListener("pointerup", fin); el.removeEventListener("pointercancel", fin);
      this.cancelar = null;
      up(ev, ev.type === "pointercancel");
    };
    const mv = (ev) => { if (ev.pointerId === e.pointerId) move(ev); };
    el.addEventListener("pointermove", mv); el.addEventListener("pointerup", fin); el.addEventListener("pointercancel", fin);
    // Un segundo dedo anula lo que hacía el primero.
    this.cancelar = () => {
      el.removeEventListener("pointermove", mv); el.removeEventListener("pointerup", fin); el.removeEventListener("pointercancel", fin);
      this.cancelar = null; up(null, true);
    };
  }

  _trazo(e, tool) {
    const pr = this.prefs[tool === "hl" ? "hl" : "ink"];
    const pts = [this._pt(e)];
    const path = document.createElementNS(NS, "path");
    path.setAttribute("class", tool === "hl" ? "hl" : "ink");
    path.setAttribute("stroke", pr.c); path.setAttribute("stroke-width", pr.w);
    if (tool === "hl") path.setAttribute("stroke-opacity", ".38");
    this.el.svg.appendChild(path);
    let frame = 0;
    const pintar = () => { frame = 0; path.setAttribute("d", curva(pts) || `M${pts[0][0]} ${pts[0][1]} l0.01 0`); };
    pintar();
    this._capturar(e, (ev) => {
      const evs = ev.getCoalescedEvents?.() || [];
      let nuevo = false;
      for (const ce of evs.length ? evs : [ev]) {
        const p = this._pt(ce), l = pts[pts.length - 1];
        if (Math.hypot(p[0] - l[0], p[1] - l[1]) * this.s < 1.5) continue;
        pts.push(p); nuevo = true;
        this._ajustarAlto(p[1]);
      }
      if (nuevo && !frame) frame = requestAnimationFrame(pintar);
    }, (ev, cancelado) => {
      if (frame) cancelAnimationFrame(frame);
      if (cancelado) { path.remove(); return; }
      const antes = JSON.stringify(this.d);
      const P = simplificar(pts.map(([x, y]) => [Math.max(0, Math.min(ANCHO, x)), Math.max(0, y)]), tool === "hl" ? 1 : 0.5);
      const tr = { id: nuevoId(), k: tool === "hl" ? "hl" : "ink", c: pr.c, w: pr.w, p: empaquetar(P.length > 1 ? P : [P[0], P[0]]) };
      this.d.trazos.push(tr);
      path.outerHTML = this._pathHtml(tr);
      this._commit(antes, false);
    });
  }

  _goma(e) {
    const gone = new Set(), goneTx = new Set(), r = 10 / Math.max(this.s, 0.3);
    const frotar = (ev) => {
      const [x, y] = this._pt(ev);
      for (const tr of this.d.trazos) {
        if (gone.has(tr.id) || !tocaTrazo(tr, x, y, r)) continue;
        gone.add(tr.id);
        this.el.svg.querySelector(`[data-id="${CSS.escape(tr.id)}"]`)?.classList.add("erasing");
      }
      for (const t of this.d.textos) {
        if (goneTx.has(t.id) || !tocaTexto(t, x, y)) continue;
        goneTx.add(t.id);
        this.el.texts.querySelector(`.nl-txw[data-id="${CSS.escape(t.id)}"]`)?.classList.add("erasing");
      }
    };
    frotar(e);
    this._capturar(e, frotar, (ev, cancelado) => {
      if (cancelado) { this._render(); return; }
      if (!gone.size && !goneTx.size) return;
      const antes = JSON.stringify(this.d);
      this.d.trazos = this.d.trazos.filter((t) => !gone.has(t.id));
      this.d.textos = this.d.textos.filter((t) => !goneTx.has(t.id));
      this._commit(antes);
    });
  }

  _espacio(e) {
    const [, y0] = this._pt(e), g = this.el.guide;
    let dy = 0;
    const mostrar = () => {
      g.hidden = false;
      const a = Math.min(y0, y0 + dy), b = Math.max(y0, y0 + dy);
      g.style.top = a * this.s + "px"; g.style.height = Math.max(2, (b - a) * this.s) + "px";
      g.classList.toggle("cerrar", dy < 0);
      g.textContent = Math.abs(dy) > 12 ? (dy > 0 ? "Abrir espacio" : "Cerrar espacio") : "";
    };
    mostrar();
    this._capturar(e, (ev) => { dy = this._pt(ev)[1] - y0; this._ajustarAlto(y0 + dy); mostrar(); }, (ev, cancelado) => {
      g.hidden = true;
      if (cancelado || Math.abs(dy) < 6) return;
      const antes = JSON.stringify(this.d);
      this.d = abrirEspacio(this.d, y0, dy).doc;
      this._commit(antes);
    });
  }

  // ---------- texto ----------
  _toqueTexto(e) {
    const tx = e.target.closest(".nl-txw");
    if (tx) return; // el navegador pone el cursor dentro del cuadro
    const x0 = e.clientX, y0 = e.clientY, p = this._pt(e);
    let movio = false;
    const mv = (ev) => { if (Math.hypot(ev.clientX - x0, ev.clientY - y0) > 10) movio = true; };
    const up = (ev) => {
      this.el.sheet.removeEventListener("pointermove", mv);
      this.el.sheet.removeEventListener("pointerup", up); this.el.sheet.removeEventListener("pointercancel", up);
      if (ev.type === "pointercancel" || movio) return; // el dedo desplazó la hoja
      // Si había un cuadro abierto, el primer toque fuera sólo lo cierra.
      if (this.textoAbierto) { this.textoAbierto = false; return; }
      ev.preventDefault();
      this._nuevoTexto(p[0], p[1]);
    };
    this.el.sheet.addEventListener("pointermove", mv);
    this.el.sheet.addEventListener("pointerup", up);
    this.el.sheet.addEventListener("pointercancel", up);
  }
  _nuevoTexto(x, y, texto = "") {
    const pr = this.prefs.text;
    x = Math.max(8, Math.min(x, ANCHO - 80));
    const t = { id: nuevoId(), x: Math.round(x), y: Math.max(0, pr.fs <= 24 ? Math.floor(y / RENGLON) * RENGLON : Math.round(y - pr.fs * 0.75)), w: Math.round(Math.min(ANCHO - 16 - x, 640)), fs: pr.fs, c: pr.c, t: texto };
    this.d.textos.push(t);
    const el = this._textoEl(t).querySelector(".nl-tx");
    this.el.texts.appendChild(el.parentElement);
    this._medirTexto(el);
    this._ajustarAlto(t.y + altoTexto(t));
    this.nuevoTx = t.id;
    el.focus();
    return el;
  }
  _textoEditado(e) {
    const el = e.target.closest(".nl-tx");
    const t = el && this.d.textos.find((x) => x.id === el.dataset.id);
    if (!t) return;
    t.t = this._leerTexto(el);
    this._medirTexto(el);
    this._ajustarAlto(t.y + altoTexto(t));
    this.onCambio();
  }
  _leerTexto(el) { return el.innerText.replace(/\u00a0/g, " ").replace(/\n$/, ""); }
  _textoFin(el) {
    el.parentElement?.classList.remove("on");
    const t = this.d.textos.find((x) => x.id === el.dataset.id);
    // Tocar fuera de un texto escrito sólo lo cierra (no abre otro al lado).
    if (t && String(t.t || "").trim()) { this.textoAbierto = true; setTimeout(() => { this.textoAbierto = false; }, 350); }
    if (t && !String(t.t || "").trim()) {
      // Cuadro vacío: se quita sin dejar rastro en el historial si era nuevo.
      this.d.textos = this.d.textos.filter((x) => x.id !== t.id);
      el.parentElement?.remove();
      if (this.nuevoTx === t.id) { this.nuevoTx = null; this.textoAntes = null; return; }
    }
    this.nuevoTx = null;
    if (this.textoAntes) { const a = this.textoAntes; this.textoAntes = null; this._commit(a, false); }
  }
  _moverTexto(e, el) {
    if (!this.editable || this.prefs.tool !== "text") return;
    e.preventDefault(); e.stopPropagation();
    const t = this.d.textos.find((x) => x.id === el.dataset.id);
    if (!t) return;
    const antes = this.textoAntes || JSON.stringify(this.d);
    const [sx, sy] = this._pt(e), ox = t.x, oy = t.y;
    const grip = e.currentTarget;
    try { grip.setPointerCapture(e.pointerId); } catch { /* sin captura */ }
    const mv = (ev) => {
      const [x, y] = this._pt(ev);
      t.x = Math.round(Math.max(0, Math.min(ANCHO - 40, ox + x - sx))); t.y = Math.round(Math.max(0, oy + y - sy));
      el.parentElement.style.left = `calc(var(--s) * ${t.x}px)`; el.parentElement.style.top = `calc(var(--s) * ${t.y}px)`;
      this._ajustarAlto(t.y + altoTexto(t));
    };
    const up = () => {
      grip.removeEventListener("pointermove", mv); grip.removeEventListener("pointerup", up); grip.removeEventListener("pointercancel", up);
      if (!this.textoAntes) this._commit(antes, false); else this.onCambio();
    };
    grip.addEventListener("pointermove", mv); grip.addEventListener("pointerup", up); grip.addEventListener("pointercancel", up);
  }

  // ---------- desplazar con los dedos (con herramienta de dibujo la hoja no deja desplazar al navegador) ----------
  // Dos dedos siempre desplazan. Con lápiz detectado, un dedo también (el lápiz dibuja), salvo mientras el
  // lápiz está apoyado (la palma no mueve la hoja). Los toques del lápiz (touchType "stylus") no cuentan.
  _dosDedos() {
    const sc = this.el.scroll;
    let ult = null;
    this.dedos = 0;
    const reales = (e) => [...e.touches].filter((t) => t.touchType !== "stylus");
    const centro = (t) => t.length >= 2 ? { x: (t[0].clientX + t[1].clientX) / 2, y: (t[0].clientY + t[1].clientY) / 2 } : { x: t[0].clientX, y: t[0].clientY };
    const desplaza = (t) => t.length >= 2 || (t.length === 1 && this.penSeen && !this.penDown);
    this.el.sheet.addEventListener("touchstart", (e) => {
      const t = reales(e);
      this.dedos = t.length;
      if (t.length >= 2) this.cancelar?.();
      ult = t.length && desplaza(t) ? centro(t) : null;
    }, { passive: true });
    this.el.sheet.addEventListener("touchmove", (e) => {
      if (!this.el.sheet.classList.contains("tool-draws")) return; // sin herramienta desplaza el navegador
      const t = reales(e);
      if (!t.length || !desplaza(t)) { ult = null; return; }
      const c = centro(t);
      if (ult) { sc.scrollLeft -= c.x - ult.x; sc.scrollTop -= c.y - ult.y; }
      ult = c;
    }, { passive: true });
    const fin = (e) => { const t = reales(e); this.dedos = t.length; ult = t.length && desplaza(t) ? centro(t) : null; };
    this.el.sheet.addEventListener("touchend", fin, { passive: true });
    this.el.sheet.addEventListener("touchcancel", fin, { passive: true });
  }

  // ---------- color y grosor ----------
  _popColor(btn) {
    this.host.querySelector(".nl-pop")?.remove();
    const tool = this.prefs.tool, k = tool === "hl" ? "hl" : tool === "text" ? "text" : "ink", pr = this.prefs[k];
    const pop = document.createElement("div");
    pop.className = "nl-pop"; pop.setAttribute("role", "dialog"); pop.setAttribute("aria-label", "Color y grosor");
    const opciones = k === "text" ? TAMANOS.map(([n, v]) => `<button type="button" data-fs="${v}" aria-pressed="${pr.fs === v}">${n}</button>`)
      : GROSORES[k].map(([n, v]) => `<button type="button" data-w="${v}" aria-pressed="${pr.w === v}"><span class="nl-line" style="height:${Math.max(2, Math.min(14, v / (k === "hl" ? 2.3 : 1)))}px"></span>${n}</button>`);
    pop.innerHTML = `<div class="nl-cols">${COLORES[k].map((c) => `<button type="button" class="nl-cc" data-c="${c}" style="--c:${c}" aria-label="Color ${c}" aria-pressed="${pr.c === c}"></button>`).join("")}</div>
      <div class="nl-opts">${opciones.join("")}</div>`;
    this.el.root.appendChild(pop);
    const rb = btn.getBoundingClientRect(), rr = this.el.root.getBoundingClientRect();
    pop.style.left = Math.max(8, Math.min(rb.left - rr.left, rr.width - pop.offsetWidth - 8)) + "px";
    pop.style.top = rb.bottom - rr.top + 6 + "px";
    pop.addEventListener("pointerdown", (e) => e.preventDefault()); // no quita el foco del texto que se está escribiendo
    pop.addEventListener("click", (e) => {
      const b = e.target.closest("button");
      if (!b) return;
      if (b.dataset.c) pr.c = b.dataset.c;
      if (b.dataset.w) pr.w = +b.dataset.w;
      if (b.dataset.fs) pr.fs = +b.dataset.fs;
      this._guardarPrefs(); this._herramienta(tool);
      // Si hay un texto abierto, el cambio se aplica a ese texto.
      const el = document.activeElement?.closest?.(".nl-tx"), t = el && this.d.textos.find((x) => x.id === el.dataset.id);
      if (t && k === "text") {
        t.c = pr.c; t.fs = pr.fs;
        el.style.color = t.c; el.style.fontSize = `calc(var(--s) * ${t.fs}px)`;
        this._medirTexto(el); this.onCambio();
      }
      for (const x of pop.querySelectorAll("button")) x.setAttribute("aria-pressed", String(x === b || (x.dataset.c && x.dataset.c === pr.c) || (x.dataset.w && +x.dataset.w === pr.w) || (x.dataset.fs && +x.dataset.fs === pr.fs)));
      if (b.dataset.w || b.dataset.fs) pop.remove();
    });
    setTimeout(() => document.addEventListener("pointerdown", function off(ev) {
      if (!pop.contains(ev.target)) { pop.remove(); document.removeEventListener("pointerdown", off, true); }
    }, true));
  }

  // ---------- transcripción ----------
  _clicMic() {
    const panel = this.el.panel;
    if (panel.hidden) {
      panel.hidden = false;
      if (this.editable && !this.tr?.activo && !this.t.length) this._empezarTrans();
    } else if (this.tr?.activo) this.tr.detener();
    else panel.hidden = true;
    this._estadoTransBtn();
  }
  _micId() { try { return localStorage.getItem(MIC_KEY) || ""; } catch { return ""; } }
  _verEntrada() {
    const w = this.host.querySelector(".nl-entrada");
    if (w) w.hidden = !["mic", "ambos"].includes(this._fuente());
  }
  // Lista las entradas de audio del notebook; las que devuelven la salida (Mezcla estéreo, CABLE…) van marcadas.
  async _llenarEntradas() {
    const sel = this.host.querySelector("[data-mic]");
    if (!sel) return;
    const lista = await entradasAudio(), elegido = this._micId();
    sel.innerHTML = `<option value="">Micrófono predeterminado</option>` + lista.map((d) =>
      `<option value="${esc(d.id)}"${d.salida ? ' data-salida="1"' : ""}>${esc(d.salida ? `${d.nombre} · salida del notebook` : d.nombre)}</option>`).join("");
    sel.value = lista.some((d) => d.id === elegido) ? elegido : "";
    this._verEntrada();
  }
  _fuente() {
    let f = "mic";
    try { f = localStorage.getItem(FUENTE_KEY) || "mic"; } catch { /* sin almacenamiento */ }
    return fuentesDisponibles().includes(f) ? f : "mic";
  }
  _ayudaFuente(f) {
    if (f === "mic") return "Habla cerca del micrófono. El texto aparece aquí a medida que se reconoce. En \"Entrada\" puedes elegir otro micrófono o la salida del notebook (Mezcla estéreo) si está activada.";
    if (f === "sistema") return "Al tocar Empezar, elige la pantalla completa y activa \"Compartir audio del sistema\": se transcribe todo lo que suena en el notebook (sirve para la app de Teams). En Windows; en Mac usa la pestaña de Teams. Sólo se usa el audio; no se graba nada.";
    return "Al tocar Empezar, Chrome pregunta qué compartir: elige la pestaña de Teams, o la pantalla completa con \"Compartir audio del sistema\" para todo lo que suena en el notebook. Sólo se usa el audio; no se graba nada."
      + (f === "ambos" ? " Tu micrófono (el de \"Entrada\") se suma para que también quede lo que dices tú." : "");
  }
  _empezarTrans() {
    if (!this.editable) return;
    this.el.pmsg.textContent = "";
    if (window.AbsoluteNativo?.enApp && !soportaTranscripcion()) {
      this.el.pmsg.textContent = "Para transcribir en la app, descarga la versión nueva en documentos.abscontrol.cl/descargar-app. Mientras tanto puedes abrir documentos.abscontrol.cl en Chrome.";
      return;
    }
    this.tr ??= new Transcriptor({
      onParcial: (s) => { this.parcial = s; this._renderParcial(); },
      onFinal: (s) => { this.t.push({ t: new Date().toISOString(), s }); this.parcial = ""; this._renderTrans(); this._seguirEnHoja(); this.onCambio(); },
      onEstado: () => this._estadoTransBtn(),
      onError: (m) => { this.el.pmsg.textContent = m; this.onError(m); },
    });
    this.tr.fuente = this._fuente(); this.tr.micId = this._micId();
    this.tr.micSalida = !!this.host.querySelector("[data-mic]")?.selectedOptions[0]?.dataset.salida;
    if (this.tr.iniciar()) this.el.pmsg.textContent = this._ayudaFuente(this.tr.fuente);
    setTimeout(() => this._llenarEntradas(), 2500); // con el permiso ya dado aparecen los nombres
    this._estadoTransBtn();
  }
  _estadoTransBtn() {
    const on = !!this.tr?.activo;
    this.el.mic.classList.toggle("rec", on);
    this.el.mic.hidden = !this.editable && !this.t.length;
    this.el.mic.querySelector(".nl-micl").textContent = on ? "Detener" : this.editable ? "Transcribir" : `Transcripción (${this.t.length})`;
    this.el.mic.setAttribute("aria-pressed", String(!this.el.panel.hidden));
    this.el.rec.hidden = !on;
    for (const sel of this.host.querySelectorAll("[data-fuente], [data-mic]")) sel.disabled = on;
    if (this.el.startstop) this.el.startstop.innerHTML = on ? `${ic("x")} Detener` : `${ic("mic")} ${this.t.length ? "Seguir transcribiendo" : "Empezar"}`;
  }
  _renderTrans() {
    const L = this.el.plist;
    const abajo = L.scrollHeight - L.scrollTop - L.clientHeight < 40;
    L.innerHTML = this.t.length
      ? this.t.map((x) => `<p><time>${esc(horaCorta(x.t))}</time>${x.n ? `<b class="nl-quien">${esc(x.n)}:</b> ` : ""}${esc(x.s)}</p>`).join("") + `<p class="nl-parcial"></p>`
      : `<p class="nl-vacio">${this.editable ? "Toca Empezar y la conversación se irá escribiendo aquí, con la hora de cada frase." : "Esta nota no tiene transcripción."}</p><p class="nl-parcial"></p>`;
    this._renderParcial();
    if (abajo) L.scrollTop = L.scrollHeight;
  }
  _renderParcial() {
    const p = this.el.plist.querySelector(".nl-parcial");
    if (p) p.textContent = this.parcial ? this.parcial + "…" : "";
    const L = this.el.plist; if (L.scrollHeight - L.scrollTop - L.clientHeight < 80) L.scrollTop = L.scrollHeight;
  }
  // ---------- transcripción oficial de Teams ----------
  async _elegirReunion() {
    const msg = this.el.pmsg;
    this.host.querySelector(".nl-teams")?.remove();
    msg.textContent = "Buscando tus reuniones de Teams…";
    let T, lista;
    try {
      T = await import("./teams-transcripcion.js");
      lista = await T.reuniones(this.teams);
    } catch (e) { return this._errorTeams(e, T); }
    if (!lista.length) { msg.textContent = "No hay reuniones de Teams en tu calendario de los últimos 14 días."; return; }
    msg.textContent = "Elige la reunión. Trae la transcripción que hizo Teams, con el nombre de quien habla.";
    const box = document.createElement("div");
    box.className = "nl-teams";
    const fmt = (iso) => new Date(iso).toLocaleString("es-CL", { weekday: "short", day: "numeric", month: "short", hour: "2-digit", minute: "2-digit" });
    box.innerHTML = lista.slice(0, 30).map((r, i) => `<button type="button" data-i="${i}"><b>${esc(r.titulo)}</b><small>${esc(fmt(r.inicio))}</small></button>`).join("")
      + `<button type="button" class="nl-teams-x" data-x>Cancelar</button>`;
    msg.after(box);
    box.addEventListener("click", async (e) => {
      const b = e.target.closest("button");
      if (!b) return;
      box.remove();
      if (b.hasAttribute("data-x")) { msg.textContent = ""; return; }
      const r = lista[+b.dataset.i];
      msg.textContent = `Trayendo la transcripción de "${r.titulo}"…`;
      try {
        const frases = await T.transcripcion(this.teams, r.enlace);
        const ya = new Set(this.t.map((x) => `${x.t}|${x.s}`));
        const nuevas = frases.filter((x) => !ya.has(`${x.t}|${x.s}`));
        this.t.push(...nuevas);
        this.t.sort((a, b) => Date.parse(a.t) - Date.parse(b.t));
        this._renderTrans(); this._estadoTransBtn(); this.onCambio();
        const quienes = [...new Set(frases.map((x) => x.n).filter(Boolean))];
        msg.textContent = `Listo: ${nuevas.length} frases de "${r.titulo}"${quienes.length ? ` (${quienes.join(", ")})` : ""}. Puedes pasarlas a la hoja.`;
      } catch (err) { this._errorTeams(err, T); }
    });
  }
  _errorTeams(e, T) {
    const msg = this.el.pmsg;
    msg.textContent = e?.message || "No se pudo conectar con Teams.";
    if (e?.codigo === "permiso" && T) {
      const a = document.createElement("a");
      a.href = T.enlaceConsentimiento(); a.target = "_blank"; a.rel = "noopener";
      a.textContent = " Aprobar permiso (administrador)";
      msg.append(a);
    }
    this.onError(msg.textContent);
  }
  async _copiarTrans() {
    const s = this.t.map((x) => this._lineaTrans(x)).join("\n");
    try { await navigator.clipboard.writeText(s); this.el.pmsg.textContent = "Transcripción copiada."; }
    catch { this.el.pmsg.textContent = "No se pudo copiar."; }
  }
  // "Pasar a la hoja" crea un cuadro con la transcripción y lo deja enlazado: las frases nuevas se siguen
  // escribiendo en ese cuadro mientras se transcribe. Tocarlo de nuevo deja de pasarlas.
  _cuadroTrans() { return this.vinculo && this.d.textos.find((x) => x.id === this.vinculo); }
  _lineaTrans(x) { return `[${horaCorta(x.t)}] ${x.n ? x.n + ": " : ""}${x.s}`; }
  _transAHoja() {
    if (this._cuadroTrans()) {
      this.vinculo = null; this._estadoPasar();
      this.el.pmsg.textContent = "Las frases nuevas ya no se pasan a la hoja.";
      return;
    }
    if (!this.t.length && !this.tr?.activo) return;
    const antes = JSON.stringify(this.d);
    const y = Math.ceil((fondoContenido(this.d) + RENGLON) / RENGLON) * RENGLON + RENGLON;
    const pr = this.prefs.text;
    const t = { id: nuevoId(), x: 48, y, w: ANCHO - 96, fs: Math.min(pr.fs, 18), c: pr.c, t: ["Transcripción:", ...this.t.map((x) => this._lineaTrans(x))].join("\n") };
    this.d.textos.push(t);
    this.d.h = Math.max(this.d.h, y + altoTexto(t) + RENGLON * 2);
    this.vinculo = t.id; this.pasadas = this.t.length;
    this._commit(antes);
    this.el.scroll.scrollTo({ top: y * this.s - 40, behavior: "smooth" });
    this.el.pmsg.textContent = "Transcripción en la hoja. Lo que se siga diciendo se agrega ahí mismo.";
    this._estadoPasar();
  }
  _seguirEnHoja() {
    const t = this._cuadroTrans();
    if (!t) { if (this.vinculo) { this.vinculo = null; this._estadoPasar(); } return; }
    const nuevas = this.t.slice(this.pasadas || 0);
    if (!nuevas.length) return;
    this.pasadas = this.t.length;
    t.t = (t.t ? t.t + "\n" : "") + nuevas.map((x) => this._lineaTrans(x)).join("\n");
    const el = this.el.texts.querySelector(`.nl-tx[data-id="${CSS.escape(t.id)}"]`);
    if (el && document.activeElement !== el) el.textContent = t.t;
    else if (!el) return this._render();
    this._medirTexto(el);
    this._ajustarAlto(t.y + altoTexto(t) + RENGLON);
  }
  _estadoPasar() {
    const b = this.host.querySelector('[data-act="to-sheet"]');
    if (b) b.textContent = this._cuadroTrans() ? "Dejar de pasar" : "Pasar a la hoja";
  }

}
