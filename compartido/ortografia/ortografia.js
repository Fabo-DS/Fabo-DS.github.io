// Corrector ortográfico en español (Chile) para cuadros de texto, al estilo de Word:
// subraya en rojo ondulado las palabras que no están en el diccionario; clic derecho (PC) o toque (celular)
// sobre la palabra muestra sugerencias, "Omitir todo" y "Agregar al diccionario". revisar() recorre los
// errores uno por uno, como "Revisar ortografía" de Word.
//
// Diccionario Hunspell es-CL de LibreOffice (RLA-ES), revisado con nspell en un Web Worker (worker.js),
// así que funciona igual en cualquier navegador, celular incluido, y sin conexión una vez descargado.
// Igual que Word, no revisa palabras en MAYÚSCULAS ni con números, correos ni enlaces.
//
// Uso:  const ort = montarOrtografia(form, { palabras: () => ["Pucobre"], alContar: (n) => … });
//       ort.total()  → errores visibles ahora;  ort.revisar() → abre la revisión paso a paso.

const V = "1";
const CLAVE = "absolute.ortografia.diccionario";
// Palabras del rubro y abreviaturas habituales que el diccionario general no trae.
const PALABRAS_BASE = [
  "Absolute", "subítem", "subítems", "mantención", "mantenciones", "visación", "visaciones", "termofusión",
  "electrofusión", "enclavamiento", "enclavamientos", "variador", "variadores", "ethernet", "firmware", "hardware",
  "online", "layout", "checklist", "kick", "off", "built", "switch", "switches", "ducto", "ductos", "portaconductores",
  "prevencionista", "prevencionistas", "tablerista", "tableristas", "precomisionamiento", "comisionamiento",
  "subcontratista", "subcontratistas", "sobrecosto", "sobrecostos", "cubicación", "cubicaciones", "georreferenciación", "email", "mail",
  "Allen", "Bradley", "Rockwell", "Siemens", "Schneider",
];

const $style = `
.ort-ancla{position:relative}
.ort-capa{position:absolute;pointer-events:none;overflow:hidden;color:transparent;background:transparent;margin:0;
  border-style:solid;border-color:transparent;z-index:1;-webkit-text-fill-color:transparent}
.ort-mal{text-decoration:underline wavy #e0281b;text-decoration-skip-ink:none;text-underline-offset:3px;
  text-decoration-thickness:1.5px}
.ort-actual{background:rgba(224,40,27,.16);border-radius:2px}
.ort-menu{position:fixed;z-index:1000;min-width:210px;max-width:min(320px,calc(100vw - 16px));padding:6px;
  border-radius:10px;border:1px solid var(--line-2,#c9d0d8);background:var(--surface,#fff);color:var(--text,#18202a);
  box-shadow:0 10px 30px rgba(0,0,0,.18);font:14px/1.35 "Segoe UI",system-ui,sans-serif}
.ort-menu .ort-tit{padding:6px 10px 4px;font-size:12px;color:var(--muted,#5d6875)}
.ort-menu .ort-tit b{color:var(--text,#18202a)}
.ort-menu button{display:block;width:100%;text-align:left;padding:8px 10px;border:0;border-radius:6px;background:none;
  color:inherit;font:inherit;cursor:pointer}
.ort-menu button:hover,.ort-menu button:focus-visible{background:var(--accent-soft,#edf2f7);outline:none}
.ort-menu button.ort-sug{font-weight:600}
.ort-menu .ort-nada{padding:8px 10px;color:var(--muted,#5d6875);font-style:italic}
.ort-menu hr{border:0;border-top:1px solid var(--line,#e1e5ea);margin:4px 2px}
.ort-menu .ort-pie{display:flex;gap:6px;justify-content:flex-end;padding:4px 2px 0}
.ort-menu .ort-pie button{width:auto;display:inline-block;border:1px solid var(--line,#e1e5ea);padding:6px 12px}
@media (pointer:coarse){.ort-menu button{padding:11px 12px}}`;

// ---------- palabras ----------
const RX_PALABRA = /[\p{L}\p{M}\p{N}_]+/gu;
const RX_ENLACE = /\S*(?:@|:\/\/|www\.)\S*/giu;

/** Palabras a revisar de un texto: [{ w, i }]. Omite siglas en mayúsculas, palabras con números,
 * mayúsculas internas (nombres de productos), letras sueltas, correos y enlaces. */
export function palabras(texto) {
  const t = String(texto || ""), fuera = [];
  for (const m of t.matchAll(RX_ENLACE)) fuera.push([m.index, m.index + m[0].length]);
  const out = [];
  for (const m of t.matchAll(RX_PALABRA)) {
    const w = m[0], i = m.index;
    if (w.length < 2 || /[\p{N}_]/u.test(w)) continue;
    if (w === w.toLocaleUpperCase("es")) continue;
    if (/\p{Lu}/u.test(w.slice(1))) continue;
    if (fuera.some(([a, b]) => i >= a && i < b)) continue;
    out.push({ w, i });
  }
  return out;
}

// ---------- diccionario (worker) ----------
let worker = null, seq = 0, roto = null;
const pend = new Map();
const cache = new Map(); // palabra → true (bien) | false (mal)
const ignoradas = new Set();
const propias = new Set(leerPropias());

function leerPropias() { try { return JSON.parse(localStorage.getItem(CLAVE) || "[]"); } catch { return []; } }
function guardarPropias() { try { localStorage.setItem(CLAVE, JSON.stringify([...propias])); } catch { /* sin espacio */ } }

function pedir(tipo, extra) {
  if (roto) return Promise.reject(roto);
  if (!worker) {
    worker = new Worker(new URL(`./worker.js?v=${V}`, import.meta.url), { type: "module" });
    worker.onmessage = ({ data }) => {
      const p = pend.get(data.id); if (!p) return;
      pend.delete(data.id);
      if (data.error) { roto = new Error(data.error); p.rej(roto); } else p.res(data.r);
    };
    worker.onerror = (e) => {
      roto = new Error(e?.message || "No se pudo cargar el corrector");
      for (const p of pend.values()) p.rej(roto);
      pend.clear();
    };
  }
  return new Promise((res, rej) => { const id = ++seq; pend.set(id, { res, rej }); worker.postMessage({ id, tipo, ...extra }); });
}

const sinTildes = (s) => s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const capitalizar = (s) => s.charAt(0).toLocaleUpperCase("es") + s.slice(1);

// ---------- montaje ----------
export function montarOrtografia(root, opts = {}) {
  const SEL = opts.campos || 'textarea, input:not([type]), input[type="text"]';
  const EXCLUIR = opts.excluir || '[data-num], [name], [disabled], [readonly], .w-un, [data-sin-ortografia]';
  const tactil = matchMedia("(pointer: coarse)").matches;
  const conocidas = () => {
    const s = new Set(PALABRAS_BASE);
    for (const t of opts.palabras?.() || []) for (const { w } of palabras(t)) s.add(w);
    return s;
  };
  let extra = conocidas();
  const aceptada = (w) => ignoradas.has(w) || propias.has(w) || propias.has(w.toLowerCase()) || extra.has(w) || extra.has(w.toLowerCase());

  if (!document.getElementById("ort-estilos")) {
    const st = document.createElement("style"); st.id = "ort-estilos"; st.textContent = $style; document.head.appendChild(st);
  }

  const estado = new WeakMap(); // campo → { capa, errores, texto }
  let activo = true, listo = false, menu = null, revision = null;
  const campos = () => [...root.querySelectorAll(SEL)].filter((f) => !f.matches(EXCLUIR) && f.offsetParent !== null);

  async function revisarCampo(f) {
    const texto = f.value, toks = palabras(texto);
    const nuevas = [...new Set(toks.map((x) => x.w).filter((w) => !cache.has(w) && !aceptada(w)))];
    if (nuevas.length) {
      const mal = new Set(await pedir("revisar", { palabras: nuevas }));
      for (const w of nuevas) cache.set(w, !mal.has(w));
    }
    if (f.value !== texto || !f.isConnected) return;
    pintar(f, texto, toks.filter((x) => cache.get(x.w) === false && !aceptada(x.w)));
  }

  function pintar(f, texto, errores) {
    let st = estado.get(f);
    if (!errores.length) { st?.capa.remove(); estado.delete(f); return; }
    if (!st || !st.capa.isConnected) {
      const capa = document.createElement("div");
      capa.className = "ort-capa"; capa.setAttribute("aria-hidden", "true");
      const padre = f.parentElement;
      if (getComputedStyle(padre).position === "static") padre.classList.add("ort-ancla");
      f.after(capa);
      st = { capa }; estado.set(f, st); ro.observe(f);
    }
    st.errores = errores; st.texto = texto;
    const esc = (s) => s.replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
    let html = "", p = 0;
    errores.forEach((e, k) => {
      html += esc(texto.slice(p, e.i)) + `<span class="ort-mal" data-n="${k}">${esc(e.w)}</span>`;
      p = e.i + e.w.length;
    });
    st.capa.innerHTML = html + esc(texto.slice(p)) + "​";
    posicionar(f, st.capa);
    contar();
  }

  function posicionar(f, capa) {
    const cs = getComputedStyle(f), area = f.tagName === "TEXTAREA", s = capa.style;
    for (const k of ["fontFamily", "fontSize", "fontWeight", "fontStyle", "fontStretch", "letterSpacing", "wordSpacing",
      "textTransform", "textIndent", "textAlign", "tabSize", "direction", "boxSizing",
      "paddingLeft", "paddingTop", "paddingBottom", "borderTopWidth", "borderRightWidth", "borderBottomWidth", "borderLeftWidth",
      "borderTopLeftRadius", "borderTopRightRadius", "borderBottomLeftRadius", "borderBottomRightRadius"]) s[k] = cs[k];
    const bl = parseFloat(cs.borderLeftWidth) || 0, br = parseFloat(cs.borderRightWidth) || 0;
    const barra = Math.max(0, f.offsetWidth - f.clientWidth - bl - br); // barra de desplazamiento del textarea
    s.paddingRight = `${(parseFloat(cs.paddingRight) || 0) + barra}px`;
    s.left = `${f.offsetLeft}px`; s.top = `${f.offsetTop}px`;
    s.width = `${f.offsetWidth}px`; s.height = `${f.offsetHeight}px`;
    s.whiteSpace = area ? "pre-wrap" : "pre";
    s.overflowWrap = area ? "break-word" : "normal";
    if (area) s.lineHeight = cs.lineHeight;
    else { // en un input el texto va centrado verticalmente
      const pt = parseFloat(cs.paddingTop) || 0, pb = parseFloat(cs.paddingBottom) || 0;
      s.lineHeight = `${Math.max(0, f.clientHeight - pt - pb)}px`;
    }
    capa.scrollTop = f.scrollTop; capa.scrollLeft = f.scrollLeft;
  }

  function reposicionar() { for (const f of campos()) { const st = estado.get(f); if (st?.capa.isConnected) posicionar(f, st.capa); } }

  let tTodo = 0, rafPos = 0;
  const todo = () => { clearTimeout(tTodo); tTodo = setTimeout(revisarTodo, 120); };
  async function revisarTodo() {
    if (!activo) return;
    try { await Promise.all(campos().map(revisarCampo)); marcarListo(); } catch (e) { fallo(e); }
    contar();
  }
  function marcarListo() {
    if (listo) return;
    listo = true;
    // El corrector propio reemplaza al del navegador (evita doble subrayado).
    for (const f of campos()) f.spellcheck = false;
  }
  function fallo(e) {
    console.warn("Corrector ortográfico no disponible:", e);
    activo = false;
    for (const f of root.querySelectorAll(SEL)) { f.spellcheck = true; f.lang ||= "es-CL"; }
    opts.alContar?.(-1);
  }

  function errores() { // todos, en el orden de la página
    const out = [];
    for (const f of campos()) { const st = estado.get(f); if (st?.capa.isConnected && st.texto === f.value) st.errores.forEach((e, k) => out.push({ f, e, k })); }
    return out;
  }
  let ultimo = -1;
  function contar() { const n = activo ? errores().length : -1; if (n !== ultimo) { ultimo = n; opts.alContar?.(n); } }

  // ---------- eventos ----------
  const tCampo = new WeakMap();
  const onInput = (e) => {
    const f = e.target; if (!f.matches?.(SEL) || f.matches(EXCLUIR) || !activo) return;
    if (!listo) { todo(); return; }
    const st = estado.get(f); if (st?.capa.isConnected && st.texto !== f.value) st.capa.style.visibility = "hidden";
    clearTimeout(tCampo.get(f));
    tCampo.set(f, setTimeout(() => revisarCampo(f).then(() => { const s = estado.get(f); if (s) s.capa.style.visibility = ""; contar(); }).catch(fallo), 350));
  };
  const onScroll = (e) => { const st = estado.get(e.target); if (st) { st.capa.scrollTop = e.target.scrollTop; st.capa.scrollLeft = e.target.scrollLeft; } };
  const sincronizarX = (e) => { const st = estado.get(e.target); if (st) st.capa.scrollLeft = e.target.scrollLeft; };

  function errorEn(f, x, y) {
    const st = estado.get(f); if (!st?.capa.isConnected || st.texto !== f.value) return null;
    for (const sp of st.capa.querySelectorAll(".ort-mal")) {
      for (const r of sp.getClientRects()) if (x >= r.left - 2 && x <= r.right + 2 && y >= r.top - 3 && y <= r.bottom + 4) return { f, e: st.errores[Number(sp.dataset.n)], k: Number(sp.dataset.n) };
    }
    return null;
  }
  const onMenu = (ev) => {
    const f = ev.target; if (!activo || !f.matches?.(SEL)) return;
    const hit = errorEn(f, ev.clientX, ev.clientY); if (!hit) return;
    ev.preventDefault(); abrirMenu(hit);
  };
  const onClick = (ev) => { // en pantallas táctiles, tocar la palabra subrayada abre las sugerencias
    if (!tactil || !activo) return;
    const f = ev.target; if (!f.matches?.(SEL)) return;
    const hit = errorEn(f, ev.clientX, ev.clientY); if (hit) setTimeout(() => abrirMenu(hit), 0);
  };

  root.addEventListener("input", onInput);
  root.addEventListener("scroll", onScroll, true);
  root.addEventListener("keyup", sincronizarX);
  root.addEventListener("contextmenu", onMenu);
  root.addEventListener("click", onClick);
  const ro = new ResizeObserver(() => { cancelAnimationFrame(rafPos); rafPos = requestAnimationFrame(reposicionar); });
  ro.observe(root);
  const mo = new MutationObserver((ms) => {
    if (ms.every((m) => m.target.closest?.(".ort-capa") || [...m.addedNodes, ...m.removedNodes].every((n) => n.classList?.contains("ort-capa")))) return;
    todo();
  });
  mo.observe(root, { childList: true, subtree: true });
  const onResize = () => { cancelAnimationFrame(rafPos); rafPos = requestAnimationFrame(reposicionar); cerrarMenu(); };
  addEventListener("resize", onResize);
  document.fonts?.ready.then(reposicionar);
  todo();

  // ---------- menú de sugerencias ----------
  function cerrarMenu() {
    menu?.remove(); menu = null;
    document.querySelectorAll(".ort-actual").forEach((x) => x.classList.remove("ort-actual"));
    document.removeEventListener("pointerdown", fuera, true); document.removeEventListener("keydown", tecla, true);
  }
  const fuera = (e) => { if (menu && !menu.contains(e.target)) { revision = null; cerrarMenu(); } };
  const tecla = (e) => { if (e.key === "Escape") { revision = null; cerrarMenu(); } };

  async function abrirMenu(hit, enRevision = false) {
    cerrarMenu();
    if (!enRevision) revision = null;
    const { f, e } = hit;
    const st = estado.get(f), sp = st?.capa.querySelector(`[data-n="${hit.k}"]`);
    if (!sp) return;
    sp.classList.add("ort-actual");
    menu = document.createElement("div");
    menu.className = "ort-menu"; menu.setAttribute("role", "menu");
    const titulo = enRevision ? `Ortografía · ${revision.pos + 1} de ${revision.total}<br>` : "";
    menu.innerHTML = `<div class="ort-tit">${titulo}No está en el diccionario: <b></b></div><div class="ort-sugs"><div class="ort-nada">Buscando sugerencias…</div></div><hr>
      <button type="button" data-a="omitir">Omitir todo</button><button type="button" data-a="agregar">Agregar al diccionario</button>
      ${enRevision ? '<div class="ort-pie"><button type="button" data-a="cerrar">Cerrar</button><button type="button" data-a="siguiente">Siguiente</button></div>' : ""}`;
    menu.querySelector(".ort-tit b").textContent = e.w;
    document.body.appendChild(menu);
    ubicar(sp);
    document.addEventListener("pointerdown", fuera, true); document.addEventListener("keydown", tecla, true);
    menu.addEventListener("click", (ev) => {
      const b = ev.target.closest("button"); if (!b) return;
      if (b.dataset.sug !== undefined) reemplazar(f, e, b.dataset.sug);
      else if (b.dataset.a === "omitir") { ignoradas.add(e.w); }
      else if (b.dataset.a === "agregar") { propias.add(e.w); guardarPropias(); }
      else if (b.dataset.a === "cerrar") { revision = null; cerrarMenu(); return; }
      seguir(b.dataset.a === "siguiente" ? hit : null);
    });

    let sugs = [];
    try { sugs = await pedir("sugerir", { palabra: e.w }); } catch { /* sin sugerencias */ }
    if (!menu?.isConnected) return;
    const mayus = /^\p{Lu}/u.test(e.w);
    sugs = [...new Set(sugs.map((s) => (mayus ? capitalizar(s) : s)))].slice(0, 5);
    const caja = menu.querySelector(".ort-sugs");
    caja.innerHTML = sugs.length ? "" : '<div class="ort-nada">(Sin sugerencias)</div>';
    for (const s of sugs) { const b = document.createElement("button"); b.type = "button"; b.className = "ort-sug"; b.dataset.sug = s; b.textContent = s; caja.appendChild(b); }
    ubicar(sp);
    if (!tactil) menu.querySelector("button")?.focus({ preventScroll: true });
  }

  function ubicar(sp) {
    if (!menu) return;
    const r = sp.getClientRects()[0] || sp.getBoundingClientRect(), m = menu.getBoundingClientRect();
    let x = Math.min(Math.max(8, r.left), innerWidth - m.width - 8), y = r.bottom + 6;
    if (y + m.height > innerHeight - 8) y = Math.max(8, r.top - m.height - 6);
    menu.style.left = `${x}px`; menu.style.top = `${y}px`;
  }

  function reemplazar(f, e, s) {
    const a = e.i, b = e.i + e.w.length;
    if (f.value.slice(a, b) !== e.w) return;
    f.focus({ preventScroll: true });
    f.setSelectionRange(a, b);
    // insertText conserva Ctrl+Z; si el navegador no lo soporta, se cambia el valor y se avisa el cambio.
    let ok = false;
    try { ok = document.execCommand("insertText", false, s); } catch { ok = false; }
    if (!ok || f.value.slice(a, a + s.length) !== s) {
      f.setRangeText(s, a, b, "end");
      f.dispatchEvent(new Event("input", { bubbles: true }));
    }
    if (tactil) f.blur();
  }

  // Tras una acción: en revisión, pasa al siguiente error; si no, cierra.
  async function seguir(saltar) {
    const enRev = revision;
    cerrarMenu();
    await revisarTodo();
    if (!enRev) return;
    revision = enRev;
    const lista = errores();
    const orden = campos();
    const desde = saltar ? { fi: orden.indexOf(saltar.f), i: saltar.e.i } : enRev.en;
    const idx = lista.findIndex((x) => { const fi = orden.indexOf(x.f); return fi > desde.fi || (fi === desde.fi && (saltar ? x.e.i > desde.i : x.e.i >= desde.i)); });
    mostrar(lista, idx);
  }

  function mostrar(lista, idx) {
    if (!lista.length || idx < 0) { revision = null; opts.alTerminar?.(lista.length); return; }
    const h = lista[idx];
    revision = { pos: idx, total: lista.length, en: { fi: campos().indexOf(h.f), i: h.e.i } };
    h.f.scrollIntoView({ block: "center", behavior: "instant" });
    if (h.f.tagName === "TEXTAREA") { // deja visible la línea del error dentro del cuadro
      const sp = estado.get(h.f)?.capa.querySelector(`[data-n="${h.k}"]`);
      if (sp) { const fr = h.f.getBoundingClientRect(), r = sp.getBoundingClientRect(); if (r.bottom > fr.bottom || r.top < fr.top) { h.f.scrollTop += r.top - fr.top - h.f.clientHeight / 2; estado.get(h.f).capa.scrollTop = h.f.scrollTop; } }
    } else {
      // en un input largo, lleva el texto hasta la palabra
      if (!tactil) { h.f.focus({ preventScroll: true }); h.f.setSelectionRange(h.e.i, h.e.i + h.e.w.length); }
      estado.get(h.f).capa.scrollLeft = h.f.scrollLeft;
    }
    requestAnimationFrame(() => abrirMenu(h, true));
  }

  return {
    /** Errores subrayados ahora (‑1 si el corrector no está disponible). */
    total: () => (activo ? errores().length : -1),
    /** Revisa todo de nuevo (p. ej. tras cambiar la lista de clientes). */
    actualizar() { extra = conocidas(); todo(); },
    /** Revisión paso a paso, como F7 en Word. */
    async revisar() {
      await revisarTodo();
      const lista = errores();
      revision = { pos: 0, total: lista.length, en: { fi: 0, i: 0 } };
      mostrar(lista, lista.length ? 0 : -1);
    },
    desmontar() {
      cerrarMenu(); ro.disconnect(); mo.disconnect(); removeEventListener("resize", onResize);
      root.removeEventListener("input", onInput); root.removeEventListener("scroll", onScroll, true);
      root.removeEventListener("keyup", sincronizarX); root.removeEventListener("contextmenu", onMenu); root.removeEventListener("click", onClick);
      root.querySelectorAll(".ort-capa").forEach((c) => c.remove());
    },
  };
}
