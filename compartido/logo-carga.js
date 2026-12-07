// Animación de carga con el logo de Absolute (/config/logo.svg).
//
// Empieza como un círculo delgado y las medialunas del logo van apareciendo, en el
// sentido del reloj, a medida que avanza la carga. Si no se conoce el avance, las
// medialunas se encienden en una ola que gira (modo indeterminado).
//
// Uso:
//   const c = AbsoluteLogoCarga.crear(contenedor);   // contenedor vacío
//   c.texto("Abriendo documento…");
//   c.progreso(null);          // indeterminado
//   c.progreso(0.42, "2,1 de 5 MB");
//   await c.listo();           // completa el logo y hace un pequeño "pop"
//   c.error("No se pudo abrir");
//   c.reiniciar();
(function () {
  const NS = "http://www.w3.org/2000/svg";
  const VB = { w: 5496, h: 5480 };
  const CX = 2748, CY = 2740, R = 2450;      // centro y radio medio del anillo del logo
  const COLOR = "#179EC7";
  let piezasPromesa = null;

  // Separa el único <path> del logo en sus medialunas y las ordena por ángulo
  // (desde arriba, en el sentido del reloj).
  function cargarPiezas() {
    if (piezasPromesa) return piezasPromesa;
    const url = (window.ABSOLUTE_MARCA && window.ABSOLUTE_MARCA.logo) || "/config/logo.svg";
    piezasPromesa = fetch(url).then((r) => (r.ok ? r.text() : Promise.reject(new Error(r.status))))
      .then((txt) => {
        const ds = [...txt.matchAll(/<path[^>]*\sd="([^"]+)"/g)].map((m) => m[1]);
        const sub = ds.flatMap((d) => d.split(/(?=M)/i).map((s) => s.trim()).filter(Boolean));
        return sub.map((d) => {
          const n = d.match(/-?\d+(?:\.\d+)?/g).map(Number);
          let sx = 0, sy = 0, k = 0;
          for (let i = 0; i + 1 < n.length; i += 2) { sx += n[i]; sy += n[i + 1]; k++; }
          const x = sx / k, y = sy / k;
          const ang = (Math.atan2(x - CX, -(y - CY)) + 2 * Math.PI) % (2 * Math.PI);
          return { d, ang };
        }).sort((a, b) => a.ang - b.ang);
      })
      .catch(() => { piezasPromesa = null; return []; });
    return piezasPromesa;
  }

  function el(tag, attrs) {
    const e = document.createElementNS(NS, tag);
    for (const k in attrs) e.setAttribute(k, attrs[k]);
    return e;
  }

  function crear(host) {
    host.classList.add("abs-carga");
    host.innerHTML = "";
    const svg = el("svg", { viewBox: `0 0 ${VB.w} ${VB.h}`, class: "abs-carga-svg", "aria-hidden": "true" });
    const anillo = el("circle", { cx: CX, cy: CY, r: R, class: "abs-carga-anillo", pathLength: 100 });
    const grupo = el("g", { class: "abs-carga-piezas", fill: COLOR });
    svg.append(anillo, grupo);
    const txt = document.createElement("div"); txt.className = "abs-carga-txt";
    const det = document.createElement("div"); det.className = "abs-carga-det";
    host.append(svg, txt, det);

    let piezas = [], valor = null;
    const pintar = () => {
      if (!piezas.length) return;
      const indet = valor == null;
      host.classList.toggle("indet", indet);
      // Siempre se ve al menos la primera medialuna cuando hay avance conocido.
      const visibles = indet ? 0 : Math.max(valor > 0 ? 1 : 0, Math.round(valor * piezas.length));
      piezas.forEach((p, i) => p.classList.toggle("on", i < visibles));
      host.style.setProperty("--p", indet ? 0 : valor);
    };
    cargarPiezas().then((lista) => {
      const n = lista.length;
      piezas = lista.map((p, i) => {
        const e = el("path", { d: p.d, class: "abs-carga-pieza" });
        e.style.setProperty("--i", i); e.style.setProperty("--n", n);
        grupo.appendChild(e); return e;
      });
      host.classList.toggle("sin-logo", !n);
      pintar();
    });

    const api = {
      texto(t) { txt.textContent = t || ""; return api; },
      detalle(t) { det.textContent = t || ""; return api; },
      progreso(v, detalle) {
        host.classList.remove("error", "fin");
        valor = v == null || !isFinite(v) ? null : Math.min(1, Math.max(0, v));
        if (detalle !== undefined) api.detalle(detalle);
        pintar(); return api;
      },
      listo() {
        valor = 1; pintar();
        host.classList.add("fin");
        return new Promise((r) => setTimeout(r, 380));
      },
      error(t) { valor = null; host.classList.remove("indet", "fin"); host.classList.add("error"); api.texto(t); api.detalle(""); return api; },
      reiniciar() { host.classList.remove("error", "fin"); valor = null; api.detalle(""); pintar(); return api; },
    };
    return api;
  }

  // Estilos propios (usan las variables de tema --ink/--muted/--line del módulo si existen).
  const css = `
.abs-carga{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:10px;text-align:center;color:var(--ink,#1d2433)}
.abs-carga-svg{width:116px;height:116px;overflow:visible}
.abs-carga-anillo{fill:none;stroke:var(--muted,#6b7385);stroke-width:150;opacity:calc(.45 - var(--p,0) * .4);stroke-dasharray:100;stroke-dashoffset:100;
  transform:rotate(-90deg);transform-origin:${CX}px ${CY}px;animation:absCargaTrazo .7s ease-out forwards;transition:opacity .4s}
.abs-carga.indet .abs-carga-anillo{animation:absCargaTrazo .7s ease-out forwards,absCargaRespira 1.6s ease-in-out .7s infinite}
.abs-carga-piezas{transform-origin:${CX}px ${CY}px;transition:transform .4s}
.abs-carga-pieza{opacity:0;transform:scale(.25) rotate(-25deg);transform-box:fill-box;transform-origin:center;
  transition:opacity .35s ease-out,transform .45s cubic-bezier(.34,1.56,.64,1)}
.abs-carga-pieza.on{opacity:1;transform:none}
.abs-carga.indet .abs-carga-pieza{animation:absCargaOla 1.5s ease-in-out infinite;animation-delay:calc(var(--i) * 1.5s / var(--n))}
.abs-carga.fin .abs-carga-piezas{animation:absCargaPop .38s ease-out}
.abs-carga.error .abs-carga-pieza{opacity:.18;transform:none;animation:none;fill:var(--muted,#6b7385)}
.abs-carga.error .abs-carga-anillo{animation:none;stroke-dashoffset:0;opacity:.25}
.abs-carga.error .abs-carga-txt{color:#c0392b}
.abs-carga.sin-logo.indet .abs-carga-anillo{stroke:${COLOR};opacity:.9;stroke-dasharray:30 70;animation:absCargaGira 1s linear infinite}
.abs-carga-txt{font-weight:600;max-width:min(90vw,420px);overflow-wrap:anywhere}
.abs-carga-det{font-size:12px;color:var(--muted,#6b7385);min-height:1.2em;font-variant-numeric:tabular-nums}
@keyframes absCargaTrazo{to{stroke-dashoffset:0}}
@keyframes absCargaRespira{50%{opacity:.18}}
@keyframes absCargaOla{0%,100%{opacity:.12;transform:scale(.7)}35%{opacity:1;transform:none}}
@keyframes absCargaPop{50%{transform:scale(1.08) rotate(8deg)}}
@keyframes absCargaGira{to{transform:rotate(360deg)}}
@media (max-width:640px){.abs-carga-svg{width:92px;height:92px}}
@media (prefers-reduced-motion:reduce){.abs-carga *{animation-duration:.01s!important;transition-duration:.01s!important}
  .abs-carga.indet .abs-carga-pieza{animation:none;opacity:.5;transform:none}}`;
  if (typeof document !== "undefined" && !document.getElementById("abs-carga-css")) {
    const s = document.createElement("style"); s.id = "abs-carga-css"; s.textContent = css;
    (document.head || document.documentElement).appendChild(s);
  }

  window.AbsoluteLogoCarga = { crear, precargar: cargarPiezas };
})();
