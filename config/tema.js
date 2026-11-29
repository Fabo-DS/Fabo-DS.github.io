// Tema claro / oscuro compartido por todos los módulos (portal, explorador,
// visor PDF y control documental).
//
// Uso en una página, dentro de <head> y SIN defer (para que no parpadee):
//   <script src="/config/tema.js"></script>
//
// - Pone data-theme="light" | "dark" en <html>. Sin elección guardada se sigue
//   el tema del sistema (sin atributo).
// - Guarda la elección en localStorage ("absolute-tema") para todas las páginas
//   del sitio y la sincroniza entre pestañas abiertas.
// - En las páginas de módulos añade un botón ☀/☾ al final de la cabecera.
//   El portal (/plataforma/) dibuja su propio botón con window.AbsoluteTema.
(function () {
  var CLAVE = "absolute-tema";
  var root = document.documentElement;
  var oyentes = [];

  function leer() {
    try {
      var v = localStorage.getItem(CLAVE);
      return v === "light" || v === "dark" ? v : null;
    } catch (e) {
      return null;
    }
  }
  function sistemaOscuro() {
    return !!(window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches);
  }
  function efectivo() {
    return leer() || (sistemaOscuro() ? "dark" : "light");
  }
  function aplicar() {
    var t = leer();
    if (t) root.setAttribute("data-theme", t);
    else root.removeAttribute("data-theme");
    var meta = document.querySelector('meta[name="theme-color"]');
    if (meta && !meta.dataset.claro) meta.dataset.claro = meta.content;
    if (meta) meta.content = efectivo() === "dark" ? "#111820" : meta.dataset.claro;
    oyentes.forEach(function (fn) { try { fn(efectivo()); } catch (e) {} });
  }
  function fijar(t) {
    try { localStorage.setItem(CLAVE, t); } catch (e) {}
    aplicar();
  }

  window.AbsoluteTema = {
    actual: efectivo,
    fijar: fijar,
    alternar: function () { fijar(efectivo() === "dark" ? "light" : "dark"); },
    alCambiar: function (fn) {
      oyentes.push(fn);
      return function () { oyentes = oyentes.filter(function (f) { return f !== fn; }); };
    },
  };

  aplicar();
  window.addEventListener("storage", function (e) { if (e.key === CLAVE) aplicar(); });
  if (window.matchMedia) {
    var mq = window.matchMedia("(prefers-color-scheme: dark)");
    if (mq.addEventListener) mq.addEventListener("change", aplicar);
  }

  // Botón en la cabecera de los módulos (el portal pone el suyo).
  function boton() {
    if (location.pathname.indexOf("/plataforma/") === 0) return;
    var header = document.querySelector("body > header, header");
    if (!header || header.querySelector(".abs-tema")) return;
    var css = document.createElement("style");
    css.textContent =
      ".abs-tema{flex:none;display:inline-grid;place-items:center;width:34px;height:34px;margin-left:8px;" +
      "border:1px solid rgba(127,127,127,.35);border-radius:8px;background:transparent;color:inherit;" +
      "font-size:17px;line-height:1;cursor:pointer;padding:0}" +
      ".abs-tema:hover{background:rgba(127,127,127,.12)}" +
      ".abs-tema:focus-visible{outline:2px solid currentColor;outline-offset:2px}";
    document.head.appendChild(css);
    var b = document.createElement("button");
    b.type = "button";
    b.className = "abs-tema";
    function pintar(t) {
      var oscuro = t === "dark";
      b.textContent = oscuro ? "☀" : "☾";
      b.title = oscuro ? "Cambiar a tema claro" : "Cambiar a tema oscuro";
      b.setAttribute("aria-label", b.title);
    }
    pintar(efectivo());
    window.AbsoluteTema.alCambiar(pintar);
    b.addEventListener("click", window.AbsoluteTema.alternar);
    header.appendChild(b);
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", boton);
  else boton();
})();
