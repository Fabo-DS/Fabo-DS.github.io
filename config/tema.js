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
// - No dibuja ningún botón: la elección se hace en el portal, pestaña Cuenta
//   (/plataforma/?vista=cuenta), con window.AbsoluteTema.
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
  // t = "light" | "dark" | "sistema" (borra la elección y sigue al sistema).
  function fijar(t) {
    try {
      if (t === "light" || t === "dark") localStorage.setItem(CLAVE, t);
      else localStorage.removeItem(CLAVE);
    } catch (e) {}
    aplicar();
  }

  window.AbsoluteTema = {
    actual: efectivo,
    elegido: function () { return leer() || "sistema"; },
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
})();
