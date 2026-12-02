// Marca de la empresa y botón de inicio, compartidos por todos los módulos.
//
// Uso en una página: <script src="/config/marca.js" defer></script>
// En cada elemento .brand de la cabecera se pone el logo y un botón "Inicio" que
// lleva a la página principal (/plataforma/). Si la página ya tenía un icono
// .logo dentro de .brand, se reemplaza.
//
// Para usar un archivo propio del logo, súbelo a /config/ (por ejemplo
// /config/logo.svg) y cambia "logo" abajo. Si el logo no carga (sin conexión),
// se muestra el texto "ABS".
window.ABSOLUTE_MARCA = {
  nombre: "Absolute Control",
  // Isotipo oficial (copia local del de abscontrol.cl, funciona sin conexión).
  // También es la fuente de los íconos de la app: app/scripts/generar-iconos.py
  logo: "/config/logo.svg",
  inicio: "/plataforma/",
};

(function () {
  const M = window.ABSOLUTE_MARCA;
  if (typeof document === "undefined") return;

  function logoImg() {
    const img = document.createElement("img");
    img.className = "abs-logo";
    img.src = M.logo;
    img.alt = M.nombre;
    img.width = 32; img.height = 32;
    img.addEventListener("error", () => {
      const s = document.createElement("span");
      s.className = "abs-logo abs-logo-txt";
      s.textContent = "ABS";
      s.title = M.nombre;
      img.replaceWith(s);
    }, { once: true });
    return img;
  }

  function decorar() {
    if (location.pathname.startsWith(M.inicio)) return; // el portal pone su propio logo
    const brands = document.querySelectorAll("header .brand");
    if (!brands.length) return;
    const css = document.createElement("style");
    css.textContent = `
      .abs-home{display:inline-flex;align-items:center;gap:6px;flex:none;text-decoration:none;color:inherit;
        border:1px solid rgba(127,127,127,.35);border-radius:8px;padding:3px 9px 3px 3px;font-size:13px;font-weight:600;line-height:1}
      .abs-home:hover{background:rgba(127,127,127,.12)}
      .abs-home-ic{width:15px;height:15px;fill:none;stroke:currentColor;stroke-width:1.9;stroke-linecap:round;stroke-linejoin:round;margin-right:-2px}
      .abs-home:focus-visible{outline:2px solid currentColor;outline-offset:2px}
      .abs-logo{width:28px;height:28px;object-fit:contain;border-radius:6px;background:#fff;padding:2px;box-sizing:border-box}
      .abs-logo-txt{display:inline-grid;place-items:center;font-size:10px;font-weight:700;color:#0b3a6e}
      .brand.abs-brand{display:flex;align-items:center;gap:10px;min-width:0}
      @media (max-width:640px){.abs-home .abs-home-lbl,.abs-home .abs-home-ic{display:none}.abs-home{padding:3px}}`;
    document.head.appendChild(css);
    brands.forEach((brand) => {
      if (brand.querySelector(".abs-home")) return;
      const a = document.createElement("a");
      a.className = "abs-home";
      a.href = M.inicio;
      a.title = "Ir a la página principal";
      a.setAttribute("aria-label", "Ir a la página principal");
      const lbl = document.createElement("span");
      lbl.className = "abs-home-lbl";
      lbl.textContent = "Inicio";
      const casa = document.createElementNS("http://www.w3.org/2000/svg", "svg");
      casa.setAttribute("viewBox", "0 0 24 24");
      casa.setAttribute("class", "abs-home-ic");
      casa.setAttribute("aria-hidden", "true");
      casa.innerHTML = '<path d="M4 10.5 12 4l8 6.5V19a1 1 0 0 1-1 1h-4.5v-5.5h-5V20H5a1 1 0 0 1-1-1z"/>';
      a.append(logoImg(), casa, lbl);
      const viejo = brand.querySelector(".logo");
      if (viejo) viejo.replaceWith(a); else brand.prepend(a);
      brand.classList.add("abs-brand");
    });
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", decorar);
  else decorar();
})();
