// Herramientas flotantes de Cotizaciones: calculadora de utilidad y calculadora de importaciones
// (pedido de Fabian, 2026-12-12). Ventana flotante que se arrastra por su barra, se minimiza y recuerda
// su lugar y los últimos valores en este equipo (localStorage). No guarda nada en SharePoint.
//
// Uso (app.js):
//   const calc = montarCalculadoras({ cfg, tipoCambio: (moneda) => Promise<pesos por unidad | null>,
//     editor: () => null | { moneda, items: [[índice, texto]], agregar({ descripcion, cantidad, precio }), fijarPrecio(i, precio) },
//     toast });
//   calc.refrescar();  // al abrir o cerrar una cotización (actualiza "Pasar a la cotización")
import { utilidad, importacion, convertir, redondear, leerNumero } from "./calculos-precio.js?v=1";

const CLAVE = "abs.cot.calculadoras.v1";
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (k) => (window.absIc ? window.absIc(k) : "");
const fmtN = (v, dec = 0) => new Intl.NumberFormat("es-CL", { minimumFractionDigits: dec, maximumFractionDigits: dec }).format(Number.isFinite(v) ? v : 0);

export function montarCalculadoras({ cfg, tipoCambio = async () => null, editor = () => null, toast = () => {} }) {
  const monedas = cfg.monedas || [{ codigo: "CLP", simbolo: "$", decimales: 0 }];
  const mon = (c) => monedas.find((m) => m.codigo === c) || { codigo: c, simbolo: c, decimales: 2 };
  const fmtM = (v, c) => { const m = mon(c), t = fmtN(v, m.decimales); return ["$", "US$", "€"].includes(m.simbolo) ? `${m.simbolo} ${t}` : `${t} ${m.simbolo}`; };
  const iva = cfg.iva ?? 19;
  const aviso = cfg.centrosCosto?.margenAviso ?? 15;

  const def = {
    abierto: false, min: false, tab: "utilidad", pos: null,
    u: { moneda: "CLP", costo: "", gastosPct: "0", cantidad: "1", fijo: "margen", margen: "25", markup: "", precio: "", ivaPct: String(iva), descripcion: "", destino: "nuevo" },
    im: { moneda: "USD", tc: "", fob: "", flete: "", seguroPresunto: true, seguro: "", arancelPct: "6", ivaPct: String(iva), agente: "", despacho: "", otros: "", cantidad: "1" },
  };
  let s;
  try { const g = JSON.parse(localStorage.getItem(CLAVE) || "null"); s = { ...def, ...g, u: { ...def.u, ...g?.u }, im: { ...def.im, ...g?.im } }; }
  catch { s = structuredClone(def); }
  const guardar = () => { try { localStorage.setItem(CLAVE, JSON.stringify(s)); } catch {} };

  // ---------- estructura ----------
  const fab = document.createElement("button");
  fab.type = "button"; fab.className = "cf-fab"; fab.title = "Calculadoras de utilidad e importaciones";
  fab.innerHTML = `${ic("calculadora")}<span class="lbl">Calculadoras</span>`;
  const win = document.createElement("section");
  win.className = "cf-win"; win.setAttribute("role", "dialog"); win.setAttribute("aria-label", "Calculadoras");
  win.innerHTML = `
    <header class="cf-head" title="Arrastra para mover">
      <span class="cf-grip" aria-hidden="true">${ic("move")}</span>
      <div class="cf-tabs" role="tablist">
        <button type="button" role="tab" data-tab="utilidad">Utilidad</button>
        <button type="button" role="tab" data-tab="importacion">Importación</button>
      </div>
      <span class="grow"></span>
      <button type="button" class="icon-btn sm" data-acc="min" aria-label="Minimizar" title="Minimizar">${ic("minus")}</button>
      <button type="button" class="icon-btn sm" data-acc="cerrar" aria-label="Cerrar" title="Cerrar (Esc)">${ic("x")}</button>
    </header>
    <div class="cf-body"></div>`;
  document.body.append(fab, win);
  const body = win.querySelector(".cf-body");

  const opts = (list, sel) => list.map(([v, t]) => `<option value="${esc(v)}"${v === sel ? " selected" : ""}>${esc(t)}</option>`).join("");
  const campo = (grupo, k, label, extra = "", suf = "") => `<label class="cf-f"><span>${label}</span><span class="cf-in"><input data-g="${grupo}" data-k="${k}" value="${esc(s[grupo][k])}" inputmode="decimal" autocomplete="off"${extra}>${suf ? `<i>${suf}</i>` : ""}</span></label>`;

  function htmlUtilidad() {
    const u = s.u, sim = esc(mon(u.moneda).simbolo);
    return `
      <div class="cf-grid">
        <label class="cf-f"><span>Moneda</span><select data-g="u" data-k="moneda">${opts(monedas.map((m) => [m.codigo, `${m.codigo} · ${m.nombre || m.codigo}`]), u.moneda)}</select></label>
        ${campo("u", "cantidad", "Cantidad")}
        ${campo("u", "costo", "Costo unitario (neto)", ' placeholder="0"', sim)}
        ${campo("u", "gastosPct", "Gastos generales", "", "%")}
      </div>
      <p class="cf-sub">Fija uno de los tres; los otros se calculan.</p>
      <div class="cf-grid cf-tres">
        ${campo("u", "margen", "Margen", ' title="Margen sobre el precio de venta: utilidad ÷ precio"', "%")}
        ${campo("u", "markup", "Recargo", ' title="Recargo (markup) sobre el costo: utilidad ÷ costo"', "%")}
        ${campo("u", "precio", "Precio unitario", ' title="Precio de venta unitario, neto"', sim)}
      </div>
      <div class="cf-grid">${campo("u", "ivaPct", "IVA", "", "%")}</div>
      <dl class="cf-res" id="cfResU"></dl>
      <div class="cf-pasar" id="cfPasar"></div>`;
  }
  function htmlImportacion() {
    const m = s.im, sim = m.moneda === "EUR" ? "€" : "US$";
    return `
      <div class="cf-grid">
        <label class="cf-f"><span>Moneda de compra</span><select data-g="im" data-k="moneda">${opts([["USD", "USD · Dólar"], ["EUR", "EUR · Euro"]], m.moneda)}</select></label>
        <label class="cf-f"><span>Tipo de cambio (CLP)</span><span class="cf-in"><input data-g="im" data-k="tc" value="${esc(m.tc)}" inputmode="decimal" placeholder="—">
          <button type="button" class="icon-btn sm" data-acc="tc" title="Traer el valor del día (Banco Central)" aria-label="Actualizar tipo de cambio">${ic("refresh")}</button></span></label>
      </div>
      <p class="cf-sub" id="cfTcNota"></p>
      <div class="cf-grid cf-tres">
        ${campo("im", "fob", "FOB", ' placeholder="0"', sim)}
        ${campo("im", "flete", "Flete", ' placeholder="0"', sim)}
        ${campo("im", "seguro", "Seguro", m.seguroPresunto ? " disabled" : ' placeholder="0"', sim)}
      </div>
      <label class="check sm cf-check"><input type="checkbox" data-g="im" data-k="seguroPresunto"${m.seguroPresunto ? " checked" : ""}> Sin póliza: seguro presunto 2 % de FOB + flete</label>
      <div class="cf-grid">
        ${campo("im", "arancelPct", "Arancel ad valorem", ' title="6 % general; 0 % con certificado de origen de un tratado de libre comercio"', "%")}
        ${campo("im", "ivaPct", "IVA importación", "", "%")}
      </div>
      <p class="cf-sub">Gastos en Chile, netos de IVA (pesos)</p>
      <div class="cf-grid cf-tres">
        ${campo("im", "agente", "Agente de aduana", ' placeholder="0"', "$")}
        ${campo("im", "despacho", "Despacho", ' placeholder="0"', "$")}
        ${campo("im", "otros", "Otros", ' placeholder="0"', "$")}
      </div>
      <div class="cf-grid">${campo("im", "cantidad", "Unidades del embarque")}</div>
      <dl class="cf-res" id="cfResI"></dl>
      <div class="cf-acc"><button type="button" class="btn sm primary" data-acc="aUtilidad">${ic("arrow-left")} Usar costo unitario en Utilidad</button></div>`;
  }

  function pintar() {
    win.hidden = !s.abierto; fab.hidden = s.abierto;
    win.classList.toggle("min", s.min);
    win.querySelectorAll("[data-tab]").forEach((b) => b.setAttribute("aria-selected", String(b.dataset.tab === s.tab)));
    win.querySelector('[data-acc="min"]').innerHTML = s.min ? ic("chevron-down") : ic("minus");
    win.querySelector('[data-acc="min"]').setAttribute("aria-label", s.min ? "Expandir" : "Minimizar");
    body.innerHTML = s.tab === "utilidad" ? htmlUtilidad() : htmlImportacion();
    calcular();
    if (s.tab === "importacion" && !leerNumero(s.im.tc)) traerTc();
    if (s.abierto) requestAnimationFrame(colocar);
  }

  // ---------- cálculo ----------
  const fila = (t, v, cls = "") => `<dt class="${cls}">${t}</dt><dd class="${cls}">${v}</dd>`;
  let ultU = null, ultI = null;
  function calcular(activo = null) {
    if (s.tab === "utilidad") {
      const u = s.u, r = utilidad(u); ultU = r;
      // Los dos valores que no manda el usuario se reescriben (menos el que está escribiendo).
      const dec = mon(u.moneda).decimales;
      const vals = { margen: fmtN(r.margen, 1), markup: fmtN(r.markup, 1), precio: fmtN(r.precio, dec) };
      for (const k of ["margen", "markup", "precio"]) {
        if (k === u.fijo) continue;
        const el = body.querySelector(`[data-g="u"][data-k="${k}"]`);
        if (el && el !== activo) { el.value = r.valido ? vals[k] : ""; s.u[k] = el.value; }
      }
      body.querySelectorAll('[data-g="u"][data-k="margen"],[data-g="u"][data-k="markup"],[data-g="u"][data-k="precio"]').forEach((el) => el.closest(".cf-f").classList.toggle("fijo", el.dataset.k === u.fijo));
      const tono = !r.valido || r.margen < 0 ? "mal" : r.margen < aviso ? "ojo" : "bien";
      const M = (v) => esc(fmtM(v, u.moneda));
      body.querySelector("#cfResU").innerHTML = !r.valido ? `<dt class="mal">Un margen de 100 % o más no tiene precio posible.</dt><dd></dd>` :
        fila("Costo unitario con gastos", M(r.costoUnit)) +
        fila("Precio de venta unitario", `<b>${M(r.precio)}</b>`) +
        fila("Utilidad unitaria", M(r.utilidadUnit), tono) +
        (leerNumero(u.cantidad) !== 1 ? fila(`Venta neta (${fmtN(leerNumero(u.cantidad), 2).replace(/,00$/, "")} u.)`, M(r.venta)) + fila("Utilidad total", M(r.utilidad), tono) : "") +
        fila(`IVA ${esc(u.ivaPct)} %`, M(r.iva)) +
        fila("Total con IVA", `<b>${M(r.totalConIva)}</b>`) +
        `<dt class="cf-barra ${tono}" style="--m:${Math.max(0, Math.min(100, r.margen))}%"><span></span></dt><dd class="${tono}">Margen ${fmtN(r.margen, 1)} %</dd>`;
      pintarPasar();
    } else {
      const m = s.im, r = importacion({ ...m, gastos: [m.agente, m.despacho, m.otros] }); ultI = r;
      const seg = body.querySelector('[data-g="im"][data-k="seguro"]');
      if (m.seguroPresunto && seg && seg !== activo) seg.value = r.seguro ? fmtN(r.seguro, 2) : "";
      const sim = m.moneda === "EUR" ? "€" : "US$", X = (v) => `${sim} ${fmtN(v, 2)}`, P = (v) => `$ ${fmtN(v, 0)}`;
      const sinTc = !leerNumero(m.tc);
      body.querySelector("#cfResI").innerHTML =
        fila("Valor CIF", `${X(r.cif)}${sinTc ? "" : ` · ${P(r.cifCLP)}`}`) +
        (sinTc ? `<dt class="ojo">Falta el tipo de cambio para pasar a pesos.</dt><dd></dd>` :
          fila(`Arancel ${esc(m.arancelPct)} %`, P(r.arancel)) +
          fila("Gastos en Chile", P(r.gastosCLP)) +
          fila("Costo puesto en bodega (sin IVA)", `<b>${P(r.costo)}</b>`) +
          fila("Costo unitario", `<b>${P(r.unitario)}</b>`) +
          fila(`IVA importación ${esc(m.ivaPct)} % <small>(crédito fiscal)</small>`, P(r.iva), "muted") +
          fila("Desembolso total con IVA", P(r.desembolso)) +
          (r.factor ? fila("Factor sobre FOB", `× ${fmtN(r.factor, 2)}`, "muted") : ""));
    }
    guardar();
  }

  // ---------- pasar el precio a la cotización ----------
  function pintarPasar() {
    const box = body.querySelector("#cfPasar"); if (!box) return;
    const ed = editor();
    if (!ed) { box.innerHTML = `<p class="cf-sub">Abre una cotización para pasarle este precio a un ítem.</p>`; return; }
    const dest = ed.items.some(([i]) => String(i) === s.u.destino) ? s.u.destino : "nuevo";
    box.innerHTML = `
      <div class="cf-grid">
        <label class="cf-f"><span>Pasar a la cotización</span><select data-g="u" data-k="destino">${opts([["nuevo", "Ítem nuevo"], ...ed.items.map(([i, t]) => [String(i), `Ítem ${i + 1} · ${t || "sin descripción"}`])], dest)}</select></label>
        ${dest === "nuevo" ? `<label class="cf-f"><span>Descripción</span><input data-g="u" data-k="descripcion" value="${esc(s.u.descripcion)}" placeholder="Opcional" autocomplete="off"></label>` : "<span></span>"}
      </div>
      <div class="cf-acc"><button type="button" class="btn sm primary" data-acc="pasar">${ic("check")} ${dest === "nuevo" ? "Agregar ítem" : "Poner precio"}${ed.moneda !== s.u.moneda ? ` en ${esc(ed.moneda)}` : ""}</button></div>`;
  }
  async function pasar() {
    const ed = editor(); if (!ed || !ultU?.valido) return;
    let precio = ultU.precio;
    if (ed.moneda !== s.u.moneda) {
      const valores = { [s.u.moneda]: await tipoCambio(s.u.moneda), [ed.moneda]: await tipoCambio(ed.moneda) };
      precio = convertir(precio, s.u.moneda, ed.moneda, valores);
      if (precio == null) { toast(`No tengo el valor del día para pasar de ${s.u.moneda} a ${ed.moneda}. Cambia la moneda de la calculadora a ${ed.moneda}.`); return; }
    }
    precio = redondear(precio, mon(ed.moneda).decimales);
    const dest = ed.items.some(([i]) => String(i) === s.u.destino) ? Number(s.u.destino) : null;
    if (dest == null) { ed.agregar({ descripcion: s.u.descripcion.trim(), cantidad: leerNumero(s.u.cantidad) || 1, precio }); s.u.descripcion = ""; toast(`Ítem agregado con precio ${fmtM(precio, ed.moneda)}.`); }
    else { ed.fijarPrecio(dest, precio); toast(`Precio del ítem ${dest + 1}: ${fmtM(precio, ed.moneda)}.`); }
    pintarPasar(); guardar();
  }

  // ---------- importación → utilidad ----------
  async function aUtilidad() {
    if (!ultI || !leerNumero(s.im.tc)) { toast("Falta el tipo de cambio."); return; }
    let costo = ultI.unitario;
    if (s.u.moneda !== "CLP") {
      const v = convertir(costo, "CLP", s.u.moneda, { [s.u.moneda]: await tipoCambio(s.u.moneda) });
      if (v == null) { s.u.moneda = "CLP"; } else costo = v;
    }
    s.u.costo =String(redondear(costo, mon(s.u.moneda).decimales)).replace(".", ",");
    s.u.cantidad = s.im.cantidad || "1";
    s.tab = "utilidad"; pintar();
  }

  async function traerTc() {
    const nota = body.querySelector("#cfTcNota"); if (nota) nota.textContent = "Buscando el valor del día…";
    const v = await tipoCambio(s.im.moneda).catch(() => null);
    const nota2 = body.querySelector("#cfTcNota");
    if (v) {
      s.im.tc = String(v).replace(".", ",");
      const el = body.querySelector('[data-g="im"][data-k="tc"]'); if (el) el.value = s.im.tc;
      if (nota2) nota2.textContent = `${s.im.moneda === "EUR" ? "Euro" : "Dólar observado"} del día (Banco Central). Puedes cambiarlo.`;
      calcular();
    } else if (nota2) nota2.textContent = "No pude traer el valor del día: escríbelo a mano.";
  }

  // ---------- eventos ----------
  body.addEventListener("input", (e) => {
    const el = e.target.closest("[data-g]"); if (!el || el.type === "checkbox" || el.tagName === "SELECT") return;
    s[el.dataset.g][el.dataset.k] = el.value;
    if (el.dataset.g === "u" && ["margen", "markup", "precio"].includes(el.dataset.k)) s.u.fijo = el.dataset.k;
    if (el.dataset.k === "descripcion") { guardar(); return; }
    calcular(el);
  });
  body.addEventListener("change", (e) => {
    const el = e.target.closest("[data-g]"); if (!el) return;
    const g = el.dataset.g, k = el.dataset.k;
    if (el.type === "checkbox") { s[g][k] = el.checked; pintar(); return; }
    if (el.tagName === "SELECT") {
      s[g][k] = el.value;
      if (g === "im" && k === "moneda") { s.im.tc = ""; pintar(); return; }
      if (k === "destino") { pintarPasar(); guardar(); return; }
      pintar(); return;
    }
  });
  win.addEventListener("click", (e) => {
    const t = e.target.closest("[data-tab],[data-acc]"); if (!t) return;
    if (t.dataset.tab) { s.tab = t.dataset.tab; s.min = false; pintar(); return; }
    const a = t.dataset.acc;
    if (a === "cerrar") { s.abierto = false; guardar(); pintar(); fab.focus(); }
    if (a === "min") { s.min = !s.min; guardar(); pintar(); }
    if (a === "tc") traerTc();
    if (a === "aUtilidad") aUtilidad();
    if (a === "pasar") pasar();
  });
  win.addEventListener("keydown", (e) => { if (e.key === "Escape") { s.abierto = false; guardar(); pintar(); fab.focus(); } });
  fab.addEventListener("click", () => { s.abierto = true; s.min = false; guardar(); pintar(); win.querySelector("input:not([disabled]),select")?.focus({ preventScroll: true }); });

  // ---------- arrastrar ----------
  const head = win.querySelector(".cf-head");
  function colocar() {
    if (win.hidden) return;
    const w = win.offsetWidth, h = win.offsetHeight, W = innerWidth, H = innerHeight;
    let { x, y } = s.pos || { x: W - w - 24, y: Math.max(72, H - h - 96) };
    x = Math.min(Math.max(8, x), Math.max(8, W - w - 8));
    y = Math.min(Math.max(8, y), Math.max(8, H - Math.min(h, 56) - 8)); // la barra siempre queda a la vista
    win.style.left = `${x}px`; win.style.top = `${y}px`;
  }
  let arr = null;
  head.addEventListener("pointerdown", (e) => {
    if (e.target.closest("button,select,input") || e.button > 0) return;
    const r = win.getBoundingClientRect();
    arr = { id: e.pointerId, dx: e.clientX - r.left, dy: e.clientY - r.top };
    head.setPointerCapture(e.pointerId); win.classList.add("arrastrando"); e.preventDefault();
  });
  head.addEventListener("pointermove", (e) => {
    if (!arr || e.pointerId !== arr.id) return;
    s.pos = { x: e.clientX - arr.dx, y: e.clientY - arr.dy }; colocar();
  });
  const soltar = (e) => { if (!arr || e.pointerId !== arr.id) return; arr = null; win.classList.remove("arrastrando"); const r = win.getBoundingClientRect(); s.pos = { x: r.left, y: r.top }; guardar(); };
  head.addEventListener("pointerup", soltar);
  head.addEventListener("pointercancel", soltar);
  head.addEventListener("dblclick", (e) => { if (!e.target.closest("button")) { s.min = !s.min; guardar(); pintar(); } });
  addEventListener("resize", colocar);

  pintar();
  return { refrescar: () => { if (s.tab === "utilidad" && s.abierto) pintarPasar(); }, abrir: () => fab.click() };
}
