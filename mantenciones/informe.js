// Crear informe mensual (/mantenciones/informe.html): actividades con fotos → Word con el formato del informe
// anterior → PDF vinculado al mes de la bitácora (pedido de Ignacio, 2026-12-16).
//
// Dónde queda cada cosa (biblioteca del sitio del contrato, carpeta "<carpeta>/<contrato>/"):
//   Plantilla/<archivo>.docx     el Word del informe que sirve de base (se elige una vez por contrato)
//   Borradores/<AAAA-MM>.json    el borrador del mes (textos y referencias a las fotos)
//   Borradores/<AAAA-MM>/<id>    las fotos del borrador (ya achicadas)
//   <N° informe>.docx / .pdf     el Word generado y el PDF emitido (el PDF queda en el mes de la bitácora)
// Modo demo: ?demo=1 (plantilla ficticia; la conversión a PDF es simulada).
import { getAuth, demoAuth } from "/sharepoint/auth.js";
import { GraphLibrary } from "/sharepoint/graph.js";
import { RoleRegistry, MockRoleRegistry, DEMO_USERS } from "/sharepoint/roles.js";
import { cargarJSZip } from "/cotizaciones/word.js";
import { sugerirPalabras } from "./sugerencias.js";
import { armarInforme, analizarBase, nombreInforme, fechaDMA, lineasTexto, ordenarPorArea, revisionDe, siguienteRevision } from "./informe-word.js";
import {
  mantencionesConfig, permisosMantenciones, MantencionesStore, MockMantencionesStore, etiquetaPeriodo, periodoValido, siguienteInforme,
  siguientePeriodo, registroPorInforme, areasDe, parseLista,
} from "./datos.js";

const $ = (id) => document.getElementById(id);
const P = new URLSearchParams(location.search);
const DEMO = P.has("demo");
const cfg = mantencionesConfig();
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const ic = (n) => (window.absIc ? window.absIc(n) : "");
const plural = (n, s, p = s + "s") => `${n} ${n === 1 ? s : p}`;
const opciones = (list, sel) => list.map(([v, t]) => `<option value="${esc(v)}"${v === sel ? " selected" : ""}>${esc(t)}</option>`).join("");
const uid = () => Math.random().toString(36).slice(2, 10);
const hoy = () => new Date().toISOString().slice(0, 10);
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const state = { store: null, me: null, perm: permisosMantenciones(null), contratos: [], registros: [], b: null, base: null, ocupado: false, sucio: false };

function toast(msg) { const t = $("toast"); t.textContent = msg; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 3500); }
function banner(msg, error = false) { const b = $("banner"); b.hidden = !msg; b.className = "banner" + (error ? " error" : ""); b.textContent = msg || ""; }
const contrato = () => state.contratos.find((c) => c.codigo === state.b?.contrato) || null;
const rutaBorrador = (periodo) => `Borradores/${periodo}.json`;

// ---------- borrador ----------
// El informe se arma por áreas: cada área con sus trabajos (título obligatorio; detalle y fotos opcionales).
// Las actividades quedan siempre en el orden de sus áreas (así el número 2.N en pantalla es el del Word).
function ordenar(b = state.b) { b.actividades = ordenarPorArea(b.actividades, b.areas); }
const actividadVacia = (x = {}) => ({ id: uid(), area: "", titulo: "", texto: "", columnas: 1, fotos: [], ...x });
function borradorNuevo(codigo, periodo) {
  const regs = state.registros.filter((r) => r.contrato === codigo);
  const ult = regs.filter((r) => r.informe).sort((a, b) => b.periodo.localeCompare(a.periodo))[0];
  const p = periodoValido(periodo) ? periodo : (ult ? siguientePeriodo(ult.periodo) : hoy().slice(0, 7));
  const previo = JSON.parse(localStorage.getItem("mant-inf-firmas") || "{}");
  const delMes = regs.find((r) => r.periodo === p && r.informe); // el mes ya tiene N° en la bitácora: ése
  return { contrato: codigo, periodo: p, numero: delMes?.informe || siguienteInforme(state.registros, codigo), fecha: hoy(), prep: previo.prep || "", rev: previo.rev || "", apro: previo.apro || "",
    areas: [], actividades: [], word: null, guardado: "", obs: "", revisiones: [], emitido: null };
}
// Para guardar: sin blobs ni URLs locales.
const paraGuardar = (b) => ({ ...b, actividades: b.actividades.map((a) => ({ ...a, fotos: a.fotos.map(({ local, url, ...f }) => f) })) });

async function cargarBorrador(codigo, periodo) {
  const c = state.contratos.find((x) => x.codigo === codigo);
  let b = borradorNuevo(codigo, periodo);
  if (c) {
    try {
      const blob = await state.store.leerRuta(c.sitio, c.codigo, rutaBorrador(b.periodo));
      if (blob) b = { ...b, ...JSON.parse(await blob.text()), contrato: codigo };
    } catch (e) { console.warn("No se pudo leer el borrador", e); }
  }
  b.actividades = (b.actividades || []).map((a) => actividadVacia({ ...a, area: String(a.area || "").trim() || "General", fotos: (a.fotos || []).map((f) => ({ ...f })) }));
  b.areas = [...new Set([...(b.areas || []), ...b.actividades.map((a) => a.area)])];
  b.revisiones = b.revisiones || []; b.obs = b.obs || ""; b.emitido = b.emitido || null;
  ordenar(b);
  state.b = b; state.sucio = false;
  await cargarBase();
  render();
  miniaturas();
}
// Miniaturas de las fotos ya guardadas en SharePoint.
async function miniaturas() {
  for (const a of state.b.actividades) for (const f of a.fotos) {
    if (f.url || !f.ref) continue;
    try { f.local = await state.store.archivo(f.ref); f.url = URL.createObjectURL(f.local); const img = document.querySelector(`[data-foto="${f.id}"] img`); if (img) img.src = f.url; }
    catch (e) { console.warn("Foto no disponible", e); }
  }
}

// ---------- plantilla ----------
async function cargarBase() {
  state.base = null;
  const c = contrato();
  if (!c?.plantilla) return;
  try {
    const JSZip = await cargarJSZip();
    const zip = await JSZip.loadAsync(await (await state.store.archivo(c.plantilla)).arrayBuffer());
    state.base = analizarBase(await zip.file("word/document.xml").async("string"), zip.file("word/styles.xml") ? await zip.file("word/styles.xml").async("string") : "");
    if (!state.b.numero && state.base.numero) {
      const m = /^(.*[_-])(\d+)$/.exec(state.base.numero);
      if (m) state.b.numero = `${m[1]}${String(Number(m[2]) + 1).padStart(m[2].length, "0")} REV.1`;
    }
  } catch (e) { state.base = { error: e.message }; }
}
async function elegirPlantilla(file) {
  const c = contrato();
  if (!c || !file) return;
  if (!/\.docx$/i.test(file.name)) { toast("La plantilla tiene que ser un Word (.docx)."); return; }
  ocupado(true, "Subiendo la plantilla…");
  try {
    const JSZip = await cargarJSZip(), zip = await JSZip.loadAsync(await file.arrayBuffer());
    const base = analizarBase(await zip.file("word/document.xml").async("string"), await zip.file("word/styles.xml")?.async("string") || "");
    if (!base.tieneActividades) throw new Error("Ese Word no tiene el título \"Actividades realizadas\" (con estilo Título 1). Usa el Word de un informe mensual.");
    const ref = await state.store.subirArchivo(c.sitio, c.codigo, `Plantilla/${file.name}`, file);
    const g = await state.store.guardarContrato({ ...c, plantilla: { driveId: ref.driveId, itemId: ref.itemId, nombre: ref.nombre, webUrl: ref.webUrl || "" } });
    state.contratos = state.contratos.map((x) => (x.codigo === c.codigo ? g : x));
    await cargarBase();
    toast("Plantilla guardada para el contrato.");
  } catch (e) { toast(e.message); }
  ocupado(false); render();
}

// ---------- fotos ----------
// Achica las fotos grandes (las del celular pesan 4-6 MB): máx. 1600 px, JPEG. Las capturas PNG chicas quedan igual.
async function prepararFoto(file) {
  const bmp = await createImageBitmap(file);
  const { width: w, height: h } = bmp, max = 1600, k = Math.min(1, max / Math.max(w, h));
  if (/png/i.test(file.type) && k === 1 && file.size < 1.5e6) { bmp.close?.(); return { blob: file, ancho: w, alto: h }; }
  const cv = document.createElement("canvas"); cv.width = Math.round(w * k); cv.height = Math.round(h * k);
  const g = cv.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(bmp, 0, 0, cv.width, cv.height); bmp.close?.();
  const blob = await new Promise((r) => cv.toBlob(r, "image/jpeg", 0.85));
  return { blob, ancho: cv.width, alto: cv.height };
}
// El nombre del archivo sirve de pie sólo si dice algo ("tablero CV-04.jpg"); "IMG_2031.jpg" o "foto4.png", no.
const pieDeArchivo = (n) => { const t = n.replace(/\.[^.]+$/, "").replace(/[_]+/g, " ").trim(); return /[a-záéíóúñ]{3,}.*\s.*\S/i.test(t) && !/^(IMG|DSC|PXL|WhatsApp|Screenshot|Captura de pantalla)\b/i.test(t) ? t : ""; };
async function agregarFotos(a, files) {
  for (const file of [...files].filter((f) => /^image\//.test(f.type))) {
    try {
      const { blob, ancho, alto } = await prepararFoto(file);
      a.fotos.push({ id: uid(), ref: null, local: blob, url: URL.createObjectURL(blob), ancho, alto, pie: pieDeArchivo(file.name), nombre: file.name });
    } catch (e) { toast(`No se pudo leer ${file.name}.`); }
  }
  state.sucio = true; render();
}

// ---------- vista ----------
function vistaPlantilla() {
  const c = contrato(), b = state.base;
  const ayuda = `<p class="muted sm">Sube el Word de un informe ya emitido (por ejemplo, el más completo). Se mantienen su portada, logos, encabezado, pie e introducción; las actividades se reemplazan por las de este mes.</p>`;
  const subir = `<label class="btn sm">${ic("upload")} ${c?.plantilla ? "Cambiar plantilla" : "Subir Word base (.docx)"}<input type="file" id="plantillaFile" accept=".docx,${DOCX}" hidden></label>`;
  if (!c?.plantilla) return `<div class="inf-plant falta"><div><b>Falta la plantilla de este contrato.</b>${ayuda}</div>${subir}</div>`;
  const info = b?.error ? `<span class="err">No se pudo leer: ${esc(b.error)}</span>`
    : b ? `Base: <b>${esc(b.numero || "sin N°")}</b>${b.periodo ? ` · ${esc(etiquetaPeriodo(b.periodo))}` : ""} · ${plural(b.actividades, "actividad", "actividades")} y ${plural(b.ilustraciones, "ilustración", "ilustraciones")} (se reemplazan)` : "Leyendo la plantilla…";
  return `<div class="inf-plant"><div>${ic("file-text")} <b>${esc(c.plantilla.nombre)}</b><br><span class="muted sm">${info}</span></div>${subir}</div>`;
}
function vistaActividad(a, i, primero, ultimo) {
  const fotos = a.fotos.map((f, j) => `<figure class="inf-foto" data-foto="${f.id}">
      <img src="${esc(f.url || "")}" alt="" loading="lazy">
      <input data-pie="${i}:${j}" value="${esc(f.pie || "")}" placeholder="Pie de la foto" aria-label="Pie de la foto ${j + 1}">
      <div class="inf-foto-acts">
        <button type="button" class="icon-btn" data-fmov="${i}:${j}:-1" ${j === 0 ? "disabled" : ""} aria-label="Mover antes">←</button>
        <button type="button" class="icon-btn" data-fmov="${i}:${j}:1" ${j === a.fotos.length - 1 ? "disabled" : ""} aria-label="Mover después">→</button>
        <button type="button" class="icon-btn" data-fquitar="${i}:${j}" aria-label="Quitar foto">${ic("x")}</button></div></figure>`).join("");
  return `<article class="card inf-act" data-act="${i}">
    <div class="inf-act-head"><span class="inf-num" title="Queda como ${state.numCap || 2}.${i + 1} en el informe">${i + 1}</span>
      <input class="inf-tit" data-k="titulo" data-a="${i}" value="${esc(a.titulo)}" placeholder="Título del trabajo realizado (va al índice del informe)" aria-label="Título del trabajo" required>
      <button type="button" class="icon-btn" data-mov="${i}:-1" ${primero ? "disabled" : ""} aria-label="Subir trabajo">${ic("arrow-up")}</button>
      <button type="button" class="icon-btn" data-mov="${i}:1" ${ultimo ? "disabled" : ""} aria-label="Bajar trabajo">${ic("arrow-down")}</button>
      <button type="button" class="icon-btn" data-quitar="${i}" aria-label="Quitar trabajo">${ic("trash")}</button></div>
    <label>Detalle <span class="muted sm">(opcional y breve; un párrafo por línea)</span><textarea data-k="texto" data-a="${i}" rows="2">${esc(a.texto)}</textarea></label>
    ${a.fotos.length > 1 ? `<label class="inf-cols-fotos">Fotos por fila<select data-k="columnas" data-a="${i}">${opciones([["1", "1 (grandes)"], ["2", "2 (lado a lado)"]], String(a.columnas || 1))}</select></label>` : ""}
    <div class="inf-fotos ${Number(a.columnas) === 2 ? "dos" : ""}">${fotos}
      <label class="inf-drop" data-drop="${i}">${ic("upload")}<span>Agregar fotos o capturas</span><span class="muted sm">o arrástralas aquí</span>
        <input type="file" accept="image/*" multiple data-fotos="${i}" hidden></label></div>
  </article>`;
}
function vistaArea(ar, k) {
  const acts = state.b.actividades.map((a, i) => [a, i]).filter(([a]) => a.area === ar);
  return `<section class="inf-area" data-area="${k}">
    <div class="inf-area-head"><span class="eyebrow">Área</span>
      <input class="inf-area-nom" data-areanom="${k}" value="${esc(ar)}" list="areasList" aria-label="Nombre del área">
      <span class="muted sm">${plural(acts.length, "trabajo")}</span>
      <button type="button" class="icon-btn" data-amov="${k}:-1" ${k === 0 ? "disabled" : ""} aria-label="Subir área">${ic("arrow-up")}</button>
      <button type="button" class="icon-btn" data-amov="${k}:1" ${k === state.b.areas.length - 1 ? "disabled" : ""} aria-label="Bajar área">${ic("arrow-down")}</button>
      <button type="button" class="icon-btn" data-aquitar="${k}" aria-label="Quitar área">${ic("trash")}</button></div>
    ${acts.map(([a, i], j) => vistaActividad(a, i, j === 0, j === acts.length - 1)).join("")}
    <div class="inf-area-pie"><button type="button" class="btn sm inf-agregar" data-agregar="${k}">${ic("plus")} Agregar trabajo en ${esc(ar)}</button>
      <button type="button" class="btn sm" data-ains="${k + 1}" title="Crea un área nueva justo debajo de ésta">${ic("plus")} Nueva área debajo</button></div>
  </section>`;
}
// Inserta un área nueva en la posición k (con un trabajo vacío) y deja su nombre listo para escribir.
function insertarArea(k) {
  const b = state.b; let n = 1, nom = "Nueva área";
  while (b.areas.some((x) => x.toLowerCase() === nom.toLowerCase())) nom = `Nueva área ${++n}`;
  b.areas.splice(k, 0, nom); b.actividades.push(actividadVacia({ area: nom })); ordenar(); state.sucio = true; render();
  const inp = $("view").querySelector(`[data-areanom="${b.areas.indexOf(nom)}"]`);
  if (inp) { inp.scrollIntoView({ block: "center" }); inp.focus(); inp.select(); }
}
function agregarArea(nombre) {
  const n = String(nombre || "").trim();
  if (!n) return false;
  if (!state.b.areas.some((x) => x.toLowerCase() === n.toLowerCase())) state.b.areas.push(n);
  return true;
}
function render() {
  const v = $("view");
  if (!state.perm.editar) { v.innerHTML = `<p class="empty">Sólo el equipo de Absolute (ingenieros, jefes y administradores) crea informes.</p>`; return; }
  if (!state.contratos.length) { v.innerHTML = `<p class="empty">Primero registra un contrato en <a href="./#/contratos">Contratos y acceso</a>.</p>`; return; }
  const b = state.b, regMes = state.registros.find((r) => r.contrato === b.contrato && r.periodo === b.periodo);
  // Sugerencias: áreas de la bitácora del contrato y las plantas del contrato ("Planta San José · A220 · DLC").
  const areas = [...new Map([...areasDe(state.registros.filter((r) => r.contrato === b.contrato)),
    ...String(contrato()?.planta || "").split(/\s*[·/,;]\s*/).map((x) => x.trim()).filter(Boolean)].map((x) => [x.toLowerCase(), x])).values()];
  const fotos = b.actividades.reduce((s, a) => s + a.fotos.length, 0);
  v.innerHTML = `<div class="inf-cols">
   <div class="inf-main">
    <section class="card inf-datos">
      <div class="inf-grid">
        <label>Contrato<select id="fContrato">${opciones(state.contratos.map((c) => [c.codigo, `${c.cliente} · ${c.codigo}`]), b.contrato)}</select></label>
        <label>Mes<input id="fPeriodo" type="month" value="${esc(b.periodo)}"></label>
        <label>N° de informe<input data-b="numero" value="${esc(b.numero)}" placeholder="042401_INFMAN_024 REV.1"></label>
        <label>Fecha de emisión<input data-b="fecha" type="date" value="${esc(b.fecha)}"></label>
      </div>
      <div class="inf-grid tres">
        <label>Preparado por<input data-b="prep" value="${esc(b.prep)}" placeholder="Iniciales"></label>
        <label>Revisado por<input data-b="rev" value="${esc(b.rev)}" placeholder="Iniciales"></label>
        <label>Aprobado por<input data-b="apro" value="${esc(b.apro)}" placeholder="Iniciales"></label>
      </div>
      ${(b.revisiones || []).length ? `<label>Motivo de la revisión ${esc(revisionDe(b.numero))} <span class="muted sm">(va en "Observaciones" de la tabla de revisiones)</span>
        <input id="fObs" data-b="obs" value="${esc(b.obs)}" placeholder="Ej.: corrección de fotos y títulos" ${b.emitido ? "disabled" : ""}></label>` : ""}
      ${vistaPlantilla()}
    </section>
    <div class="bar inf-bar"><h2 class="section-title">Trabajos del mes por área · ${plural(b.areas.length, "área")} · ${plural(b.actividades.length, "trabajo")} · ${plural(fotos, "foto")}</h2>
      <span class="grow"></span><button type="button" class="btn sm" data-ains="${b.areas.length}">${ic("plus")} Nueva área</button>
      ${regMes?.trabajos?.length ? `<button type="button" class="btn sm" id="btnPrecargar">${ic("file-sheet")} Traer desde la bitácora (${regMes.trabajos.length})</button>` : ""}</div>
    ${b.areas.length ? "" : `<p class="empty">Empieza por las áreas donde se trabajó este mes (por ejemplo "Tranque Las Cruces DLC" o "Planta San José Área 220"). Dentro de cada área escribe los títulos de los trabajos realizados; las fotos con su pie se agregan a cada trabajo.</p>`}
    ${b.areas.map((ar, k) => vistaArea(ar, k)).join("")}
    <div class="inf-nueva-area"><input id="nuevaArea" list="areasList" placeholder="Nombre del área (como aparecerá en el informe)" aria-label="Nueva área">
      <button type="button" class="btn" id="btnArea">${ic("plus")} Agregar área</button></div>
    <datalist id="areasList">${areas.filter((x) => !b.areas.includes(x)).map((x) => `<option value="${esc(x)}">`).join("")}</datalist>
   </div>
   <aside class="inf-side">
    <section class="card">
      <h2 class="section-title">Pasos</h2>
      <ol class="inf-pasos">
        <li><b>Guardar borrador.</b> Queda en SharePoint con sus fotos; se puede seguir otro día.</li>
        <li><b>Generar Word.</b> Se descarga y queda guardado junto a los informes. Si quieres, ábrelo y ajústalo; al abrirlo, Word actualiza el índice con los números de página (guárdalo).</li>
        <li><b>Emitir PDF.</b> Convierte el Word guardado a PDF y lo deja en ${esc(etiquetaPeriodo(b.periodo))} de la bitácora, con los títulos como temas y palabras clave sugeridas.</li>
      </ol>
      ${b.emitido ? `<div class="inf-emitido">${ic("check")} <div><b>Emitido · REV.${esc(b.emitido.revision)}</b><br><span class="muted sm">${esc(b.emitido.pdf || "")} · ${esc(fechaDMA(b.emitido.fecha))}</span></div></div>` : ""}
      <div class="inf-acciones">
        <button type="button" class="btn" id="btnVista" ${state.ocupado || !contrato()?.plantilla || !b.actividades.length ? "disabled" : ""}>${ic("eye")} Vista previa</button>
        ${b.emitido ? `<button type="button" class="btn primary" id="btnRevision" ${state.ocupado ? "disabled" : ""}>${ic("pencil")} Editar: nueva revisión REV.${esc(siguienteRevision(b.emitido.revision))}</button>` : `
        <button type="button" class="btn" id="btnGuardar" ${state.ocupado ? "disabled" : ""}>${ic("check")} Guardar borrador</button>
        <button type="button" class="btn" id="btnWord" ${state.ocupado || !contrato()?.plantilla || !b.actividades.length ? "disabled" : ""}>${ic("file-text")} Generar Word</button>
        <button type="button" class="btn primary" id="btnEmitir" ${state.ocupado || !b.word ? "disabled" : ""}>${ic("upload")} Emitir PDF y vincular</button>`}
      </div>
      ${(b.revisiones || []).length ? `<h3 class="section-title inf-rev-t">Revisiones</h3><ul class="inf-revs">
        ${b.emitido ? "" : `<li><b>REV.${esc(revisionDe(b.numero))}</b> <span class="muted">en edición</span></li>`}
        ${b.revisiones.map((r) => `<li><b>REV.${esc(r.revision)}</b> · ${esc(r.fecha)} <span class="muted">${esc(r.obs || "")}</span></li>`).join("")}</ul>` : ""}
      <p class="note" id="estado">${esc(state.msg || (b.word ? `Word guardado: ${b.word.nombre}` : b.guardado ? `Borrador guardado ${new Date(b.guardado).toLocaleString("es-CL")}` : "Aún sin guardar."))}</p>
      ${b.word?.webUrl ? `<p><a class="linkish sm" href="${esc(b.word.webUrl)}" target="_blank" rel="noopener">Abrir el Word en SharePoint</a></p>` : ""}
      ${regMes?.archivo ? `<p class="note">${esc(etiquetaPeriodo(b.periodo))} ya tiene un PDF (${esc(regMes.archivo.nombre)}). Al emitir se reemplaza el enlace del mes.</p>` : ""}
    </section>
   </aside></div>`;
}
function ocupado(si, msg = "") { state.ocupado = si; state.msg = msg; const e = $("estado"); if (e) e.textContent = msg; ["btnGuardar", "btnWord", "btnEmitir", "btnVista", "btnRevision"].forEach((id) => { const x = $(id); if (x) x.disabled = si || x.disabled; }); }

// ---------- acciones ----------
async function guardarBorrador({ silencioso = false } = {}) {
  const c = contrato(), b = state.b;
  if (!c) return;
  const total = b.actividades.reduce((s, a) => s + a.fotos.filter((f) => !f.ref).length, 0);
  let n = 0;
  for (const a of b.actividades) for (const f of a.fotos) {
    if (f.ref || !f.local) continue;
    ocupado(true, `Subiendo fotos… ${++n} de ${total}`);
    const ext = /png/i.test(f.local.type) ? "png" : "jpg";
    const r = await state.store.subirArchivo(c.sitio, c.codigo, `Borradores/${b.periodo}/${f.id}.${ext}`, f.local);
    f.ref = { driveId: r.driveId, itemId: r.itemId, nombre: r.nombre, tipo: f.local.type };
  }
  ocupado(true, "Guardando el borrador…");
  b.guardado = new Date().toISOString();
  const json = new Blob([JSON.stringify(paraGuardar(b))], { type: "application/json" });
  await state.store.subirArchivo(c.sitio, c.codigo, rutaBorrador(b.periodo), json);
  localStorage.setItem("mant-inf-firmas", JSON.stringify({ prep: b.prep, rev: b.rev, apro: b.apro }));
  state.sucio = false;
  ocupado(false);
  if (!silencioso) toast("Borrador guardado.");
}
function validar() {
  const b = state.b, err = [];
  if (!b.numero.trim()) err.push("falta el N° de informe");
  if (!periodoValido(b.periodo)) err.push("falta el mes");
  if (!b.actividades.length) err.push("no hay trabajos: agrega un área y sus títulos");
  b.actividades.forEach((a, i) => { if (!a.titulo.trim()) err.push(`el trabajo ${i + 1} (${a.area}) no tiene título`); });
  return err;
}
// Arma el Word en memoria (para la vista previa y para generarlo).
async function armarBlob() {
  const c = contrato(), b = state.b;
  const JSZip = await cargarJSZip();
  const zip = await JSZip.loadAsync(await (await state.store.archivo(c.plantilla)).arrayBuffer());
  const fotos = new Map();
  for (const a of b.actividades) for (const f of a.fotos) {
    const blob = f.local || (f.ref ? await state.store.archivo(f.ref) : null);
    if (blob) fotos.set(f.id, { bytes: new Uint8Array(await blob.arrayBuffer()), tipo: blob.type || f.ref?.tipo || "image/jpeg" });
  }
  const firmas = { fecha: fechaDMA(b.fecha), prep: b.prep.trim(), rev: b.rev.trim(), apro: b.apro.trim() };
  // Con revisiones anteriores, la tabla de la portada lleva una fila por revisión (la vigente arriba).
  const revisiones = (b.revisiones || []).length ? [{ ...firmas, revision: revisionDe(b.numero), obs: b.obs.trim() || "Revisión" }, ...b.revisiones] : null;
  const datos = { areas: b.areas, numero: b.numero.trim(), periodo: b.periodo, ...firmas, revisiones,
    actividades: b.actividades.map((a) => ({ ...a, fotos: a.fotos.map((f) => ({ ref: f.id, ancho: f.ancho, alto: f.alto, pie: f.pie, nombre: f.nombre })) })) };
  await armarInforme(zip, datos, fotos);
  return zip.generateAsync({ type: "blob", mimeType: DOCX, compression: "DEFLATE" });
}
async function generarWord() {
  const err = validar();
  if (err.length) { toast(`No se puede generar: ${err.join(", ")}.`); return; }
  const c = contrato(), b = state.b;
  try {
    await guardarBorrador({ silencioso: true });
    ocupado(true, "Armando el Word…");
    const blob = await armarBlob();
    const nombre = nombreInforme(b.numero);
    descargar(blob, nombre);
    ocupado(true, "Guardando el Word en SharePoint…");
    const r = await state.store.subirArchivo(c.sitio, c.codigo, nombre, new File([blob], nombre, { type: DOCX }));
    b.word = { driveId: r.driveId, itemId: r.itemId, nombre: r.nombre, webUrl: r.webUrl || "" };
    await guardarBorrador({ silencioso: true });
    toast("Word generado y guardado.");
  } catch (e) { console.error(e); toast(`No se pudo generar el Word: ${e.message}`); }
  ocupado(false); render();
}

// ---------- vista previa ----------
const DOCX_PREVIEW = "https://cdn.jsdelivr.net/npm/docx-preview@0.3.6/dist/docx-preview.min.js";
let previewP = null;
function cargarVistaPrevia() {
  return (previewP ||= cargarJSZip().then(() => (window.docx?.renderAsync ? window.docx : new Promise((ok, mal) => {
    const sc = document.createElement("script"); sc.src = DOCX_PREVIEW;
    sc.onload = () => ok(window.docx); sc.onerror = () => { previewP = null; mal(new Error("No se pudo cargar la vista previa (sin conexión).")); };
    document.head.appendChild(sc);
  }))));
}
// Vista previa fiel: el Word se sube como borrador y Microsoft 365 lo convierte a PDF (igual que al emitir).
// En la demostración, o si la conversión falla, se dibuja el Word en la página (docx-preview: aproximado en la portada).
async function vistaPrevia() {
  const err = validar();
  if (err.length) { toast(`Falta para la vista previa: ${err.join(", ")}.`); return; }
  const dlg = $("dlgVista"), cont = $("vistaCont"), nota = $("vistaNota"), c = contrato(), b = state.b;
  $("dlgVistaT").textContent = `Vista previa · ${b.numero}`;
  cont.innerHTML = `<p class="muted vista-cargando">${ic("spinner")} Armando el informe…</p>`;
  nota.textContent = "El índice muestra los títulos; los números de página los pone Word al abrir el archivo.";
  dlg.showModal();
  if (state.vistaUrl) { URL.revokeObjectURL(state.vistaUrl); state.vistaUrl = null; }
  let blob;
  try { blob = await armarBlob(); } catch (e) { cont.innerHTML = `<p class="err vista-cargando">No se pudo armar el informe: ${esc(e.message)}</p>`; return; }
  if (!DEMO) {
    try {
      cont.innerHTML = `<p class="muted vista-cargando">${ic("spinner")} Convirtiendo a PDF con Microsoft 365…</p>`;
      const ref = await state.store.subirArchivo(c.sitio, c.codigo, `Borradores/${b.periodo}/vista-previa.docx`, new File([blob], "vista-previa.docx", { type: DOCX }));
      const pdf = await state.store.convertirPdf(ref);
      if (!dlg.open) return;
      state.vistaUrl = URL.createObjectURL(new Blob([pdf], { type: "application/pdf" }));
      cont.innerHTML = `<iframe class="vista-pdf" src="${state.vistaUrl}" title="Vista previa del informe"></iframe>`;
      return;
    } catch (e) { console.warn("Vista previa con Microsoft 365 no disponible", e); }
  }
  try {
    const docx = await cargarVistaPrevia();
    if (!dlg.open) return;
    cont.innerHTML = "";
    nota.textContent = "Vista aproximada (la portada puede verse desordenada). Para verla exacta, genera el Word.";
    await docx.renderAsync(blob, cont, null, { className: "docx", inWrapper: true, renderHeaders: true, renderFooters: true, experimental: true });
  } catch (e) { console.error(e); cont.innerHTML = `<p class="err vista-cargando">No se pudo mostrar la vista previa: ${esc(e.message)}</p>`; }
}

// ---------- revisiones ----------
// Un informe emitido se edita como una revisión nueva: REV.1 → REV.2. La anterior queda en la tabla de revisiones.
async function nuevaRevision() {
  const b = state.b, r = revisionDe(b.numero) || "1", sig = siguienteRevision(r);
  if (!confirm(`Se creará la revisión ${sig} de ${b.numero.replace(/\s*REV\.?\s*\w+$/i, "")}. Podrás cambiar trabajos y fotos, y al emitir reemplazará el PDF de ${etiquetaPeriodo(b.periodo)} en la bitácora. ¿Continuar?`)) return;
  b.revisiones = [{ fecha: fechaDMA(b.emitido?.fecha || b.fecha), prep: b.prep, rev: b.rev, apro: b.apro, revision: r, obs: b.obs.trim() || (b.revisiones.length ? "Revisión" : "Entrega Cliente") }, ...(b.revisiones || [])];
  b.numero = /REV\.?\s*\w+\s*$/i.test(b.numero) ? b.numero.replace(/(REV\.?\s*)\w+\s*$/i, `$1${sig}`) : `${b.numero.trim()} REV.${sig}`;
  b.obs = ""; b.word = null; b.emitido = null; b.fecha = hoy(); state.msg = "";
  try { await guardarBorrador({ silencioso: true }); toast(`Revisión ${sig} creada: edita y vuelve a emitir.`); } catch (e) { toast(e.message); }
  render();
  $("fObs")?.focus();
}
function descargar(blob, nombre) {
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
async function emitir() {
  const c = contrato(), b = state.b;
  if (!b.word) return;
  if (!confirm(`Se convertirá a PDF el Word guardado (${b.word.nombre}) y quedará en ${etiquetaPeriodo(b.periodo)} de la bitácora, visible para el cliente. ¿Emitir?`)) return;
  try {
    ocupado(true, "Convirtiendo a PDF…");
    const pdf = await state.store.convertirPdf(b.word);
    ocupado(true, "Subiendo el PDF…");
    const nombre = nombreInforme(b.numero, "pdf");
    const archivo = await state.store.subirInforme(c.sitio, c.codigo, new File([pdf], nombre, { type: "application/pdf" }), nombre);
    const temas = b.actividades.map((a) => a.titulo.trim()).filter(Boolean);
    const texto = b.actividades.map((a) => `${a.titulo}\n${a.texto}\n${a.fotos.map((f) => f.pie).join("\n")}`).join("\n");
    const previo = state.registros.find((r) => r.contrato === c.codigo && r.periodo === b.periodo) || registroPorInforme(state.registros, c.codigo, b.numero);
    const palabras = parseLista(previo?.palabras || []);
    const sug = sugerirPalabras(texto, { temas, existentes: palabras }).slice(0, 6).map((x) => x.palabra);
    const reg = {
      ...(previo || { sitio: c.sitio, contrato: c.codigo, periodo: b.periodo, enlaces: [] }),
      periodo: b.periodo, informe: b.numero.trim(), archivo, temas,
      palabras: [...palabras, ...sug],
      trabajos: previo?.trabajos?.length ? previo.trabajos : b.actividades.map((a) => ({ area: a.area, descripcion: [a.titulo, lineasTexto(a.texto)[0]].filter(Boolean).join(". ") })),
    };
    const g = await state.store.guardarRegistro(reg);
    state.registros = state.registros.filter((r) => r.id !== g.id).concat(g);
    b.emitido = { revision: revisionDe(b.numero) || "1", fecha: b.fecha, pdf: archivo.nombre, en: new Date().toISOString() };
    await guardarBorrador({ silencioso: true });
    ocupado(false);
    state.msg = `Emitido: ${nombre} quedó en ${etiquetaPeriodo(b.periodo)}${sug.length ? `, con ${plural(sug.length, "palabra clave sugerida", "palabras clave sugeridas")}` : ""}.`;
    toast("Informe emitido.");
  } catch (e) { console.error(e); ocupado(false); toast(`No se pudo emitir: ${e.message}`); }
  render();
}
function precargar() {
  const reg = state.registros.find((r) => r.contrato === state.b.contrato && r.periodo === state.b.periodo);
  const ya = new Set(state.b.actividades.map((a) => a.titulo.trim().toLowerCase()));
  for (const t of reg?.trabajos || []) {
    const [primera, ...resto] = String(t.descripcion || "").split(/(?<=\.)\s+/);
    const titulo = primera.replace(/\.$/, "").slice(0, 140);
    if (ya.has(titulo.toLowerCase())) continue;
    const area = String(t.area || "").trim() || "General";
    agregarArea(area);
    state.b.actividades.push(actividadVacia({ area: state.b.areas.find((x) => x.toLowerCase() === area.toLowerCase()), titulo, texto: resto.join(" ") }));
  }
  ordenar(); state.sucio = true; render();
}

function wire() {
  const v = $("view");
  v.addEventListener("input", (e) => {
    const t = e.target, b = state.b;
    if (t.dataset.b) { b[t.dataset.b] = t.value; state.sucio = true; }
    else if (t.dataset.k) { const a = b.actividades[Number(t.dataset.a)]; a[t.dataset.k] = t.dataset.k === "columnas" ? Number(t.value) : t.value; state.sucio = true; if (t.dataset.k === "columnas") render(); }
    else if (t.dataset.areanom) {
      const k = Number(t.dataset.areanom), viejo = b.areas[k], nuevo = t.value;
      b.areas[k] = nuevo; b.actividades.forEach((a) => { if (a.area === viejo) a.area = nuevo; }); state.sucio = true;
    }
    else if (t.dataset.pie) { const [i, j] = t.dataset.pie.split(":").map(Number); b.actividades[i].fotos[j].pie = t.value; state.sucio = true; }
  });
  v.addEventListener("change", async (e) => {
    const t = e.target;
    if (t.id === "fContrato" || t.id === "fPeriodo") {
      if (state.sucio && !confirm("Hay cambios sin guardar en este borrador. ¿Cambiar de todos modos?")) { render(); return; }
      await cargarBorrador(t.id === "fContrato" ? t.value : state.b.contrato, t.id === "fPeriodo" ? t.value : "");
    } else if (t.id === "plantillaFile") elegirPlantilla(t.files[0]);
    else if (t.dataset.areanom) {
      // Al terminar de escribir: sin nombre vuelve al anterior; con el nombre de otra área, se juntan.
      const k = Number(t.dataset.areanom), b = state.b, nom = t.value.trim();
      const otra = b.areas.findIndex((x, i) => i !== k && x.toLowerCase() === nom.toLowerCase());
      if (!nom) { b.areas[k] = `Área ${k + 1}`; b.actividades.forEach((a) => { if (a.area === t.value) a.area = b.areas[k]; }); }
      else if (otra >= 0) { b.actividades.forEach((a) => { if (a.area === t.value) a.area = b.areas[otra]; }); b.areas.splice(k, 1); }
      else { b.actividades.forEach((a) => { if (a.area === t.value) a.area = nom; }); b.areas[k] = nom; }
      ordenar(); render();
    }
    else if (t.dataset.fotos) agregarFotos(state.b.actividades[Number(t.dataset.fotos)], t.files);
  });
  v.addEventListener("click", (e) => {
    const t = e.target.closest("button");
    if (!t) return;
    const acts = state.b.actividades;
    if (t.id === "btnArea") {
      if (!agregarArea($("nuevaArea").value)) { $("nuevaArea").focus(); return; }
      const k = state.b.areas.length - 1;
      state.b.actividades.push(actividadVacia({ area: state.b.areas[k] })); ordenar(); state.sucio = true; render();
      const ult = state.b.actividades.map((a, i) => [a, i]).filter(([a]) => a.area === state.b.areas[k]).at(-1);
      if (ult) v.querySelector(`[data-act="${ult[1]}"] .inf-tit`)?.focus();
    }
    else if (t.dataset.agregar) {
      const area = state.b.areas[Number(t.dataset.agregar)];
      acts.push(actividadVacia({ area })); ordenar(); state.sucio = true; render();
      const ult = state.b.actividades.map((a, i) => [a, i]).filter(([a]) => a.area === area).at(-1);
      v.querySelector(`[data-act="${ult[1]}"] .inf-tit`)?.focus();
    }
    else if (t.dataset.ains) insertarArea(Number(t.dataset.ains));
    else if (t.dataset.amov) { const [k, d] = t.dataset.amov.split(":").map(Number), ar = state.b.areas; [ar[k], ar[k + d]] = [ar[k + d], ar[k]]; ordenar(); state.sucio = true; render(); }
    else if (t.dataset.aquitar) {
      const k = Number(t.dataset.aquitar), area = state.b.areas[k], n = acts.filter((a) => a.area === area).length;
      if (n && !confirm(`¿Quitar el área ${area} y sus ${plural(n, "trabajo")} (con sus fotos)?`)) return;
      state.b.actividades = acts.filter((a) => a.area !== area); state.b.areas.splice(k, 1); state.sucio = true; render();
    }
    else if (t.id === "btnPrecargar") precargar();
    else if (t.id === "btnGuardar") guardarBorrador().catch((err) => { ocupado(false); toast(err.message); }).finally(render);
    else if (t.id === "btnWord") generarWord();
    else if (t.id === "btnVista") vistaPrevia();
    else if (t.id === "btnRevision") nuevaRevision();
    else if (t.id === "btnEmitir") emitir();
    else if (t.dataset.quitar) { const i = Number(t.dataset.quitar); if (!acts[i].fotos.length && !acts[i].texto || confirm("¿Quitar esta actividad y sus fotos?")) { acts.splice(i, 1); state.sucio = true; render(); } }
    else if (t.dataset.mov) { const [i, d] = t.dataset.mov.split(":").map(Number); if (acts[i + d]?.area === acts[i].area) { [acts[i], acts[i + d]] = [acts[i + d], acts[i]]; state.sucio = true; render(); } }
    else if (t.dataset.fquitar) { const [i, j] = t.dataset.fquitar.split(":").map(Number); acts[i].fotos.splice(j, 1); state.sucio = true; render(); }
    else if (t.dataset.fmov) { const [i, j, d] = t.dataset.fmov.split(":").map(Number); const f = acts[i].fotos; [f[j], f[j + d]] = [f[j + d], f[j]]; state.sucio = true; render(); }
  });
  v.addEventListener("keydown", (e) => { if (e.target.id === "nuevaArea" && e.key === "Enter") { e.preventDefault(); $("btnArea").click(); } });
  v.addEventListener("dragover", (e) => { const z = e.target.closest("[data-drop]"); if (z) { e.preventDefault(); z.classList.add("sobre"); } });
  v.addEventListener("dragleave", (e) => { e.target.closest?.("[data-drop]")?.classList.remove("sobre"); });
  v.addEventListener("drop", (e) => {
    const z = e.target.closest("[data-drop]");
    if (!z) return;
    e.preventDefault(); agregarFotos(state.b.actividades[Number(z.dataset.drop)], e.dataTransfer.files);
  });
  window.addEventListener("beforeunload", (e) => { if (state.sucio) { e.preventDefault(); e.returnValue = ""; } });
}

async function main() {
  wire();
  if (DEMO) $("volver").href = `./${location.search}`;
  let auth;
  try { auth = DEMO ? demoAuth : await getAuth(); }
  catch (e) { $("sub").textContent = "Sin conexión"; banner("No se pudo iniciar la autenticación: " + e.message, true); return; }
  const acc = auth.getAccount();
  if (!acc) { location.href = "/plataforma/"; return; }
  let roles, cuenta;
  if (DEMO) {
    const u = DEMO_USERS.find((x) => P.get("como") && x.correo.startsWith(P.get("como"))) || DEMO_USERS[0];
    cuenta = { email: u.correo, name: u.nombre };
    roles = new MockRoleRegistry(DEMO_USERS);
    const [{ datosDemo }, { plantillaDemo }, { pdfDemo }] = await Promise.all([import("./demo.js"), import("./plantilla-demo.js"), import("/compartido/pdf-comentarios.js")]);
    const JSZip = await cargarJSZip();
    state.store = new MockMantencionesStore({ ...datosDemo(), archivos: { "plantilla-demo": () => plantillaDemo(JSZip, "blob") } }, ["/sites/Mantenciones", "/sites/MantencionesDemo2"]);
    state.store._convertir = async (docx, ref) => new Blob([await pdfDemo(`Informe mensual (demostración) · ${ref.nombre}`)], { type: "application/pdf" });
    banner("Modo demostración: datos simulados, nada se guarda en SharePoint. La conversión a PDF es simulada.");
  } else {
    const g = new GraphLibrary(auth);
    cuenta = { email: acc.username, name: acc.name };
    roles = new RoleRegistry((u, o) => g.api(u, o));
    state.store = new MantencionesStore((u, o) => g.api(u, o), (u) => g._blob(u), cfg);
  }
  $("userName").textContent = cuenta.name || cuenta.email;
  const who = await roles.whoAmI(cuenta).catch(() => null), u = who?.user;
  state.me = { email: cuenta.email, name: u?.name || cuenta.name, role: u?.role, registered: !!(u && (u.registered || u.provisional || u.source === "config")) };
  state.perm = permisosMantenciones(state.me);
  if (!state.perm.editar) { $("sub").textContent = "Consulta"; render(); return; }
  await state.store.estado();
  [state.contratos, state.registros] = await Promise.all([state.store.contratos(), state.store.registros()]);
  // Sólo los contratos del cliente elegido en Mantenciones (si viene en la dirección).
  if (P.get("sitio")) state.contratos = state.contratos.filter((c) => c.sitio === P.get("sitio"));
  $("sub").textContent = `${u.role} · crear informe`;
  if (!state.contratos.length) { render(); return; }
  // Sin contrato en la dirección: el primero que ya tiene plantilla.
  const cod = state.contratos.some((c) => c.codigo === P.get("contrato")) ? P.get("contrato") : (state.contratos.find((c) => c.plantilla) || state.contratos[0]).codigo;
  await cargarBorrador(cod, P.get("periodo") || "");
}
main().catch((e) => { console.error(e); banner("Error: " + e.message, true); });
