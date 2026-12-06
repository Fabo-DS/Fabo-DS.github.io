// Descargar un PDF "con comentarios": dibuja dentro del PDF (aplanado) los comentarios,
// formas, destacador y lápiz que el visor guarda en la lista ComentariosPDF, y agrega al
// final una página con el texto de los comentarios. Lo usan el explorador y el visor.
//
//   preguntarDescarga()            → "original" | "comentarios" | null (cancelado)
//   deLista(itemDeGraph)            → comentario con el mismo formato que usa el visor
//   deVersion(comentarios, version) → los que se ven en esa versión del documento
//   pdfConComentarios(bytes, coms)  → Uint8Array del PDF nuevo
//   nombreConComentarios(nombre)    → "Plano (con comentarios).pdf"

const PDF_LIB = "https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.esm.min.js";
let libP = null;
const lib = () => (libP ||= import(PDF_LIB).catch((e) => { libP = null; throw e; }));

// ---------- Datos ----------

// Trazo: [[x,y],…] o {"c":"#rrggbb","w":grosor,"p":[[x,y],…]} (igual que en el visor).
function parseTrazo(t) {
  let v = null;
  try { v = JSON.parse(t || "null"); } catch {}
  if (v && !Array.isArray(v)) return {
    points: v.p || null, color: /^#[0-9a-f]{6}$/i.test(v.c || "") ? v.c : null,
    width: Number.isFinite(+v.w) && +v.w > 0 && +v.w <= 100 ? +v.w : null,
    fontSize: Number.isFinite(+v.fs) && +v.fs > 0 && +v.fs <= 300 ? +v.fs : null,
  };
  return { points: Array.isArray(v) ? v : null, color: null, width: null, fontSize: null };
}

/** Ítem de la lista ComentariosPDF (Graph, con $expand=fields) → comentario del visor. */
export function deLista(it) {
  const f = it.fields || {};
  return {
    id: it.id, docId: f.DocumentoId, version: f.VersionDocumento || null, parentId: f.ComentarioPadreId || null,
    page: f.Pagina, x: f.PosX, y: f.PosY, w: f.Ancho || 0, h: f.Alto || 0,
    shape: f.Forma || null, ...parseTrazo(f.Trazo),
    text: f.Comentario || "", status: f.Estado || "Abierto",
    author: it.createdBy?.user?.displayName || "", created: it.createdDateTime,
  };
}

/** Comentarios que el visor muestra en esa versión (los antiguos sin versión salen en todas). */
export function deVersion(comentarios, version) {
  const top = comentarios.filter((c) => !c.parentId && (!version || !c.version || c.version === version));
  const ids = new Set(top.map((c) => c.id));
  return [...top, ...comentarios.filter((c) => c.parentId && ids.has(c.parentId))];
}

export function nombreConComentarios(nombre) {
  const dot = nombre.lastIndexOf(".");
  return dot > 0 ? `${nombre.slice(0, dot)} (con comentarios)${nombre.slice(dot)}` : `${nombre} (con comentarios).pdf`;
}

// ---------- Diálogo ----------

const CSS = `
.pdfc-dlg{border:0;border-radius:14px;padding:20px;max-width:min(380px,calc(100vw - 32px));width:100%;box-sizing:border-box;
  background:var(--surface,#fff);color:var(--text,#1d232b);box-shadow:0 18px 50px rgba(0,0,0,.3);font:15px/1.4 system-ui,-apple-system,"Segoe UI",sans-serif}
.pdfc-dlg::backdrop{background:rgba(0,0,0,.45)}
.pdfc-dlg h2{margin:0 0 6px;font-size:17px}
.pdfc-dlg p{margin:0 0 16px;color:var(--muted,#677282);font-size:14px}
.pdfc-dlg .ops{display:grid;gap:8px}
.pdfc-dlg button{font:inherit;cursor:pointer;border-radius:10px;padding:11px 14px;text-align:left;display:flex;gap:10px;align-items:center;
  border:1px solid var(--line,#e2e5ea);background:var(--surface,#fff);color:inherit;min-height:44px}
.pdfc-dlg button:hover{border-color:var(--accent,#0f6cbd)}
.pdfc-dlg button.pri{background:var(--accent,#0f6cbd);border-color:var(--accent,#0f6cbd);color:#fff}
.pdfc-dlg button.cancel{justify-content:center;border:0;background:none;color:var(--muted,#677282);margin-top:2px}
.pdfc-dlg .ic{width:20px;height:20px;flex:none;fill:none;stroke:currentColor;stroke-width:1.75;stroke-linecap:round;stroke-linejoin:round}
@media (max-width:560px){.pdfc-dlg{margin:auto auto 0;border-radius:16px 16px 0 0;max-width:100vw}}
:root[data-theme="dark"] .pdfc-dlg{background:var(--surface,#1c2027);color:var(--text,#e7eaee)}
`;

/** Pregunta si descargar el original o con comentarios. Devuelve "original", "comentarios" o null. */
export function preguntarDescarga(nombre = "") {
  if (!document.getElementById("pdfc-css")) {
    const s = document.createElement("style"); s.id = "pdfc-css"; s.textContent = CSS; document.head.appendChild(s);
  }
  document.getElementById("pdfcDlg")?.remove();
  const dlg = document.createElement("dialog");
  dlg.id = "pdfcDlg"; dlg.className = "pdfc-dlg"; dlg.setAttribute("aria-labelledby", "pdfcTitle");
  dlg.innerHTML = `<h2 id="pdfcTitle">Descargar PDF</h2>
    <p>Este documento tiene comentarios. ¿Cómo lo quieres descargar?</p>
    <div class="ops">
      <button type="button" data-v="original"><svg class="ic" viewBox="0 0 24 24" aria-hidden="true"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/></svg>Original</button>
      <button type="button" data-v="comentarios" class="pri"><svg class="ic" viewBox="0 0 24 24" aria-hidden="true"><path d="M4 5.5A1.5 1.5 0 0 1 5.5 4h13A1.5 1.5 0 0 1 20 5.5v10a1.5 1.5 0 0 1-1.5 1.5H9l-5 4z"/></svg>Con comentarios</button>
      <button type="button" class="cancel" data-v="">Cancelar</button>
    </div>`;
  if (nombre) dlg.querySelector("p").title = nombre;
  document.body.appendChild(dlg);
  return new Promise((resolve) => {
    let v = null;
    dlg.addEventListener("click", (e) => {
      const b = e.target.closest("[data-v]");
      if (b) { v = b.dataset.v || null; dlg.close(); }
      else if (e.target === dlg) dlg.close();
    });
    dlg.addEventListener("close", () => { dlg.remove(); resolve(v); });
    dlg.showModal();
    dlg.querySelector(".pri").focus();
  });
}

// ---------- PDF ----------

// Mismos colores que el visor (sin verdes: el verde indica "resuelto").
const AUTHOR_COLORS = ["#e8590c", "#1c7ed6", "#364fc7", "#ae3ec9", "#c2255c", "#0c8599", "#f08c00", "#5f3dc4"];
const RESUELTO = "#1f9d55";
function authorColor(name) {
  let h = 0; for (const ch of name || "?") h = (h * 31 + ch.charCodeAt(0)) >>> 0;
  return AUTHOR_COLORS[h % AUTHOR_COLORS.length];
}
function shortName(name) {
  const parts = String(name || "").trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return "";
  return parts.length > 1 && /\p{L}/u.test(parts[1][0]) ? `${parts[0]} ${parts[1][0]}.` : String(name).slice(0, 16);
}
const INK = new Set(["highlight", "ink", "text"]);   // marcas sin número (cuadros de texto incluidos)
const shapeOf = (c) => c.shape || (c.w > 0 && c.h > 0 ? "rect" : "pin");

// Las fuentes estándar del PDF sólo tienen WinAnsi (acentos y ñ sí; emojis no).
const WIN = /[^\n\x20-\x7e\xa0-\xff€‘’“”–—•…]/gu;
const txt = (s) => String(s ?? "").normalize("NFC").replace(/[\r\t]/g, " ")
  .replace(/\p{Extended_Pictographic}️?/gu, "").replace(WIN, "?");

// Corta el texto en líneas que caben en `width` (respeta los saltos de línea).
function wrap(s, f, size, width) {
  const out = [];
  for (const para of txt(s).split("\n")) {
    let line = "";
    for (const word of para.split(/ +/)) {
      const tryLine = line ? line + " " + word : word;
      if (f.widthOfTextAtSize(tryLine, size) <= width) { line = tryLine; continue; }
      if (line) out.push(line);
      line = word;
      while (f.widthOfTextAtSize(line, size) > width && line.length > 1) {   // palabra más larga que la línea
        let k = line.length - 1;
        while (k > 1 && f.widthOfTextAtSize(line.slice(0, k), size) > width) k--;
        out.push(line.slice(0, k)); line = line.slice(k);
      }
    }
    out.push(line);
  }
  return out;
}

/**
 * Devuelve un PDF nuevo con los comentarios dibujados encima de cada página y, si hay
 * comentarios con texto, una página final "Comentarios" con la lista numerada.
 */
export async function pdfConComentarios(bytes, comentarios) {
  const { PDFDocument, StandardFonts, rgb, degrees } = await lib();
  const pdf = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
  const hex = (h) => { const n = parseInt(String(h).slice(1), 16); return rgb((n >> 16 & 255) / 255, (n >> 8 & 255) / 255, (n & 255) / 255); };
  const pages = pdf.getPages();

  // Igual que el panel del visor: numerados por página y posición.
  const temas = comentarios.filter((c) => !c.parentId && !INK.has(c.shape))
    .sort((a, b) => (a.page || 0) - (b.page || 0) || (a.y || 0) - (b.y || 0) || String(a.created || "").localeCompare(String(b.created || "")));
  const numero = new Map(temas.map((c, i) => [c.id, i + 1]));
  const respuestas = (c) => comentarios.filter((r) => r.parentId === c.id)
    .sort((a, b) => String(a.created || "").localeCompare(String(b.created || "")));

  // El visor guarda x, y como fracción (0–1) de la página tal como se ve (con su rotación).
  const geo = pages.map((p) => {
    const box = p.getCropBox();
    const rot = ((p.getRotation().angle % 360) + 360) % 360;
    const W = box.width, H = box.height, L = box.x, B = box.y, R = L + W, T = B + H;
    const vw = rot % 180 ? H : W, vh = rot % 180 ? W : H;   // tamaño visto en pantalla
    const at = (u, v) => rot === 90 ? [L + v * W, B + u * H]
      : rot === 180 ? [R - u * W, B + v * H]
      : rot === 270 ? [R - v * W, T - u * H]
      : [L + u * W, T - v * H];
    return { page: p, rot, vw, vh, at };
  });

  // Dibuja una polilínea (fracciones de página) con pdf-lib. drawSvgPath invierte el eje y.
  const path = (g, pts, close) => pts.map(([u, v], i) => {
    const [x, y] = g.at(u, v);
    return `${i ? "L" : "M"}${x.toFixed(2)} ${(-y).toFixed(2)}`;
  }).join(" ") + (close ? " Z" : "");
  const stroke = (g, pts, opts) => {
    if (pts.length === 1) pts = [pts[0], [pts[0][0] + 0.0005, pts[0][1]]];
    g.page.drawSvgPath(path(g, pts, opts.close), { x: 0, y: 0, ...opts.style });
  };
  const ellipse = (c) => {
    const out = [];
    for (let i = 0; i <= 48; i++) {
      const t = (i / 48) * Math.PI * 2;
      out.push([c.x + c.w / 2 + (c.w / 2) * Math.cos(t), c.y + c.h / 2 + (c.h / 2) * Math.sin(t)]);
    }
    return out;
  };

  // 1) Destacador y lápiz, debajo de todo lo demás.
  for (const c of comentarios) {
    if (!INK.has(c.shape) || !c.points?.length) continue;
    const g = geo[(c.page || 1) - 1]; if (!g) continue;
    const hl = c.shape === "highlight";
    const width = ((c.width || (hl ? 18 : 2.6)) / 1000) * g.vw;
    const pts = c.points.length === 1 ? [c.points[0], [c.points[0][0] + 0.0005, c.points[0][1]]] : c.points;
    g.page.drawSvgPath(trazoSuave(pts, ([u, v]) => { const [x, y] = g.at(u, v); return [x, -y]; }, 2), { x: 0, y: 0,
      borderColor: hex(c.color || (hl ? "#ffd43b" : authorColor(c.author))), borderWidth: width,
      borderOpacity: hl ? 0.5 : 1, borderLineCap: 1 /* redondo */,
    });
  }
  // Destacados antiguos (rectángulo relleno).
  for (const c of comentarios) {
    if (c.shape !== "highlight" || c.points?.length || !(c.w > 0)) continue;
    const g = geo[(c.page || 1) - 1]; if (!g) continue;
    const box = [[c.x, c.y], [c.x + c.w, c.y], [c.x + c.w, c.y + c.h], [c.x, c.y + c.h]];
    g.page.drawSvgPath(path(g, box, true), { x: 0, y: 0, color: hex("#ffd43b"), opacity: 0.45 });
  }

  // Cuadros de texto: rectángulo blanco con borde y letra del color elegido. Igual que en el
  // visor: padding 0,35 de la letra, interlineado 1,2 y el alto crece si el texto no cabe.
  for (const c of comentarios) {
    if (c.shape !== "text" || !c.text) continue;
    const g = geo[(c.page || 1) - 1]; if (!g) continue;
    const color = hex(c.color || "#e03131");
    const size = ((c.fontSize || 14) / 1000) * g.vw, pad = size * 0.35, lh = size * 1.2;
    const bw = Math.max(1, (c.w || 0.3) * g.vw);
    const border = Math.max(0.75, g.vw * 0.0015);
    const lines = wrap(c.text, font, size, Math.max(size, bw - 2 * pad - 2 * border));
    const bh = Math.max((c.h || 0) * g.vh, lines.length * lh + 2 * pad + 2 * border);
    const ux = (c.x || 0) * g.vw, uy = (c.y || 0) * g.vh;
    const box = [[ux, uy], [ux + bw, uy], [ux + bw, uy + bh], [ux, uy + bh]].map(([a, b]) => [a / g.vw, b / g.vh]);
    stroke(g, box, { close: true, style: { color: rgb(1, 1, 1), opacity: 0.88, borderColor: color, borderWidth: border, borderOpacity: 1 } });
    lines.forEach((l, i) => {
      if (!l) return;
      // Línea base: arriba del cuadro + borde + padding + i líneas + ascenso de la letra.
      const [tx, ty] = g.at((ux + border + pad) / g.vw, (uy + border + pad + i * lh + size * 0.88) / g.vh);
      g.page.drawText(l, { x: tx, y: ty, size, font, color, rotate: degrees(g.rot) });
    });
  }

  // 2) Formas de los comentarios y su etiqueta (número + autor).
  for (const c of temas) {
    const g = geo[(c.page || 1) - 1]; if (!g) continue;
    const color = hex(c.status === "Resuelto" ? RESUELTO : authorColor(c.author));
    const lw = Math.max(1, g.vw / 400);
    const line = { borderColor: color, borderWidth: lw, borderLineCap: 1 };
    const fill = { ...line, color, opacity: 0.12, borderOpacity: 1 };
    const kind = shapeOf(c);
    if (kind === "rect") stroke(g, [[c.x, c.y], [c.x + c.w, c.y], [c.x + c.w, c.y + c.h], [c.x, c.y + c.h]], { close: true, style: fill });
    else if (kind === "ellipse") stroke(g, ellipse(c), { close: true, style: fill });
    else if (kind === "pen" && c.points?.length > 2) g.page.drawSvgPath(trazoSuave(c.points, ([u, v]) => { const [x, y] = g.at(u, v); return [x, -y]; }, 2), { x: 0, y: 0, ...line });
    else if (kind === "pen" && c.points?.length) stroke(g, c.points, { style: line });
    else if (kind === "line" || kind === "arrow") {
      const a = [c.x, c.y], b = [c.x + c.w, c.y + c.h];
      stroke(g, [a, b], { style: line });
      if (kind === "arrow") {
        // La punta se calcula en unidades de pantalla (no en fracciones) para que no se deforme.
        const ax = a[0] * g.vw, ay = a[1] * g.vh, bx = b[0] * g.vw, by = b[1] * g.vh;
        const ang = Math.atan2(by - ay, bx - ax), len = Math.max(8, g.vw / 55);
        const pt = (d) => [(bx - len * Math.cos(ang + d)) / g.vw, (by - len * Math.sin(ang + d)) / g.vh];
        stroke(g, [pt(0.45), b, pt(-0.45)], { style: line });
      }
    }
    // Etiqueta
    const label = `${numero.get(c.id)}${c.author ? "  " + txt(shortName(c.author)) : ""}`;
    const size = Math.max(6.5, Math.min(10, g.vw / 70));
    const tw = bold.widthOfTextAtSize(label, size), pad = size * 0.45;
    const bw = tw + pad * 2, bh = size * 1.55;
    // Esquina superior izquierda de la etiqueta, en unidades de pantalla, dentro de la página.
    const ux = Math.min(Math.max(0, (c.x || 0) * g.vw - (kind === "pin" ? bw / 2 : 0)), g.vw - bw);
    const uy = Math.min(Math.max(0, (c.y || 0) * g.vh - (kind === "pin" ? bh : bh + 2)), g.vh - bh);
    const corner = (dx, dy) => g.at((ux + dx) / g.vw, (uy + dy) / g.vh);
    const [x0, y0] = corner(0, bh);           // abajo a la izquierda de la etiqueta (como se ve)
    g.page.drawRectangle({ x: x0, y: y0, width: bw, height: bh, color, rotate: degrees(g.rot), opacity: 0.95 });
    const [tx, ty] = corner(pad, bh - size * 0.45);
    g.page.drawText(label, { x: tx, y: ty, size, font: bold, color: rgb(1, 1, 1), rotate: degrees(g.rot) });
  }

  // 3) Página final con el texto de los comentarios.
  if (temas.length) {
    const W = 595.28, H = 841.89, M = 48;    // A4
    let pg = pdf.addPage([W, H]), y = H - M;
    const newPage = () => { pg = pdf.addPage([W, H]); y = H - M; };
    const write = (s, { f = font, size = 10, x = M, color = rgb(0.12, 0.14, 0.17), gap = 3 } = {}) => {
      for (const l of wrap(s, f, size, W - M - x)) {
        if (y - size < M) newPage();
        pg.drawText(l, { x, y: y - size, size, font: f, color });
        y -= size + gap;
      }
    };
    const fecha = (d) => { try { return d ? new Date(d).toLocaleString("es", { dateStyle: "short", timeStyle: "short" }) : ""; } catch { return ""; } };
    write("Comentarios", { f: bold, size: 16, gap: 6 });
    write(`${temas.length} comentario${temas.length === 1 ? "" : "s"} · descargado el ${fecha(new Date())}`, { size: 9, color: rgb(0.4, 0.45, 0.5), gap: 14 });
    for (const c of temas) {
      if (y - 40 < M) newPage();
      const color = hex(c.status === "Resuelto" ? RESUELTO : authorColor(c.author));
      const n = String(numero.get(c.id));
      const r = 8;
      pg.drawCircle({ x: M + r, y: y - r, size: r, color });
      pg.drawText(n, { x: M + r - bold.widthOfTextAtSize(n, 8) / 2, y: y - r - 3, size: 8, font: bold, color: rgb(1, 1, 1) });
      const head = [c.author || "Sin autor", `pág. ${c.page || 1}`, fecha(c.created), c.status === "Resuelto" ? "Resuelto" : ""].filter(Boolean).join(" · ");
      y -= 2;
      write(head, { f: bold, size: 9.5, x: M + 24, color: rgb(0.25, 0.28, 0.33) });
      write(c.text || "", { size: 10.5, x: M + 24 });
      for (const rp of respuestas(c)) {
        y -= 2;
        write(`${rp.author || "Sin autor"} · ${fecha(rp.created)}`, { f: bold, size: 9, x: M + 40, color: rgb(0.4, 0.45, 0.5) });
        write(rp.text || "", { size: 10, x: M + 40 });
      }
      y -= 10;
    }
  }
  return pdf.save();
}

/** PDF de muestra para el modo demo del explorador. */
export async function pdfDemo(titulo) {
  const { PDFDocument, StandardFonts, rgb } = await lib();
  const pdf = await PDFDocument.create();
  const f = await pdf.embedFont(StandardFonts.Helvetica), b = await pdf.embedFont(StandardFonts.HelveticaBold);
  for (let i = 1; i <= 2; i++) {
    const p = pdf.addPage([842, 595]);
    p.drawRectangle({ x: 24, y: 24, width: 794, height: 547, borderColor: rgb(0.2, 0.2, 0.2), borderWidth: 1.5 });
    p.drawText(txt(titulo), { x: 48, y: 530, size: 20, font: b });
    p.drawText(`Hoja ${i} de 2 · documento de demostración`, { x: 48, y: 506, size: 11, font: f, color: rgb(0.4, 0.4, 0.4) });
    for (let k = 0; k < 6; k++) p.drawRectangle({ x: 80 + k * 120, y: 160, width: 90, height: 260, borderColor: rgb(0.5, 0.55, 0.6), borderWidth: 1 });
  }
  return pdf.save();
}

// Trazo libre suave: curvas cuadráticas que pasan por el punto medio entre cada par de
// puntos (los puntos guardados son los "controles"). Sin esquinas aunque haya pocos puntos.
// pt(p) devuelve [x, y] ya convertidos; se usa igual en el visor (SVG) y en la descarga.
export function trazoSuave(points, pt, dec = 1) {
  const P = points.map(pt), f = (v) => v.toFixed(dec);
  if (!P.length) return "";
  if (P.length < 3) return `M${f(P[0][0])} ${f(P[0][1])}` + P.slice(1).map(([x, y]) => ` L${f(x)} ${f(y)}`).join("");
  let d = `M${f(P[0][0])} ${f(P[0][1])}`;
  for (let i = 1; i < P.length - 1; i++) {
    const [x, y] = P[i], [nx, ny] = P[i + 1];
    d += ` Q${f(x)} ${f(y)} ${f((x + nx) / 2)} ${f((y + ny) / 2)}`;
  }
  const [lx, ly] = P[P.length - 1];
  return d + ` L${f(lx)} ${f(ly)}`;
}
