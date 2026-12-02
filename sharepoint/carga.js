// Pantalla de carga con casillas (ISO, guía de codificación del proyecto).
//
// Al subir PDF o Word se abre una tabla con una fila por archivo y una casilla por segmento del código
// (Proyecto, Fase, Servicio, Área (WBS), Disciplina, Tipo de documento, Correlativo) más la Revisión.
// Con las casillas completas el archivo se llama "<código>.<ext>" (ej. TO-FS-PC027971-7000-AP-INF-0001.pdf).
// Los segmentos y sus listas vienen de /config/iso.js (window.ABSOLUTE_ISO.codigo.segmentos).
//
// openUploadWizard(opts) devuelve una promesa con [{ file, name, code, parsed, revision, original, version? }]
// (version = archivo existente cuando el usuario eligió subirlo como versión nueva) o null si se cancela.

import { segments, codePrefix, buildCode, nextNumber, checkValues, parseNameCode, splitExt } from "./iso.js";

const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const up = (s) => String(s ?? "").trim().toUpperCase();
const LS_ON = "absolute-carga-recordar";
const lsKey = (p) => `absolute-carga-ultimos:${p || "*"}`;
const lsGet = (k) => { try { return localStorage.getItem(k); } catch { return null; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch { /* sin almacenamiento */ } };

// Control de un segmento: <select> con grupos para las listas, <input> para texto y números.
export function segmentControl(sg, value = "", { compact = true, listId = "" } = {}) {
  const v = up(value);
  const ph = sg.placeholder || "Seleccionar";
  // Lista abierta: se elige de las sugerencias o se escribe otro código.
  if (sg.opciones && sg.libre) {
    const id = ensureDatalist(sg);
    return `<input data-k="${esc(sg.clave)}" aria-label="${esc(sg.etiqueta)}" value="${esc(v)}" placeholder="${compact ? "Elegir o escribir" : esc(sg.etiqueta)}"
      list="${id}" autocapitalize="characters" spellcheck="false" autocomplete="off"${compact ? ' class="cg-ctl"' : ""}>`;
  }
  if (sg.opciones) {
    const opt = (o) => `<option value="${esc(o.codigo)}"${o.codigo === v ? " selected" : ""}>${esc(o.codigo)} · ${esc(o.nombre)}</option>`;
    const groups = [];
    for (const o of sg.opciones) {
      const g = o.grupo || "";
      if (!groups.length || groups[groups.length - 1].g !== g) groups.push({ g, list: [] });
      groups[groups.length - 1].list.push(o);
    }
    const body = groups.map(({ g, list }) => g ? `<optgroup label="${esc(g)}">${list.map(opt).join("")}</optgroup>` : list.map(opt).join("")).join("");
    return `<select data-k="${esc(sg.clave)}" aria-label="${esc(sg.etiqueta)}"${compact ? ' class="cg-ctl"' : ""}>
      <option value="">${compact ? "Seleccionar" : esc(sg.etiqueta)}</option>${body}</select>`;
  }
  const num = sg.tipo === "numero";
  return `<input data-k="${esc(sg.clave)}" aria-label="${esc(sg.etiqueta)}" value="${esc(v)}" placeholder="${esc(num ? sg.placeholder || "####" : ph)}"
    ${num ? 'inputmode="numeric"' : 'autocapitalize="characters"'} spellcheck="false" autocomplete="off"${listId ? ` list="${listId}"` : ""}${compact ? ' class="cg-ctl"' : ""}>`;
}

// Un <datalist> por segmento de lista abierta, compartido por todas las filas y diálogos.
function ensureDatalist(sg) {
  const id = `cg-dl-${sg.clave}`;
  if (typeof document !== "undefined" && !document.getElementById(id)) {
    const dl = document.createElement("datalist");
    dl.id = id;
    dl.innerHTML = sg.opciones.map((o) => `<option value="${esc(o.codigo)}" label="${esc(o.nombre)}">${esc(o.codigo)} · ${esc(o.nombre)}</option>`).join("");
    document.body.append(dl);
  }
  return id;
}

const fileIcon = (name) => {
  const ext = splitExt(name).ext;
  if (ext === "pdf") return `<span class="cg-ico pdf">PDF</span>`;
  if (ext === "doc" || ext === "docx") return `<span class="cg-ico doc">W</span>`;
  return `<span class="cg-ico">${esc((ext || "?").slice(0, 3).toUpperCase())}</span>`;
};

let uid = 0;

/**
 * opts = {
 *   cfg,                       isoConfig()
 *   files: File[],
 *   folderLabel,               ruta que se muestra ("Tovaku / 01 Ingeniería")
 *   projectCode,               proyecto de la plataforma (para recordar los valores)
 *   defaults: { clave: valor } valores con que parte cada fila (proyecto, disciplina de la carpeta…)
 *   lookup(prefix) -> Promise<[{ id, name, code?, parentPath? }]>  archivos existentes con ese prefijo
 * }
 */
export function openUploadWizard(opts) {
  const { cfg } = opts;
  const segs = segments(cfg).filter((sg) => sg.tipo !== "fijo");
  const numSeg = segs.find((sg) => sg.tipo === "numero");
  const rev = cfg.codigo.revision;
  const sep = cfg.codigo.separador;
  const rows = [];
  const cache = new Map(); // prefijo -> Promise<archivos existentes>
  let remember = lsGet(LS_ON) !== "0";

  const dlg = document.createElement("dialog");
  dlg.className = "carga";
  dlg.setAttribute("aria-label", "Cargar archivos");
  const sugId = `cg-sug-${++uid}`;
  const servSeg = segs.find((sg) => sg.tipo === "texto" && sg.sugerencias);
  dlg.innerHTML = `
    <div class="cg-head">
      <span class="cg-count"></span>
      <button type="button" class="btn primary cg-bulk-btn">${window.absIc("pencil")} Editar todo</button>
      <button type="button" class="link cg-clear">Eliminar todo</button>
      <span class="cg-format muted"></span>
    </div>
    <div class="cg-bulk" hidden>
      <div class="cg-bulk-title"></div>
      <div class="cg-bulk-fields">
        ${segs.filter((sg) => sg !== numSeg).map((sg) => `<label><span>${esc(sg.etiqueta)}</span>${segmentControl(sg, "", { compact: false, listId: sg === servSeg ? sugId : "" })}</label>`).join("")}
        ${rev ? `<label><span>${esc(rev.etiqueta || "Revisión")}</span><select data-k="__rev"><option value="">${esc(rev.etiqueta || "Revisión")}</option>${rev.opciones.map((r) => `<option>${esc(r)}</option>`).join("")}</select></label>` : ""}
      </div>
      <div class="row-actions">
        <button type="button" class="btn primary cg-bulk-apply">Aplicar</button>
        <button type="button" class="btn ghost cg-bulk-close">Cerrar</button>
        <span class="muted small">Solo cambia las casillas que elijas aquí. El correlativo se asigna solo, sin repetir.</span>
      </div>
    </div>
    <div class="cg-scroll">
      <table class="cg-table">
        <thead><tr>
          <th class="cg-sel"><input type="checkbox" class="cg-all" aria-label="Seleccionar todos"></th>
          <th class="cg-name">Nombre de archivo</th>
          ${segs.map((sg, i) => `<th>${i ? '<span class="cg-sep-h"></span>' : ""}${esc(sg.etiqueta)}${sg.obligatorio !== false ? ' <b class="req">*</b>' : ""}</th>`).join("")}
          ${rev ? `<th>${esc(rev.etiqueta || "Revisión")}${rev.obligatorio ? ' <b class="req">*</b>' : ""}</th>` : ""}
          <th class="cg-x"></th>
        </tr></thead>
        <tbody></tbody>
      </table>
      <div class="cg-empty" hidden>No hay archivos. Usa <b>Añadir archivos</b>.</div>
    </div>
    <div class="cg-foot">
      <label class="link cg-add">Añadir archivos<input type="file" multiple hidden></label>
      <label class="cg-switch"><input type="checkbox" class="cg-remember"><span></span>Usar los valores de la última carga</label>
      <span class="cg-hint"></span>
      <button type="button" class="btn ghost cg-cancel">Cancelar</button>
      <button type="button" class="btn primary cg-go">Cargar</button>
    </div>
    ${servSeg ? `<datalist id="${sugId}"></datalist>` : ""}`;
  document.body.append(dlg);
  const q = (s) => dlg.querySelector(s);
  const tbody = q("tbody");
  q(".cg-remember").checked = remember;
  q(".cg-format").textContent = `Formato: ${segments(cfg).map((sg) => sg.tipo === "fijo" ? sg.valor : sg.tipo === "numero" ? "0".repeat(sg.digitos || 4) : sg.formato ? up(sg.formato) : sg.placeholder && sg.tipo === "texto" ? sg.placeholder : up(sg.etiqueta).split(" ")[0]).join(sep)}`;

  const lastValues = () => { try { return JSON.parse(lsGet(lsKey(opts.projectCode)) || "{}"); } catch { return {}; } };
  if (servSeg) {
    const prev = lastValues()[servSeg.clave];
    q(`#${sugId}`).innerHTML = [...new Set([prev, ...servSeg.sugerencias].filter(Boolean))].map((s) => `<option value="${esc(s)}">`).join("");
  }

  const initialValues = (file) => {
    const parsed = parseNameCode(cfg, file.name);
    if (parsed && !Object.keys(checkValues(cfg, parsed.values)).length) return { values: { ...parsed.values }, auto: false };
    const v = {};
    if (remember) Object.assign(v, lastValues());
    for (const [k, val] of Object.entries(opts.defaults || {})) if (val) v[k] = val;
    if (numSeg) delete v[numSeg.clave];
    return { values: v, auto: true };
  };

  const addFiles = (files) => {
    for (const file of files) {
      const { values, auto } = initialValues(file);
      rows.push({ id: ++uid, file, values, auto, revision: remember ? lastValues().__rev || "" : "", sel: false, dup: null, asVersion: false, touched: new Set() });
    }
    renderRows();
    renumber();
  };

  const rowCode = (r) => {
    const n = numSeg ? r.values[numSeg.clave] : "";
    return numSeg ? (n ? buildCode(cfg, r.values, parseInt(n, 10)) : null) : codePrefix(cfg, r.values);
  };
  const rowErrors = (r) => {
    const e = checkValues(cfg, r.values);
    if (rev?.obligatorio && !r.revision) e.__rev = "Obligatorio";
    return e;
  };
  const newName = (r) => {
    const code = Object.keys(rowErrors(r)).length ? null : rowCode(r);
    const ext = splitExt(r.file.name).ext;
    return code ? `${code}${ext ? "." + ext : ""}` : `------${ext ? "." + ext : ""}`;
  };

  // Otros archivos de esta carga con el mismo código.
  const batchDup = (r, code) => code && rows.find((o) => o !== r && !Object.keys(rowErrors(o)).length && rowCode(o) === code);

  const known = (prefix) => {
    if (!cache.has(prefix)) cache.set(prefix, Promise.resolve(opts.lookup ? opts.lookup(prefix) : []).catch(() => []));
    return cache.get(prefix);
  };

  async function suggestNumber(r) {
    if (!numSeg || !r.auto) return validateRow(r);
    const prefix = codePrefix(cfg, r.values);
    if (prefix == null) { delete r.values[numSeg.clave]; return paintRow(r, true); }
    const files = await known(prefix);
    if (!rows.includes(r) || !r.auto || codePrefix(cfg, r.values) !== prefix) return;
    // Reserva números sin chocar con las otras filas: las de arriba y las que tienen correlativo escrito a mano.
    const taken = rows.filter((o) => o !== r && (!o.auto || rows.indexOf(o) < rows.indexOf(r)) && codePrefix(cfg, o.values) === prefix).map(rowCode).filter(Boolean);
    const n = nextNumber(cfg, files, r.values, taken);
    r.values[numSeg.clave] = String(n).padStart(numSeg.digitos || 4, "0");
    paintRow(r, true);
    await validateRow(r);
  }

  // Recalcula los correlativos automáticos de arriba abajo (así quedan seguidos y sin repetir).
  let gen = 0;
  async function renumber() {
    const my = ++gen;
    for (const r of [...rows]) {
      if (my !== gen) return;
      await suggestNumber(r);
    }
  }

  async function validateRow(r) {
    r.dup = null;
    const code = Object.keys(rowErrors(r)).length ? null : rowCode(r);
    if (code) {
      const files = await known(codePrefix(cfg, r.values));
      if (!rows.includes(r) || rowCode(r) !== code) return;
      const hit = files.find((f) => !f.isFolder && (up(f.code) === code || parseNameCode(cfg, f.name)?.code === code));
      if (hit) r.dup = { kind: "existe", ref: hit };
      else if (batchDup(r, code)) r.dup = { kind: "carga" };
    }
    if (!r.dup) r.asVersion = false;
    paintRow(r);
  }

  const rowHtml = (r) => `
    <tr data-id="${r.id}">
      <td class="cg-sel"><input type="checkbox" class="cg-pick" ${r.sel ? "checked" : ""} aria-label="Seleccionar"></td>
      <td class="cg-name" data-label="Archivo">
        <div class="cg-file"><span class="cg-state"></span>${fileIcon(r.file.name)}
          <div class="cg-names"><div class="cg-new"></div><div class="cg-orig" title="${esc(r.file.name)}">${esc(r.file.name)}</div><div class="cg-msg"></div></div>
        </div>
      </td>
      ${segs.map((sg, i) => `<td data-label="${esc(sg.etiqueta)}${sg.obligatorio !== false ? " *" : ""}">${i ? '<span class="cg-sep">-</span>' : ""}${segmentControl(sg, r.values[sg.clave] || "", { listId: sg === servSeg ? sugId : "" })}</td>`).join("")}
      ${rev ? `<td data-label="${esc(rev.etiqueta || "Revisión")}"><select class="cg-ctl" data-k="__rev" aria-label="${esc(rev.etiqueta || "Revisión")}"><option value="">Seleccionar</option>${rev.opciones.map((x) => `<option${x === r.revision ? " selected" : ""}>${esc(x)}</option>`).join("")}</select></td>` : ""}
      <td class="cg-x"><button type="button" class="icon-btn cg-del" title="Quitar de la carga" aria-label="Quitar">${window.absIc("x")}</button></td>
    </tr>`;

  function paintRow(r, setNumber = false) {
    const tr = tbody.querySelector(`tr[data-id="${r.id}"]`);
    if (!tr) return;
    const errs = rowErrors(r);
    tr.querySelectorAll("[data-k]").forEach((el) => {
      const k = el.dataset.k;
      if (setNumber && numSeg && k === numSeg.clave) el.value = r.values[k] || "";
      el.classList.toggle("bad", !!errs[k]);
      el.title = errs[k] || "";
    });
    const ok = !Object.keys(errs).length && (!r.dup || r.asVersion);
    tr.classList.toggle("ok", ok);
    tr.querySelector(".cg-state").innerHTML = ok ? `<span class="cg-ok" title="Listo">${window.absIc("check")}</span>` : `<span class="cg-bad" title="Faltan datos">!</span>`;
    const nn = tr.querySelector(".cg-new");
    nn.textContent = r.asVersion ? r.dup.ref.name : newName(r);
    nn.classList.toggle("muted", nn.textContent.startsWith("------"));
    const msg = tr.querySelector(".cg-msg");
    if (r.dup?.kind === "existe") {
      msg.innerHTML = r.asVersion
        ? `Se subirá como <b>versión nueva</b> de "${esc(r.dup.ref.name)}". <button type="button" class="link cg-unver">Deshacer</button>`
        : `Ya existe "${esc(r.dup.ref.name)}"${r.dup.ref.parentPath ? ` en ${esc(r.dup.ref.parentPath)}` : ""}. <button type="button" class="link cg-next">Usar siguiente correlativo</button> · <button type="button" class="link cg-ver">Subir como versión nueva</button>`;
    } else if (r.dup?.kind === "carga") {
      msg.innerHTML = `Otro archivo de esta carga tiene el mismo código. <button type="button" class="link cg-next">Usar siguiente correlativo</button>`;
    } else msg.textContent = "";
    msg.classList.toggle("err", !!r.dup && !r.asVersion);
    updateFooter();
  }

  function renderRows() {
    tbody.innerHTML = rows.map(rowHtml).join("");
    rows.forEach((r) => paintRow(r));
    updateFooter();
  }

  function updateFooter() {
    const n = rows.length;
    q(".cg-count").innerHTML = `<b>${n} archivo${n === 1 ? "" : "s"}</b> en espera para cargarse en <b>${esc(opts.folderLabel || "la carpeta actual")}</b>`;
    q(".cg-empty").hidden = n > 0;
    q(".cg-table").hidden = n === 0;
    const pending = rows.filter((r) => Object.keys(rowErrors(r)).length || (r.dup && !r.asVersion)).length;
    q(".cg-hint").textContent = !n ? "" : pending ? `${pending} archivo${pending === 1 ? "" : "s"} con casillas por completar` : "Todo listo";
    q(".cg-hint").classList.toggle("err", pending > 0);
    q(".cg-go").disabled = !n;
    const sel = rows.filter((r) => r.sel).length;
    q(".cg-all").checked = n > 0 && sel === n;
    q(".cg-all").indeterminate = sel > 0 && sel < n;
    q(".cg-bulk-title").textContent = sel ? `Editar los ${sel} archivo${sel === 1 ? "" : "s"} seleccionado${sel === 1 ? "" : "s"}` : `Editar todos los archivos (${n})`;
  }

  const rowOf = (el) => rows.find((r) => r.id === Number(el.closest("tr")?.dataset.id));

  const onValue = (el) => {
    const r = rowOf(el);
    if (!r) return;
    const k = el.dataset.k;
    if (k === "__rev") { r.revision = el.value; return paintRow(r); }
    const v = el.tagName === "INPUT" ? up(el.value) : el.value;
    if (el.tagName === "INPUT" && el.value !== v && k !== numSeg?.clave) el.value = v;
    r.values[k] = v;
    r.touched.add(k);
    if (numSeg && k === numSeg.clave) { r.auto = !v; return renumber(); }
    r.auto = r.auto || !r.values[numSeg?.clave];
    renumber();
  };
  let t;
  tbody.addEventListener("input", (e) => { if (e.target.matches("input[data-k]")) { clearTimeout(t); const el = e.target; t = setTimeout(() => onValue(el), 300); } });
  tbody.addEventListener("change", (e) => {
    if (e.target.matches("select[data-k]")) onValue(e.target);
    else if (e.target.matches("input[data-k]")) { clearTimeout(t); onValue(e.target); }
    else if (e.target.matches(".cg-pick")) { rowOf(e.target).sel = e.target.checked; updateFooter(); }
  });
  tbody.addEventListener("focusout", (e) => {
    const el = e.target;
    if (numSeg && el.matches(`input[data-k="${numSeg.clave}"]`) && /^\d+$/.test(el.value)) {
      const r = rowOf(el);
      el.value = r.values[numSeg.clave] = el.value.padStart(numSeg.digitos || 4, "0");
      validateRow(r);
    }
  });
  tbody.addEventListener("click", (e) => {
    const r = rowOf(e.target);
    if (!r) return;
    if (e.target.closest(".cg-del")) { rows.splice(rows.indexOf(r), 1); renderRows(); renumber(); }
    else if (e.target.closest(".cg-next")) { r.auto = true; cache.delete(codePrefix(cfg, r.values)); suggestNumber(r); }
    else if (e.target.closest(".cg-ver")) { r.asVersion = true; paintRow(r); }
    else if (e.target.closest(".cg-unver")) { r.asVersion = false; paintRow(r); }
  });
  q(".cg-all").addEventListener("change", (e) => { rows.forEach((r) => { r.sel = e.target.checked; }); tbody.querySelectorAll(".cg-pick").forEach((c) => { c.checked = e.target.checked; }); updateFooter(); });
  q(".cg-clear").addEventListener("click", () => { rows.length = 0; renderRows(); });
  q(".cg-bulk-btn").addEventListener("click", () => { const b = q(".cg-bulk"); b.hidden = !b.hidden; if (!b.hidden) { updateFooter(); b.querySelector("[data-k]")?.focus(); } });
  q(".cg-bulk-close").addEventListener("click", () => { q(".cg-bulk").hidden = true; });
  q(".cg-bulk").addEventListener("change", (e) => { if (e.target.matches("input[data-k]")) e.target.value = up(e.target.value); });
  q(".cg-bulk-apply").addEventListener("click", () => {
    const set = {};
    q(".cg-bulk").querySelectorAll("[data-k]").forEach((el) => { if (el.value.trim()) set[el.dataset.k] = el.tagName === "INPUT" ? up(el.value) : el.value; });
    const target = rows.some((r) => r.sel) ? rows.filter((r) => r.sel) : rows;
    for (const r of target) {
      for (const [k, v] of Object.entries(set)) {
        if (k === "__rev") r.revision = v;
        else { if (r.values[k] !== v) r.auto = true; r.values[k] = v; r.touched.add(k); }
      }
    }
    renderRows();
    renumber();
    q(".cg-bulk").hidden = true;
  });
  q(".cg-add input").addEventListener("change", (e) => { addFiles([...e.target.files]); e.target.value = ""; });
  q(".cg-remember").addEventListener("change", (e) => {
    remember = e.target.checked;
    lsSet(LS_ON, remember ? "1" : "0");
    if (!remember) return;
    const last = lastValues();
    for (const r of rows) {
      for (const sg of segs) if (sg !== numSeg && !r.values[sg.clave] && last[sg.clave]) { r.values[sg.clave] = last[sg.clave]; r.auto = true; }
      if (!r.revision && last.__rev) r.revision = last.__rev;
    }
    renderRows();
    renumber();
  });

  return new Promise((resolve) => {
    const finish = (v) => { dlg.close(); dlg.remove(); resolve(v); };
    q(".cg-cancel").addEventListener("click", () => finish(null));
    dlg.addEventListener("cancel", (e) => { e.preventDefault(); if (!rows.length || confirm("¿Cancelar la carga? Se pierden las casillas completadas.")) finish(null); });
    q(".cg-go").addEventListener("click", () => {
      rows.forEach((r) => segs.forEach((sg) => r.touched.add(sg.clave)));
      rows.forEach((r) => paintRow(r));
      const bad = rows.filter((r) => Object.keys(rowErrors(r)).length || (r.dup && !r.asVersion));
      if (bad.length) {
        q(".cg-hint").textContent = `Completa las casillas en rojo (${bad.length} archivo${bad.length === 1 ? "" : "s"}).`;
        tbody.querySelector(`tr[data-id="${bad[0].id}"] .bad, tr[data-id="${bad[0].id}"] .cg-msg button`)?.focus();
        return;
      }
      const first = rows.find((r) => !r.asVersion) || rows[0];
      if (first) {
        const keep = {};
        for (const sg of segs) if (sg !== numSeg && first.values[sg.clave]) keep[sg.clave] = first.values[sg.clave];
        if (first.revision) keep.__rev = first.revision;
        lsSet(lsKey(opts.projectCode), JSON.stringify(keep));
      }
      finish(rows.map((r) => {
        const name = newName(r);
        return { file: r.file, name, code: rowCode(r), parsed: parseNameCode(cfg, name), revision: r.revision,
          original: splitExt(r.file.name).base, version: r.asVersion ? r.dup.ref : null };
      }));
    });
    addFiles(opts.files || []);
    dlg.showModal();
  });
}
