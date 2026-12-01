import { CONFIG } from "./config.js";
import { getAuth } from "./auth.js";
import { GraphStore, MockStore, DEMO_PEOPLE, DEMO_PROJECTS } from "./store.js";
import {
  STATUS, ACTIONS, availableActions, transition, reviewProgress, parseEmails,
  buildCode, nextNumber, validateCode,
} from "./workflow.js";
import { RoleRegistry, ROLES, ROLE_INFO, visibleProjects, permissions } from "/sharepoint/roles.js";

const $ = (id) => document.getElementById(id);
const DEMO = new URLSearchParams(location.search).has("demo");
const SHARED = window.ABSOLUTE_AUTH_CONFIG || {};
const HAS_CLIENT = !!(SHARED.clientId || CONFIG.clientId);
const C = CONFIG.coding;

const state = {
  auth: null, store: null, info: null, user: null,
  docs: [], tab: "", sort: { key: "code", desc: false },
  open: null, openHistory: [], openVersions: [], pending: null, // pending = acción con formulario abierto
};

// ---------- utilidades ----------
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const dateFmt = new Intl.DateTimeFormat("es", { dateStyle: "medium", timeStyle: "short" });
const dayFmt = new Intl.DateTimeFormat("es", { dateStyle: "medium" });
const fmtDate = (s) => (s ? dateFmt.format(new Date(s)) : "—");
const fmtDay = (s) => (s ? dayFmt.format(new Date(s)) : "—");
const nameOf = (list, code) => list.find((x) => x.code === code)?.name || code || "—";
const badgeClass = (s) => ({ [STATUS.APPROVED]: "ok", [STATUS.REVIEW]: "rev", [STATUS.OBSOLETE]: "obs" }[s] || "draft");
const personName = (email) => DEMO_PEOPLE.find((p) => p.email === String(email).toLowerCase())?.name || email;
const peopleText = (v) => parseEmails(v).map(personName).join(", ") || "—";
const me = () => String(state.user?.email || "").toLowerCase();

function banner(msg, isError = false) {
  const b = $("banner");
  b.hidden = !msg; b.textContent = msg || ""; b.classList.toggle("error", isError);
}

// Fase visible de un documento en la lista (sin pedir el historial de cada uno).
function phaseLabel(d) {
  if (d.status !== STATUS.REVIEW) return "";
  return d._phase === "aprobador" ? "con el aprobador" : d._phase === "revisores" ? "con revisores" : "";
}

// ¿Este documento espera algo de mí? (aproximación sin historial: revisor o aprobador asignado)
function waitsForMe(d) {
  if (d.status !== STATUS.REVIEW) return false;
  if (d._phase === "aprobador") return String(d.approver).toLowerCase() === me();
  if (d._phase === "revisores") return (d._pending || []).includes(me());
  return parseEmails(d.reviewers).includes(me()) || String(d.approver).toLowerCase() === me();
}

// ---------- lista ----------
const TABS = [
  { key: "", label: "Todos" },
  { key: "mine", label: "Pendientes para mí" },
  ...CONFIG.statuses.map((s) => ({ key: s, label: s })),
];

function renderTabs() {
  const count = (k) => k === "" ? state.docs.length : k === "mine" ? state.docs.filter(waitsForMe).length
    : state.docs.filter((d) => d.status === k).length;
  $("tabs").innerHTML = TABS.map((t) => `<button data-tab="${esc(t.key)}" class="${state.tab === t.key ? "active" : ""}${t.key === "mine" ? " mine" : ""}">
    ${esc(t.label)} <span class="count">${count(t.key)}</span></button>`).join("");
}

function fillSelect(sel, list, allLabel) {
  const cur = sel.value;
  sel.innerHTML = `<option value="">${esc(allLabel)}</option>` +
    list.map((x) => `<option value="${esc(x.code)}"${x.code === cur ? " selected" : ""}>${esc(x.code)} · ${esc(x.name)}</option>`).join("");
}

function visibleDocs() {
  const q = $("search").value.trim().toLowerCase();
  const fp = $("fProject").value, fd = $("fDiscipline").value, ft = $("fType").value;
  const { key, desc } = state.sort;
  return state.docs
    .filter((d) => !state.tab || (state.tab === "mine" ? waitsForMe(d) : d.status === state.tab))
    .filter((d) => !fp || d.project === fp)
    .filter((d) => !fd || d.discipline === fd)
    .filter((d) => !ft || d.docType === ft)
    .filter((d) => !q || [d.code, d.title, d.name, peopleText(d.reviewers), personName(d.approver), d.author]
      .some((v) => String(v || "").toLowerCase().includes(q)))
    .sort((a, b) => {
      const x = a[key] ?? "", y = b[key] ?? "";
      const r = String(x).localeCompare(String(y), "es", { numeric: true });
      return desc ? -r : r;
    });
}

function renderRows() {
  const docs = visibleDocs();
  $("empty").hidden = docs.length > 0;
  document.querySelectorAll(".docs th[data-sort]").forEach((th) => {
    th.classList.toggle("sorted", th.dataset.sort === state.sort.key);
    th.classList.toggle("desc", th.dataset.sort === state.sort.key && state.sort.desc);
  });
  $("rows").innerHTML = docs.map((d) => `
    <tr data-id="${esc(d.id)}" tabindex="0" class="${state.open?.id === d.id ? "selected" : ""}">
      <td class="c-code"><span class="mono">${esc(d.code || "(sin código)")}</span>${waitsForMe(d) ? ' <span class="dot" title="Espera tu acción">●</span>' : ""}</td>
      <td class="c-title">${esc(d.title)}<div class="muted small c-sub">${esc(nameOf(C.disciplines, d.discipline))} · ${esc(nameOf(C.types, d.docType))}</div></td>
      <td class="c-rev">${esc(d.revision) || "—"}</td>
      <td class="c-ver muted">${esc(d.version) || "—"}</td>
      <td class="c-status"><span class="badge ${badgeClass(d.status)}">${esc(d.status || "Sin estado")}</span>
        ${phaseLabel(d) ? `<div class="muted small">${esc(phaseLabel(d))}</div>` : ""}</td>
      <td class="c-proj">${esc(d.project)}</td>
      <td class="c-mod muted">${fmtDate(d.modified)}</td>
    </tr>`).join("");
}

function render() { renderTabs(); renderRows(); }

async function load() {
  $("loading").hidden = false;
  try {
    state.docs = await state.store.listDocuments();
    // Fase de revisión de cada documento en revisión (pocos a la vez; en SharePoint son llamadas extra).
    await Promise.all(state.docs.filter((d) => d.status === STATUS.REVIEW).map(async (d) => {
      try { const p = reviewProgress(d, await state.store.getHistory(d)); d._phase = p.phase; d._pending = p.pending; } catch { /* sin historial */ }
    }));
    banner(DEMO ? "Modo demostración: datos simulados, nada se guarda en SharePoint. Cambia \"Actuar como\" para ver cada rol." :
      state.info.historyAvailable ? "" : `No se encontró la lista "${CONFIG.historyListName}": se verá el historial de versiones, pero no los comentarios de aprobación.`);
  } catch (e) {
    state.docs = [];
    banner("No se pudo leer la biblioteca: " + e.message, true);
  } finally {
    $("loading").hidden = true;
  }
  render();
}

// ---------- ficha ----------
const STEPS = [
  { key: "draft", label: "Borrador" },
  { key: "revisores", label: "Revisores" },
  { key: "aprobador", label: "Aprobador" },
  { key: "approved", label: "Aprobado" },
];

function stepper(d, prog) {
  const cur = d.status === STATUS.DRAFT ? 0 : d.status === STATUS.REVIEW ? (prog.phase === "aprobador" ? 2 : 1) : 4;
  if (d.status === STATUS.OBSOLETE) return `<div class="stepper obsolete"><span class="badge obs">Obsoleto</span> Ya no es la revisión vigente.</div>`;
  return `<ol class="stepper">${STEPS.map((s, i) => {
    const cls = i < cur ? "done" : i === cur ? "current" : "";
    let sub = "";
    if (s.key === "revisores") sub = prog.reviewers.length ? `${prog.accepted.length}/${prog.reviewers.length}` : "";
    return `<li class="${cls}"><span class="bullet">${i < cur ? window.absIc("check") : i + 1}</span><span>${s.label}${sub ? ` <small>${sub}</small>` : ""}</span></li>`;
  }).join("")}</ol>`;
}

function reviewersList(d, prog) {
  const rows = prog.reviewers.map((r) => {
    const ok = prog.accepted.includes(r);
    const st = d.status !== STATUS.REVIEW ? "" : ok ? '<span class="badge ok">Aceptó</span>' : '<span class="badge rev">Pendiente</span>';
    return `<li>${esc(personName(r))} ${st}</li>`;
  });
  return rows.length ? `<ul class="people">${rows.join("")}</ul>` : '<span class="muted">Sin revisores</span>';
}

const ACTION_UI = {
  submit:         { label: "Enviar a revisión", cls: "primary", field: "reason", ph: "Motivo de la revisión (p. ej. Emisión inicial, cambio de cotas…)", required: false },
  review_ok:      { label: "Aceptar revisión", cls: "primary", field: "comment", ph: "Comentario (opcional)", required: false },
  review_reject:  { label: "Rechazar", cls: "danger", field: "comment", ph: "Motivo del rechazo (obligatorio)", required: true },
  approve:        { label: "Aprobar y publicar", cls: "primary", field: "comment", ph: "Comentario (opcional)", required: false },
  approve_reject: { label: "Rechazar", cls: "danger", field: "comment", ph: "Motivo del rechazo (obligatorio)", required: true },
  new_revision:   { label: "Iniciar nueva revisión", cls: "", field: "reason", ph: "Qué cambia en esta revisión", required: false },
  obsolete:       { label: "Marcar obsoleto", cls: "ghost danger-text", field: "comment", ph: "Motivo (p. ej. reemplazado por …)", required: false },
};

function actionsHtml(d, history) {
  // Revisar y aprobar dependen de estar asignado; el resto exige poder escribir en el proyecto.
  const acts = availableActions(d, history, me(), { approvalMode: CONFIG.approvalMode })
    .filter((a) => /^(review|approve)/.test(a) || canWrite(d));
  let note = "";
  if (d.status === STATUS.REVIEW) {
    const p = reviewProgress(d, history);
    if (CONFIG.approvalMode === "powerAutomate") note = "La aprobación llega a revisores y aprobador por Teams, correo o la app Aprobaciones.";
    else if (!acts.length) note = p.phase === "aprobador"
      ? `Esperando al aprobador: ${esc(personName(d.approver))}.`
      : `Esperando a: ${esc(p.pending.map(personName).join(", "))}.`;
  }
  if (state.pending && acts.includes(state.pending)) {
    const ui = ACTION_UI[state.pending];
    return `<form class="act-form" id="actForm">
      <label>${esc(ui.label)}<textarea name="text" rows="3" placeholder="${esc(ui.ph)}" ${ui.required ? "required" : ""}></textarea></label>
      ${state.pending === "approve" ? `<p class="muted small">Se publicará la versión principal y la revisión pasará a <b>${esc(nextRevPreview(d))}</b>.</p>` : ""}
      <div class="row"><span class="err" id="actErr"></span>
        <button type="button" class="btn ghost" data-cancel>Cancelar</button>
        <button type="submit" class="btn ${ui.cls}">Confirmar</button></div>
    </form>`;
  }
  return (acts.length ? `<div class="act-buttons">${acts.map((a) =>
    `<button class="btn ${ACTION_UI[a].cls}" data-act="${a}">${esc(ACTION_UI[a].label)}</button>`).join("")}</div>` : "")
    + (note ? `<p class="muted small">${note}</p>` : "");
}

function nextRevPreview(d) {
  try { return transition(d, state.openHistory, "approve", { user: state.user, revisionScheme: CONFIG.revisionScheme }).fields.revision; }
  catch { return "—"; }
}

function timeline(history, versions) {
  const items = [
    ...history.map((h) => ({ at: h.at, kind: h.action, html: `<b>${esc(ACTIONS[h.action]?.label || h.action)}</b>
      ${h.action === "approve" && h.revision ? ` · Rev. ${esc(h.revision)}` : ""}
      <div class="muted small">${esc(h.by?.name || h.by?.email || "")} · ${fmtDate(h.at)}</div>
      ${h.comment ? `<blockquote>${esc(h.comment)}</blockquote>` : ""}` })),
  ];
  if (!items.length && !versions.length) return '<p class="muted">Sin historial.</p>';
  items.sort((a, b) => new Date(b.at) - new Date(a.at));
  const tl = items.length ? `<ol class="timeline">${items.map((i) => `<li class="t-${esc(i.kind)}">${i.html}</li>`).join("")}</ol>` : "";
  const vs = versions.length ? `<details class="versions"${items.length ? "" : " open"}><summary>Versiones de SharePoint (${versions.length})</summary>
    <table><tbody>${versions.map((v) => `<tr><td class="mono">${esc(v.label)}</td><td>${esc(v.by)}</td><td class="muted">${fmtDate(v.modified)}</td></tr>`).join("")}</tbody></table></details>` : "";
  return tl + vs;
}

function editPeopleHtml(d) {
  if (!canWrite(d)) return "";
  if (d.status !== STATUS.DRAFT) return "";
  return `<details class="edit-people"><summary>Cambiar revisores o aprobador</summary>
    <form id="peopleForm">
      ${peoplePicker("rv", d.reviewers, true)}
      <label>Aprobador ${peoplePicker("ap", d.approver, false)}</label>
      <div class="row"><span class="err" id="peopleErr"></span><button class="btn" type="submit">Guardar</button></div>
    </form></details>`;
}

function renderDrawer() {
  const d = state.open;
  if (!d || state.loadingDoc) return; // sin historial aún no se sabe qué acciones tocan
  const prog = reviewProgress(d, state.openHistory);
  $("dCode").textContent = d.code || "(sin código)";
  $("dTitle").textContent = d.title;
  const isPdf = /\.pdf$/i.test(d.name || "");
  const viewer = isPdf && CONFIG.pdfViewerUrl && !DEMO
    ? `<a class="btn ghost" href="${esc(CONFIG.pdfViewerUrl)}?drive=${encodeURIComponent(d.driveId || state.info.driveId)}&item=${encodeURIComponent(d.id)}">${window.absIc("eye")} Ver PDF</a>` : "";
  const sp = d.webUrl && d.webUrl !== "#" ? `<a class="btn ghost" href="${esc(d.webUrl)}" target="_blank" rel="noopener">${window.absIc("external")} SharePoint</a>` : "";
  const lastReject = [...state.openHistory].sort((a, b) => new Date(b.at) - new Date(a.at))
    .find((h) => /reject/.test(h.action));
  const showReject = d.status === STATUS.DRAFT && lastReject &&
    !state.openHistory.some((h) => h.action === "submit" && new Date(h.at) > new Date(lastReject.at));

  $("dBody").innerHTML = `
    <div class="status-line"><span class="badge ${badgeClass(d.status)}">${esc(d.status)}</span>
      <span class="muted">Rev. <b>${esc(d.revision) || "—"}</b> · versión ${esc(d.version) || "—"}</span></div>
    ${stepper(d, prog)}
    ${showReject ? `<div class="callout rej"><b>Rechazado por ${esc(lastReject.by?.name || "")}</b><div>${esc(lastReject.comment)}</div></div>` : ""}
    <div class="actions-area" id="actionsArea">${actionsHtml(d, state.openHistory)}</div>
    <dl class="meta">
      <dt>Proyecto</dt><dd>${esc(d.project)} · ${esc(nameOf(C.projects, d.project))}</dd>
      <dt>Disciplina</dt><dd>${esc(nameOf(C.disciplines, d.discipline))}</dd>
      <dt>Tipo</dt><dd>${esc(nameOf(C.types, d.docType))}</dd>
      <dt>Revisores</dt><dd>${reviewersList(d, prog)}</dd>
      <dt>Aprobador</dt><dd>${esc(personName(d.approver) || "—")}</dd>
      <dt>Aprobado el</dt><dd>${fmtDay(d.approvedOn)}</dd>
      ${d.reason ? `<dt>Motivo</dt><dd>${esc(d.reason)}</dd>` : ""}
      <dt>Archivo</dt><dd class="file">${esc(d.folder ? d.folder + "/" : "")}${esc(d.name)}</dd>
    </dl>
    ${editPeopleHtml(d)}
    <div class="file-actions">${viewer}<button class="btn ghost" id="btnDownload">${window.absIc("download")} Descargar</button>${sp}</div>
    <h3>Historial</h3>
    ${timeline(state.openHistory, state.openVersions)}
  `;
}

async function openDoc(id) {
  const d = state.docs.find((x) => x.id === id);
  if (!d) return;
  state.open = d; state.pending = null; state.openHistory = []; state.openVersions = []; state.loadingDoc = true;
  $("drawer").hidden = false; $("scrim").hidden = false;
  document.body.classList.add("drawer-open");
  $("dBody").innerHTML = '<p class="muted">Cargando…</p>';
  $("dCode").textContent = d.code; $("dTitle").textContent = d.title;
  renderRows();
  const [h, v] = await Promise.allSettled([state.store.getHistory(d), state.store.getVersions(d)]);
  if (state.open?.id !== id) return;
  state.loadingDoc = false;
  state.openHistory = h.status === "fulfilled" ? h.value : [];
  state.openVersions = v.status === "fulfilled" ? v.value : [];
  renderDrawer();
  history.replaceState(null, "", `#doc=${encodeURIComponent(id)}`);
}

function closeDoc() {
  state.open = null; state.pending = null;
  $("drawer").hidden = true; $("scrim").hidden = true;
  document.body.classList.remove("drawer-open");
  history.replaceState(null, "", location.pathname + location.search);
  renderRows();
}

async function runAction(action, text) {
  const d = state.open;
  const opts = { user: state.user, revisionScheme: CONFIG.revisionScheme };
  if (ACTION_UI[action].field === "reason") opts.reason = text; else opts.comment = text;
  const { fields, entry } = transition(d, state.openHistory, action, opts);
  const updated = Object.keys(fields).length ? await state.store.updateFields(d, fields) : d;
  await state.store.addHistory(entry);
  // Refresca la ficha y la fila.
  const idx = state.docs.findIndex((x) => x.id === d.id);
  state.openHistory = await state.store.getHistory(updated).catch(() => [...state.openHistory, entry]);
  state.openVersions = await state.store.getVersions(updated).catch(() => state.openVersions);
  const p = reviewProgress(updated, state.openHistory);
  updated._phase = p.phase; updated._pending = p.pending;
  state.docs[idx] = updated; state.open = updated; state.pending = null;
  render(); renderDrawer();
  const msg = {
    submit: "Enviado a revisión.", review_ok: "Revisión aceptada.", review_reject: "Devuelto a borrador con tu comentario.",
    approve: `Aprobado. Revisión ${updated.revision} publicada.`, approve_reject: "Devuelto a borrador con tu comentario.",
    new_revision: "Nueva revisión abierta como borrador.", obsolete: "Marcado como obsoleto.",
  }[action];
  toast(msg);
}

let toastTimer;
function toast(msg) {
  let t = document.querySelector(".toast");
  if (!t) { t = document.createElement("div"); t.className = "toast"; t.setAttribute("role", "status"); document.body.appendChild(t); }
  t.textContent = msg; t.classList.add("show");
  clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove("show"), 3000);
}

// ---------- selector de personas ----------
// En demo: casillas con las personas simuladas. Con SharePoint: correos separados por ";".
function peoplePicker(name, value, multi) {
  const sel = parseEmails(value);
  if (DEMO) {
    if (multi) return `<div class="checks">${DEMO_PEOPLE.map((p) => `<label class="check"><input type="checkbox" name="${name}" value="${esc(p.email)}"${sel.includes(p.email) ? " checked" : ""}> ${esc(p.name)} <span class="muted small">${esc(p.role)}</span></label>`).join("")}</div>`;
    return `<select name="${name}"><option value="">—</option>${DEMO_PEOPLE.map((p) => `<option value="${esc(p.email)}"${sel[0] === p.email ? " selected" : ""}>${esc(p.name)}</option>`).join("")}</select>`;
  }
  return `<input name="${name}" type="${multi ? "text" : "email"}" value="${esc(sel.join("; "))}" placeholder="${multi ? "correo1@absolute.com; correo2@absolute.com" : "aprobador@absolute.com"}">`;
}
function readPeople(form, name, multi) {
  if (DEMO && multi) return [...form.querySelectorAll(`input[name=${name}]:checked`)].map((i) => i.value).join("; ");
  return parseEmails(form.elements[name]?.value).join("; ");
}

// ---------- alta ----------
function openNew() {
  const f = $("newForm");
  f.reset();
  const opts = (list) => list.map((x) => `<option value="${esc(x.code)}">${esc(x.code)} · ${esc(x.name)}</option>`).join("");
  const writable = state.me ? C.projects.filter((p) => permissions(state.me, p).upload) : C.projects;
  f.project.innerHTML = opts(writable); f.discipline.innerHTML = opts(C.disciplines); f.docType.innerHTML = opts(C.types);
  // Precarga con los filtros activos.
  if ($("fProject").value) f.project.value = $("fProject").value;
  if ($("fDiscipline").value) f.discipline.value = $("fDiscipline").value;
  if ($("fType").value) f.docType.value = $("fType").value;
  $("reviewersPick").innerHTML = peoplePicker("reviewers", "", true);
  $("approverPick").innerHTML = peoplePicker("approver", "", false);
  $("newErr").textContent = "";
  suggestNumber();
  $("newDlg").showModal();
}
function partsFromForm(f) { return { project: f.project.value, discipline: f.discipline.value, docType: f.docType.value }; }
function suggestNumber() {
  const f = $("newForm");
  f.number.value = nextNumber(C, state.docs, partsFromForm(f));
  updateCodePreview();
}
function updateCodePreview() {
  const f = $("newForm");
  const code = buildCode(C, partsFromForm(f), f.number.value || 0);
  $("codePreview").textContent = code;
  const folder = C.projects.find((p) => p.code === f.project.value)?.folder;
  $("destFolder").textContent = folder ? `${folder}/` : "raíz de la biblioteca";
  const errs = validateCode(C, code);
  if (state.docs.some((d) => d.code === code)) errs.push("Ya existe ese código.");
  $("codeErr").textContent = errs.join(" ");
  return { code, errs };
}

async function createDoc(ev) {
  ev.preventDefault();
  const f = $("newForm");
  const { code, errs } = updateCodePreview();
  if (errs.length) { $("newErr").textContent = errs.join(" "); return; }
  const file = f.file.files[0];
  if (!file) { $("newErr").textContent = "Elige un archivo."; return; }
  const fields = {
    code, title: f.title.value.trim(), status: STATUS.DRAFT, revision: "",
    ...partsFromForm(f),
    reviewers: readPeople(f, "reviewers", true), approver: readPeople(f, "approver", false),
  };
  $("btnCreate").disabled = true; $("newErr").textContent = "Creando…";
  try {
    const d = await state.store.createDocument({ file, fields });
    await state.store.addHistory({ docId: d.id, at: new Date().toISOString(),
      by: { name: state.user.name, email: me() }, action: "create", from: "", to: STATUS.DRAFT, revision: "", comment: "" });
    state.docs.push(d);
    $("newDlg").close();
    render();
    openDoc(d.id);
    toast(`Borrador ${code} creado.`);
  } catch (e) {
    $("newErr").textContent = e.status === 409 ? "Ya hay un archivo con ese nombre en la biblioteca." : e.message;
  } finally { $("btnCreate").disabled = false; }
}

// ---------- eventos ----------
function wire() {
  $("tabs").addEventListener("click", (e) => {
    const b = e.target.closest("button[data-tab]"); if (!b) return;
    state.tab = b.dataset.tab; render();
  });
  ["search", "fProject", "fDiscipline", "fType"].forEach((id) => $(id).addEventListener("input", renderRows));
  document.querySelector(".docs thead").addEventListener("click", (e) => {
    const th = e.target.closest("th[data-sort]"); if (!th) return;
    const k = th.dataset.sort;
    state.sort = { key: k, desc: state.sort.key === k ? !state.sort.desc : k === "modified" };
    renderRows();
  });
  $("rows").addEventListener("click", (e) => { const tr = e.target.closest("tr[data-id]"); if (tr) openDoc(tr.dataset.id); });
  $("rows").addEventListener("keydown", (e) => {
    if (e.key === "Enter") { const tr = e.target.closest("tr[data-id]"); if (tr) openDoc(tr.dataset.id); }
  });
  $("btnClose").onclick = closeDoc; $("scrim").onclick = closeDoc;
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && !$("drawer").hidden && !$("newDlg").open) closeDoc(); });

  $("dBody").addEventListener("click", async (e) => {
    const act = e.target.closest("[data-act]");
    if (act) { state.pending = act.dataset.act; $("actionsArea").innerHTML = actionsHtml(state.open, state.openHistory); $("actForm")?.text.focus(); return; }
    if (e.target.closest("[data-cancel]")) { state.pending = null; $("actionsArea").innerHTML = actionsHtml(state.open, state.openHistory); return; }
    if (e.target.id === "btnDownload") {
      try {
        const url = await state.store.downloadUrl(state.open);
        const a = document.createElement("a"); a.href = url; a.download = state.open.name; a.rel = "noopener";
        document.body.appendChild(a); a.click(); a.remove();
      } catch (err) { toast("No se pudo descargar: " + err.message); }
    }
  });
  $("dBody").addEventListener("submit", async (e) => {
    e.preventDefault();
    const form = e.target;
    const btn = form.querySelector("button[type=submit]");
    btn.disabled = true;
    try {
      if (form.id === "actForm") await runAction(state.pending, form.text.value);
      if (form.id === "peopleForm") {
        const fields = { reviewers: readPeople(form, "rv", true), approver: readPeople(form, "ap", false) };
        const u = await state.store.updateFields(state.open, fields);
        Object.assign(state.open, u); const i = state.docs.findIndex((x) => x.id === u.id); state.docs[i] = state.open;
        render(); renderDrawer(); toast("Revisores y aprobador guardados.");
      }
    } catch (err) {
      const el = form.querySelector(".err"); if (el) el.textContent = err.message;
      btn.disabled = false;
    }
  });

  $("btnNew").onclick = openNew;
  $("btnCancelNew").onclick = () => $("newDlg").close();
  const nf = $("newForm");
  ["project", "discipline", "docType"].forEach((n) => nf[n].addEventListener("change", suggestNumber));
  nf.number.addEventListener("input", updateCodePreview);
  nf.addEventListener("submit", createDoc);

  $("actAs").addEventListener("change", (e) => {
    const p = DEMO_PEOPLE.find((x) => x.email === e.target.value);
    state.user = { name: p.name, email: p.email }; state.store.user = state.user;
    $("userName").textContent = "";
    state.pending = null; render(); if (state.open) renderDrawer();
  });
}

// ---------- roles ----------
const canWrite = (d) => !state.me || permissions(state.me, { code: d.project }).upload;
// Visita: sólo consulta. Ingeniero y jefe de proyecto: crean documentos en sus proyectos.
// Administrador: todos los proyectos. Devuelve false si el usuario no tiene proyectos.
async function applyRoles(acc) {
  let me;
  try {
    ({ user: me } = await new RoleRegistry((u, o) => state.store._fetch(u, o)).whoAmI({ email: acc.username, name: acc.name }));
  } catch (e) { console.warn("Roles no disponibles:", e.message); return true; }
  state.me = me;
  const rb = $("userRole");
  rb.hidden = false; rb.textContent = me.provisional ? "Administrador (inicial)" : me.role;
  rb.dataset.role = me.role; rb.title = ROLE_INFO[me.role] || "";
  if (me.role !== ROLES.ADMIN) {
    C.projects.splice(0, C.projects.length, ...visibleProjects(me, C.projects));
    fillSelect($("fProject"), C.projects, "Todos los proyectos");
  }
  $("btnNew").hidden = !C.projects.some((p) => permissions(me, p).upload);
  if (!C.projects.length) {
    banner(`Tu usuario (${me.email}) tiene el rol ${me.role} y todavía no tiene proyectos asignados. Pídele al administrador que te asigne uno.`, true);
    $("toolbar").hidden = true; document.querySelector(".table-wrap").hidden = true; $("tabs").hidden = true;
    $("siteName").textContent = "Sin proyectos asignados";
    return false;
  }
  return true;
}

// ---------- arranque ----------
async function main() {
  if (DEMO) C.projects = DEMO_PROJECTS;
  fillSelect($("fProject"), C.projects, "Todos los proyectos");
  fillSelect($("fDiscipline"), C.disciplines, "Todas las disciplinas");
  fillSelect($("fType"), C.types, "Todos los tipos");
  wire();

  if (DEMO) {
    state.store = new MockStore();
    const p = DEMO_PEOPLE[0];
    state.user = { name: p.name, email: p.email }; state.store.user = state.user;
    $("actAs").innerHTML = DEMO_PEOPLE.map((x) => `<option value="${esc(x.email)}">${esc(x.name)} (${esc(x.role)})</option>`).join("");
    $("actAsWrap").hidden = false;
  } else {
    if (!HAS_CLIENT) {
      $("setup").hidden = false; $("toolbar").hidden = true; $("tabs").hidden = true;
      document.querySelector(".table-wrap").hidden = true; $("siteName").textContent = "Sin configurar";
      return;
    }
    try {
      state.auth = await getAuth();
    } catch (e) { banner("No se pudo iniciar Microsoft 365: " + e.message, true); return; }
    const acc = state.auth.getAccount();
    if (!acc) {
      $("btnLogin").hidden = false; $("btnLogin").onclick = () => state.auth.login();
      $("siteName").textContent = "Inicia sesión para ver los documentos";
      $("toolbar").hidden = true; document.querySelector(".table-wrap").hidden = true;
      return;
    }
    state.user = { name: acc.name || acc.username, email: acc.username };
    $("userName").textContent = state.user.name;
    $("btnLogout").hidden = false; $("btnLogout").onclick = () => state.auth.logout();
    state.store = new GraphStore(state.auth);
    if (!(await applyRoles(acc))) return;
  }

  try {
    state.info = await state.store.connect();
    $("siteName").textContent = `${state.info.siteName} · ${state.info.libraryName}`;
    if (state.info.warnings?.length) console.warn("Bibliotecas no disponibles:", state.info.warnings);
  } catch (e) {
    banner("No se pudo conectar con SharePoint: " + e.message, true);
    $("siteName").textContent = "Error de conexión";
    return;
  }
  await load();
  const m = /#doc=([^&]+)/.exec(location.hash);
  if (m) openDoc(decodeURIComponent(m[1]));
}

main();
