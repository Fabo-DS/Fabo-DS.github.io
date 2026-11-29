// Lógica pura del control documental: codificación, revisiones, estados y permisos.
// No toca la red ni el DOM, así se puede probar con Node (ver tests/workflow.test.mjs).

export const STATUS = {
  DRAFT: "Borrador",
  REVIEW: "En revisión",
  APPROVED: "Aprobado",
  OBSOLETE: "Obsoleto",
};

export const ACTIONS = {
  create:         { label: "Documento creado" },
  submit:         { label: "Enviado a revisión" },
  review_ok:      { label: "Revisión aceptada" },
  review_reject:  { label: "Revisión rechazada" },
  approve:        { label: "Aprobado" },
  approve_reject: { label: "Rechazado por el aprobador" },
  new_revision:   { label: "Nueva revisión iniciada" },
  obsolete:       { label: "Marcado como obsoleto" },
};

// ---------- codificación ----------
export function codePrefix(coding, { project, discipline, docType }) {
  return [coding.company, project, discipline, docType].join(coding.separator);
}

export function buildCode(coding, parts, number) {
  return codePrefix(coding, parts) + coding.separator + String(number).padStart(coding.numberDigits, "0");
}

export function parseCode(coding, code) {
  const sep = coding.separator.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`^${coding.company}${sep}([A-Z0-9]+)${sep}([A-Z0-9]+)${sep}([A-Z0-9]+)${sep}(\\d{${coding.numberDigits},})$`);
  const m = re.exec(String(code || "").trim().toUpperCase());
  if (!m) return null;
  return { project: m[1], discipline: m[2], docType: m[3], number: parseInt(m[4], 10) };
}

// Valida un código contra las listas configuradas. Devuelve [] si es válido.
export function validateCode(coding, code) {
  const p = parseCode(coding, code);
  if (!p) {
    return [`Formato esperado ${coding.company}${coding.separator}PROYECTO${coding.separator}DISC${coding.separator}TIPO${coding.separator}${"0".repeat(coding.numberDigits)}`];
  }
  const errs = [];
  if (!coding.projects.some((x) => x.code === p.project)) errs.push(`Proyecto desconocido: ${p.project}`);
  if (!coding.disciplines.some((x) => x.code === p.discipline)) errs.push(`Disciplina desconocida: ${p.discipline}`);
  if (!coding.types.some((x) => x.code === p.docType)) errs.push(`Tipo desconocido: ${p.docType}`);
  return errs;
}

// Siguiente número libre para un prefijo, mirando los códigos ya existentes.
export function nextNumber(coding, docs, parts) {
  const prefix = codePrefix(coding, parts);
  let max = 0;
  for (const d of docs) {
    const p = parseCode(coding, d.code);
    if (p && codePrefix(coding, p) === prefix) max = Math.max(max, p.number);
  }
  return max + 1;
}

// ---------- revisiones ----------
export function nextRevision(rev, scheme = "numerica") {
  const r = String(rev ?? "").trim().toUpperCase();
  if (scheme === "letras") {
    if (!/^[A-Z]+$/.test(r)) return "A";
    // A→B … Z→AA (como columnas de hoja de cálculo)
    const chars = r.split("");
    let i = chars.length - 1;
    while (i >= 0 && chars[i] === "Z") { chars[i] = "A"; i--; }
    if (i < 0) return "A" + chars.join("");
    chars[i] = String.fromCharCode(chars[i].charCodeAt(0) + 1);
    return chars.join("");
  }
  return /^\d+$/.test(r) ? String(parseInt(r, 10) + 1) : "0";
}

// ---------- estado del flujo ----------
const norm = (e) => String(e || "").trim().toLowerCase();

export function parseEmails(s) {
  if (Array.isArray(s)) return s.map(norm).filter(Boolean);
  return String(s || "").split(/[;,\s]+/).map(norm).filter(Boolean);
}

// Deriva en qué paso va un documento en revisión a partir del historial.
// history: entradas de ESTE documento, en cualquier orden.
export function reviewProgress(doc, history) {
  const reviewers = parseEmails(doc.reviewers);
  const sorted = [...history].sort((a, b) => new Date(a.at) - new Date(b.at));
  let lastSubmit = -1;
  sorted.forEach((h, i) => { if (h.action === "submit") lastSubmit = i; });
  const round = lastSubmit >= 0 ? sorted.slice(lastSubmit + 1) : [];
  const accepted = new Set(round.filter((h) => h.action === "review_ok").map((h) => norm(h.by?.email)));
  const pending = reviewers.filter((r) => !accepted.has(r));
  return {
    reviewers,
    accepted: reviewers.filter((r) => accepted.has(r)),
    pending,
    phase: doc.status !== STATUS.REVIEW ? null : pending.length ? "revisores" : "aprobador",
    submittedAt: lastSubmit >= 0 ? sorted[lastSubmit].at : null,
  };
}

// Acciones que el usuario puede hacer sobre el documento.
// La seguridad real la aplica SharePoint; esto sólo decide qué botones mostrar.
export function availableActions(doc, history, userEmail, { approvalMode = "app" } = {}) {
  const me = norm(userEmail);
  const out = [];
  if (doc.status === STATUS.DRAFT) out.push("submit");
  if (doc.status === STATUS.REVIEW && approvalMode === "app") {
    const p = reviewProgress(doc, history);
    if (p.phase === "revisores" && p.pending.includes(me)) out.push("review_ok", "review_reject");
    if (p.phase === "aprobador" && norm(doc.approver) === me) out.push("approve", "approve_reject");
  }
  if (doc.status === STATUS.APPROVED) out.push("new_revision", "obsolete");
  return out;
}

// Aplica una acción: devuelve los campos a cambiar y la entrada de historial.
// Lanza Error con mensaje para el usuario si la acción no es válida.
export function transition(doc, history, action, { user, comment = "", reason = "", now = new Date(), revisionScheme = "numerica" } = {}) {
  const at = now.toISOString();
  const entry = (to, extra = {}) => ({
    docId: doc.id, at, by: { name: user?.name || "", email: norm(user?.email) },
    action, from: doc.status, to, revision: doc.revision || "", comment: comment.trim(), ...extra,
  });
  const needComment = () => { if (!comment.trim()) throw new Error("Escribe un comentario con el motivo del rechazo."); };

  switch (action) {
    case "submit": {
      if (doc.status !== STATUS.DRAFT) throw new Error("Sólo un borrador se puede enviar a revisión.");
      if (!parseEmails(doc.reviewers).length) throw new Error("Asigna al menos un revisor.");
      if (!norm(doc.approver)) throw new Error("Asigna un aprobador.");
      const fields = { status: STATUS.REVIEW };
      if (reason.trim()) fields.reason = reason.trim();
      return { fields, entry: entry(STATUS.REVIEW, { comment: (reason || comment).trim() }) };
    }
    case "review_ok": {
      const p = reviewProgress(doc, history);
      if (p.phase !== "revisores" || !p.pending.includes(norm(user?.email))) throw new Error("No tienes una revisión pendiente en este documento.");
      return { fields: {}, entry: entry(STATUS.REVIEW) };
    }
    case "review_reject": {
      const p = reviewProgress(doc, history);
      if (p.phase !== "revisores" || !p.pending.includes(norm(user?.email))) throw new Error("No tienes una revisión pendiente en este documento.");
      needComment();
      return { fields: { status: STATUS.DRAFT }, entry: entry(STATUS.DRAFT) };
    }
    case "approve": {
      const p = reviewProgress(doc, history);
      if (p.phase !== "aprobador" || norm(doc.approver) !== norm(user?.email)) throw new Error("Sólo el aprobador puede aprobar, y después de los revisores.");
      const revision = nextRevision(doc.revision, revisionScheme);
      return {
        fields: { status: STATUS.APPROVED, revision, approvedOn: at },
        entry: entry(STATUS.APPROVED, { revision }),
      };
    }
    case "approve_reject": {
      const p = reviewProgress(doc, history);
      if (p.phase !== "aprobador" || norm(doc.approver) !== norm(user?.email)) throw new Error("Sólo el aprobador puede rechazar en este paso.");
      needComment();
      return { fields: { status: STATUS.DRAFT }, entry: entry(STATUS.DRAFT) };
    }
    case "new_revision": {
      if (doc.status !== STATUS.APPROVED) throw new Error("Sólo se abre una nueva revisión sobre un documento aprobado.");
      return { fields: { status: STATUS.DRAFT, reason: reason.trim() }, entry: entry(STATUS.DRAFT, { comment: (reason || comment).trim() }) };
    }
    case "obsolete": {
      if (doc.status !== STATUS.APPROVED) throw new Error("Sólo un documento aprobado se puede marcar obsoleto.");
      return { fields: { status: STATUS.OBSOLETE }, entry: entry(STATUS.OBSOLETE) };
    }
    default:
      throw new Error("Acción desconocida: " + action);
  }
}
