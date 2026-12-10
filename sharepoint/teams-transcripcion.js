// Transcripción oficial de Teams (con el nombre de quien habla) para las Notas.
//
// Después de una reunión de Teams en la que se activó la transcripción (en Teams: Más → Grabar y
// transcribir → Iniciar transcripción), la nota la trae con Microsoft Graph:
//   1. reuniones(): reuniones de Teams del calendario de los últimos días (Calendars.Read).
//   2. transcripcion(): busca la reunión por su enlace (OnlineMeetings.Read), lista sus
//      transcripciones y baja el texto en WebVTT (OnlineMeetingTranscript.Read.All).
// OnlineMeetingTranscript.Read.All necesita consentimiento de un administrador del tenant
// (enlaceConsentimiento()). Normalmente sólo el organizador de la reunión puede leer la transcripción.
// No guarda nada en SharePoint: las frases pasan a la transcripción de la nota ({ t, n, s }).

const GRAPH = "https://graph.microsoft.com/v1.0";
export const SCOPES_TEAMS = [
  "https://graph.microsoft.com/Calendars.Read",
  "https://graph.microsoft.com/OnlineMeetings.Read",
  "https://graph.microsoft.com/OnlineMeetingTranscript.Read.All",
];

// Enlace para que un administrador apruebe los permisos de una vez para toda la organización.
export function enlaceConsentimiento(origen = typeof location !== "undefined" ? location.origin : "https://documentos.abscontrol.cl") {
  const cfg = (typeof window !== "undefined" && window.ABSOLUTE_AUTH_CONFIG) || {};
  const q = new URLSearchParams({ client_id: cfg.clientId || "", scope: SCOPES_TEAMS.join(" "), redirect_uri: origen + "/plataforma/" });
  return `https://login.microsoftonline.com/${cfg.tenantId || "organizations"}/v2.0/adminconsent?${q}`;
}

export class ErrorTeams extends Error {
  constructor(msg, codigo) { super(msg); this.codigo = codigo; }
}

const segundos = (h) => {
  const p = h.trim().split(":").map(Number);
  return p.length === 3 ? p[0] * 3600 + p[1] * 60 + p[2] : p[0] * 60 + p[1];
};
const limpiar = (s) => s.replace(/<[^>]+>/g, "").replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/\s+/g, " ").trim();

// WebVTT de Teams → [{ t: ISO, n: "Nombre", s: "texto" }]. Junta las frases seguidas de la misma
// persona (con menos de 10 s entre ellas) para que se lea como una conversación.
export function leerVtt(vtt, inicioISO) {
  const base = Date.parse(inicioISO || "") || 0;
  const out = [];
  for (const bloque of String(vtt || "").replace(/\r/g, "").split(/\n\n+/)) {
    const lineas = bloque.split("\n");
    const i = lineas.findIndex((l) => l.includes("-->"));
    if (i < 0) continue;
    const [desde, hasta] = lineas[i].split("-->").map((x) => segundos(x.split(" ").filter(Boolean)[0] || "0:0"));
    const cuerpo = lineas.slice(i + 1).join(" ");
    const m = /<v\s+([^>]+)>/.exec(cuerpo);
    const n = m ? limpiar(m[1]) : "";
    const s = limpiar(cuerpo);
    if (!s) continue;
    const ult = out[out.length - 1];
    if (ult && ult.n === n && desde - ult._fin < 10) { ult.s += " " + s; ult._fin = hasta; continue; }
    out.push({ t: new Date(base + desde * 1000).toISOString(), n, s, _fin: hasta });
  }
  return out.map(({ _fin, ...x }) => x);
}

async function pedir(token, url, { texto = false } = {}) {
  const r = await fetch(url.startsWith("http") ? url : GRAPH + url, {
    headers: { Authorization: `Bearer ${token}`, Prefer: 'outlook.timezone="UTC"' },
  });
  if (r.ok) return texto ? r.text() : r.json();
  let cuerpo = null;
  try { cuerpo = await r.json(); } catch { /* sin cuerpo */ }
  const interno = cuerpo?.error?.innerError?.code || cuerpo?.error?.code || "";
  if (interno === "GraphAccessToTranscriptsDisabled")
    throw new ErrorTeams("El acceso a las transcripciones de Teams está desactivado en Microsoft 365. Un administrador debe activarlo.", "desactivado");
  if (r.status === 401 || /consent|Authorization_RequestDenied|InvalidAuthenticationToken/i.test(interno))
    throw new ErrorTeams("Falta el permiso de Microsoft 365 para leer transcripciones de Teams. Un administrador debe aprobarlo una vez.", "permiso");
  if (r.status === 403 || r.status === 404)
    throw new ErrorTeams("No se pudo leer la transcripción de esa reunión. Normalmente sólo el organizador puede traerla.", "acceso");
  throw new ErrorTeams(cuerpo?.error?.message || `Microsoft 365 respondió ${r.status}.`, "otro");
}

// Graph (con Prefer UTC) entrega "2026-12-10T15:00:00.0000000" sin zona.
const utc = (s) => String(s || "").replace(/\.\d+$/, "").replace(/(Z|[+-]\d\d:\d\d)?$/, (m) => m || "Z");

// Reuniones de Teams del calendario, de la más reciente a la más antigua.
export async function reuniones(getToken, { dias = 14, ahora = new Date() } = {}) {
  const token = await getToken(SCOPES_TEAMS);
  const desde = new Date(ahora.getTime() - dias * 864e5).toISOString(), hasta = new Date(ahora.getTime() + 36e5).toISOString();
  const q = new URLSearchParams({ startDateTime: desde, endDateTime: hasta, $select: "subject,start,end,isOnlineMeeting,onlineMeeting,onlineMeetingProvider", $orderby: "start/dateTime desc", $top: "100" });
  const r = await pedir(token, `/me/calendarView?${q}`);
  return (r.value || [])
    .filter((e) => e.onlineMeeting?.joinUrl && (e.onlineMeetingProvider || "teamsForBusiness") === "teamsForBusiness")
    .map((e) => ({ titulo: e.subject || "(sin asunto)", inicio: utc(e.start.dateTime), fin: utc(e.end.dateTime), enlace: e.onlineMeeting.joinUrl }));
}

// Frases de la transcripción de una reunión (todas las transcripciones de esa reunión, en orden).
export async function transcripcion(getToken, enlace) {
  const token = await getToken(SCOPES_TEAMS);
  const filtro = encodeURIComponent(`JoinWebUrl eq '${enlace.replace(/'/g, "''")}'`);
  const m = await pedir(token, `/me/onlineMeetings?$filter=${filtro}`);
  const id = m.value?.[0]?.id;
  if (!id) throw new ErrorTeams("No se encontró esa reunión en Teams.", "acceso");
  const ts = (await pedir(token, `/me/onlineMeetings/${encodeURIComponent(id)}/transcripts`)).value || [];
  if (!ts.length) throw new ErrorTeams("Esa reunión no tiene transcripción. En la próxima, actívala en Teams: Más → Grabar y transcribir → Iniciar transcripción.", "vacia");
  ts.sort((a, b) => Date.parse(a.createdDateTime) - Date.parse(b.createdDateTime));
  const frases = [];
  for (const t of ts) {
    const vtt = await pedir(token, `/me/onlineMeetings/${encodeURIComponent(id)}/transcripts/${encodeURIComponent(t.id)}/content?$format=text/vtt`, { texto: true });
    frases.push(...leerVtt(vtt, t.createdDateTime));
  }
  return frases;
}
