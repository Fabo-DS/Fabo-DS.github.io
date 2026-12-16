// Sugerencias de palabras clave a partir del texto de un informe mensual (pedido de Ignacio, 2026-12-16).
//
// Se analiza en el navegador, sin enviar el informe a ningún servicio externo:
//   1. Vocabulario técnico conocido (PLC, HMI, SCADA, redes, software Siemens y de terceros, temas de mantención).
//   2. Tags de equipos e instrumentos escritos como en planta: 740-HV-007, 740-PP017, CV-01, OWS-220, RIO-004, TK-08.
//   3. Términos técnicos propios del informe: palabras con mayúsculas y números o en "CamelCase" que se repiten
//      (OpcUaServerWinCCPro, ProgID…).
// Cada sugerencia lleva un puntaje (veces que aparece; el vocabulario y los tags pesan más; lo que está en los
// títulos del índice pesa más). Se quitan las que ya están en las palabras clave del mes.
//
// Parte pura (node --test mantenciones/tests/*.mjs): sugerirPalabras. Navegador: textoDePdf (en indice.js).

const norm = (s) => String(s || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/\s+/g, " ").trim();

// [nombre que se sugiere, expresión que lo encuentra en el texto normalizado (minúsculas, sin tildes)]
export const VOCABULARIO = [
  // Controladores y periferia
  ["S7-1500", /\bs7[\s-]?1500\b/g], ["S7-1200", /\bs7[\s-]?1200\b/g], ["S7-300", /\bs7[\s-]?300\b/g], ["S7-400", /\bs7[\s-]?400h?\b/g],
  ["S7-200", /\bs7[\s-]?200\b/g], ["ET200SP", /\bet[\s-]?200\s?sp\b/g], ["ET200MP", /\bet[\s-]?200\s?mp\b/g], ["ET200M", /\bet[\s-]?200\s?m\b/g],
  ["ET200S", /\bet[\s-]?200\s?s\b/g], ["CPU redundante", /\bcpu redundante|sistema redundante|\bs7-?400h\b/g],
  ["Modicon M340", /\bm340\b/g], ["TI-505", /\bti[\s-]?505\b/g], ["Logo! Siemens", /\blogo!/g],
  // Software
  ["TIA Portal", /\btia portal\b/g], ["STEP 7", /\bstep ?7\b/g], ["PCS 7", /\bpcs ?7\b/g], ["WinCC Professional", /\bwincc (rt )?pro(fesional|fessional)?\b/g],
  ["WinCC Advanced", /\bwincc (rt )?advanced\b/g], ["WinCC Unified", /\bwincc unified\b/g], ["WinCC Runtime", /\bwincc (runtime|rt)\b/g],
  ["WinCC", /\bwincc\b/g], ["Automation License Manager", /\bautomation license manager\b|\balm\b/g], ["Licencias Siemens", /\blicencias?\b/g],
  ["SIMATIC Manager", /\bsimatic manager\b/g], ["PLCSIM", /\bplcsim\b/g], ["Windows Server", /\bwindows server\b/g],
  ["Matrikon", /\bmatrikon\b/g], ["Kepware", /\bkepware|kepserver\b/g],
  // Comunicaciones
  ["OPC UA", /\bopc[\s-]?ua\b|\bua server\b/g], ["OPC DA", /\bopc[\s-]?da\b|\bclassic com\b/g], ["Profibus DP", /\bprofibus( dp)?\b/g],
  ["Profinet", /\bprofinet\b/g], ["Modbus TCP", /\bmodbus[\s/-]?tcp\b/g], ["Modbus RTU", /\bmodbus[\s/-]?rtu\b/g], ["Modbus", /\bmodbus\b/g],
  ["Ethernet/IP", /\bethernet\/ip\b/g], ["PUT/GET", /\bput ?\/ ?get\b/g], ["Conexión S7", /\bs7[\s-]conn?ection\b|\bconexion s7\b/g],
  ["Gateway Moxa", /\bmoxa\b/g], ["Switch Scalance", /\bscalance\b/g], ["Fibra óptica", /\bfibra optica\b/g], ["Red de control", /\bred de control\b/g],
  ["Dirección IP", /\bdirecci[oó]n(es)? ip\b|\bcambio de ip\b|\bips?\b/g], ["DCS", /\bdcs\b/g], ["RIO", /\brio\b|\bremote i\/o\b/g],
  ["Certificados", /\bcertificados?\b/g], ["Servidor / cliente", /\bcliente[\s-]servidor\b|\bservidor[\s-]cliente\b/g],
  // HMI y SCADA
  ["HMI", /\bhmi\b/g], ["SCADA", /\bscada\b/g], ["Comfort Panel", /\bcomfort panel\b|\btp\d{3,4}\b|\bktp\d{3,4}\b/g],
  ["Estación de operación", /\bestaci[oó]n(es)? de operaci[oó]n\b|\bows\b/g], ["Librería de símbolos", /\blibrer[ií]as? (basica de procesos|de simbolos|global)\b/g],
  ["Faceplate", /\bfaceplates?\b/g], ["Alarmas", /\balarmas?\b/g], ["Tendencias", /\btendencias?\b|\btrends?\b/g], ["Recetas", /\brecetas?\b/g],
  // Programación
  ["SCL", /\bscl\b/g], ["Ladder", /\bladder\b|\blad\b/g], ["Bloque de datos (DB)", /\bdb\d{1,4}\b|\bbloques? de datos\b/g],
  ["Bloque de función (FB/FC)", /\bfb\d{1,4}\b|\bfc\d{1,4}\b|\bbloques? de funci[oó]n\b/g], ["Escalamiento de señales", /\bescalamiento\b|\bescalad[ao]s?\b/g],
  ["Lógica de control", /\bl[oó]gica( de (control|programaci[oó]n))?\b/g], ["Interlock", /\binterlocks?\b|\benclavamientos?\b/g],
  ["Control PID", /\bpid\b/g], ["Horómetros", /\bhor[oó]metros?\b|horas de funcionamiento\b/g], ["Modo automático", /\bmodo autom[aá]tico\b/g],
  ["Secuencia de partida", /\bsecuencias? de partida\b|\bcondici[oó]n(es)? de partida\b/g],
  // Equipos e instrumentos
  ["Variador de frecuencia", /\bvariador(es)?( de frecuencia)?\b|\bvdf\b|\bvfd\b|\bsinamics\b|\bmicromaster\b/g], ["SINAMICS", /\bsinamics\b/g],
  ["Arrancador suave", /\barrancador(es)? suave\b|\bsoft ?starter\b/g], ["Motores", /\bmotor(es)?\b/g], ["Bombas", /\bbombas?\b/g], ["Válvulas", /\bv[aá]lvulas?\b/g],
  ["Correas transportadoras", /\bcorreas?( transportadoras?)?\b/g], ["Filtros", /\bfiltros?( cer[aá]micos?| de prensa)?\b/g], ["Chancador", /\bchancador(es)?\b/g],
  ["Instrumentación", /\binstrumentos?\b|\binstrumentaci[oó]n\b/g], ["Transmisores", /\btransmisor(es)?\b/g], ["Señales 4-20 mA", /\b4[\s-]?20 ?ma\b/g],
  ["Sensores de vibración", /\bvibraci[oó]n\b|\bvibradores?\b/g], ["Tablero de control", /\btableros?( de control| plc)?\b/g], ["Cableado", /\bcableado\b|\bcablead[ao]s?\b/g],
  ["Contactores", /\bcontactor(es)?\b/g], ["Relés", /\brel[eé]s?\b/g], ["UPS", /\bups\b/g],
  // Mantención
  ["Respaldo de proyectos", /\brespaldos?\b|\bbackups?\b/g], ["Firmware", /\bfirmware\b/g], ["Diagnóstico de fallas", /\bdiagn[oó]stico\b|\bfallas?\b/g],
  ["Actualización de software", /\bactualizaci[oó]n( de (software|programa|firmware))?\b/g], ["Puesta en marcha", /\bpuesta en marcha\b/g],
  ["Pruebas de funcionamiento", /\bpruebas? de (funcionamiento|comunicaci[oó]n|conexi[oó]n)\b/g], ["Oportunidades de mejora", /\boportunidad(es)? de mejora\b/g],
];
// Palabras que no se sugieren aunque se repitan (encabezados del informe, siglas de firmas, etc.).
const EXCLUIR = /^(informe|mensual|siemens|planta|revision|rev|fecha|emitido|ilustracion|tabla|contenido|documento|absolute|abscontrol|absolute control|control|spa|cnt|pdf|nº|n°)$/;

// Tags de planta: 740-HV-007, 740-PP017, CV-01, OWS-220, RIO-004, TK-08, 740-FV-007. No los N° de documento.
const TAG = /\b(?:\d{2,4}-)?[A-Z]{1,4}-?\d{2,4}[A-Z]?\b/g;
const ES_TAG = (t) => /[A-Z]/.test(t) && /\d/.test(t) && /-|^\d/.test(t) && !/^(?:S7|ET|V|REV|CNT|SP|TP|KTP|DB|FB|FC|OB|IP)\b/i.test(t) && !/^\d{1,2}-\d/.test(t);
// Términos técnicos con mayúsculas internas o letras y números (OpcUaServerWinCCPro, ProgID, V16).
const TERMINO = /\b(?:[A-Z][a-z]+){2,}[A-Za-z0-9]*\b|\b[A-Z][a-zA-Z]*[A-Z][a-zA-Z]*\b/g;

// texto: el del PDF (todas las páginas). temas: títulos del índice (pesan más). existentes: palabras clave del mes.
// → [{ palabra, veces, tipo: "vocabulario" | "tag" | "termino" }] de mayor a menor puntaje, como máximo `max`.
export function sugerirPalabras(texto, { temas = [], existentes = [], max = 12 } = {}) {
  const t = String(texto || ""), n = norm(t), nt = norm(temas.join(" \n "));
  const ya = new Set(existentes.map(norm));
  const yaContiene = (p) => ya.has(norm(p)) || [...ya].some((e) => e.length > 3 && (e.includes(norm(p)) || norm(p).includes(e)) && Math.abs(e.length - norm(p).length) < 6);
  const out = new Map();
  const sumar = (palabra, veces, tipo, peso) => {
    if (!veces || EXCLUIR.test(norm(palabra)) || yaContiene(palabra)) return;
    const k = norm(palabra), x = out.get(k) || { palabra, veces: 0, tipo, puntaje: 0 };
    x.veces += veces; x.puntaje += veces * peso; out.set(k, x);
  };
  for (const [palabra, re] of VOCABULARIO) {
    const veces = (n.match(re) || []).length, enTitulos = (nt.match(re) || []).length;
    // Una sola mención (p. ej. en la introducción) no basta, salvo que esté en los títulos del índice.
    if (veces >= 2 || enTitulos) sumar(palabra, veces, "vocabulario", 2 + (enTitulos ? 3 : 0));
  }
  // Un término general no se sugiere si ya se sugiere uno más preciso (WinCC si está WinCC Professional; Modbus si Modbus TCP).
  for (const [general, precisos] of [["WinCC", ["WinCC Professional", "WinCC Advanced", "WinCC Unified", "WinCC Runtime"]], ["Modbus", ["Modbus TCP", "Modbus RTU"]],
    ["WinCC Runtime", ["WinCC Professional", "WinCC Advanced"]], ["Variador de frecuencia", ["SINAMICS"]]]) {
    if (precisos.some((p) => out.has(norm(p)))) out.delete(norm(general));
  }
  const tags = new Map();
  for (const m of t.matchAll(TAG)) { const tag = m[0].toUpperCase(); if (ES_TAG(tag) && !/INFMAN/i.test(t.slice(m.index - 8, m.index + tag.length + 8))) tags.set(tag, (tags.get(tag) || 0) + 1); }
  for (const [tag, veces] of tags) sumar(tag, veces, "tag", 3);
  const terms = new Map();
  for (const m of t.matchAll(TERMINO)) {
    const w = m[0];
    // Sólo mayúsculas y minúsculas mezcladas (OpcUaServerWinCCPro, ProgID); no palabras en MAYÚSCULAS de títulos.
    if (w.length < 4 || w.length > 30 || !/[a-z]/.test(w) || !/[A-Z].*[A-Z]/.test(w) || EXCLUIR.test(norm(w))) continue;
    if (VOCABULARIO.some(([p]) => norm(p) === norm(w))) continue;
    terms.set(w, (terms.get(w) || 0) + 1);
  }
  for (const [w, veces] of terms) if (veces >= 2 || norm(nt).includes(norm(w))) sumar(w, veces, "termino", 1);
  return [...out.values()].sort((a, b) => b.puntaje - a.puntaje || a.palabra.localeCompare(b.palabra, "es")).slice(0, max)
    .map(({ palabra, veces, tipo }) => ({ palabra, veces, tipo }));
}
