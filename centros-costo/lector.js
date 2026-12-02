// Lectura de boletas y facturas chilenas para prellenar gastos (parte pura, se prueba con node --test).
//
// Tres fuentes, de más a menos confiable (la lectura de archivos está en lector-archivos.js):
//   - XML del DTE (el que envía el proveedor o se baja del SII): datos exactos, con el detalle de ítems.
//   - PDF con texto (factura electrónica descargada): se lee el texto y se buscan los datos por sus etiquetas.
//   - Foto o PDF escaneado: se reconoce el texto en el navegador (OCR) y se aplica lo mismo; puede equivocarse.
// Siempre se muestra lo leído para que la persona lo revise antes de guardar.
//
// Resultado común de leerXmlDte / leerTextoDocumento:
//   { tipo, codigoTipo, folio, fecha (AAAA-MM-DD), proveedor, rut, rutValido, neto, exento, iva, total,
//     items: [{ descripcion, cantidad, precio, monto }], origen: "xml" | "texto", avisos: [] }
//   Los montos de los ítems son netos en facturas y con IVA en boletas (como vienen en el documento).

export const TIPOS_DTE = {
  33: "Factura", 34: "Factura exenta", 39: "Boleta", 41: "Boleta exenta", 46: "Factura de compra",
  52: "Guía de despacho", 56: "Nota de débito", 61: "Nota de crédito", 110: "Factura de exportación",
};
export const IVA = 0.19;

// ---------- RUT ----------
export function dvRut(cuerpo) {
  let s = 0, m = 2;
  for (const d of String(cuerpo).replace(/\D/g, "").split("").reverse()) { s += Number(d) * m; m = m === 7 ? 2 : m + 1; }
  const r = 11 - (s % 11);
  return r === 11 ? "0" : r === 10 ? "K" : String(r);
}
export function normalizarRut(s) {
  const m = String(s || "").toUpperCase().replace(/[^0-9K]/g, "").match(/^(\d{7,8})([0-9K])$/);
  if (!m) return "";
  return `${m[1].replace(/\B(?=(\d{3})+(?!\d))/g, ".")}-${m[2]}`;
}
export const rutValido = (s) => { const n = normalizarRut(s); return !!n && dvRut(n.split("-")[0]) === n.split("-")[1]; };

// ---------- números y fechas ----------
// "1.234.567" / "$ 1.234.567" / "1.234,50" / "1234567" / "31,5" / "1,234.50"
export function parseMonto(s) {
  let t = String(s ?? "").replace(/[$\s]/g, "").replace(/^-/, "");
  const neg = /^\s*-/.test(String(s ?? ""));
  if (!t) return NaN;
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, "").replace(",", ".");
  else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(t)) t = t.replace(/,/g, "");
  else if (/^\d+,\d+$/.test(t)) t = t.replace(",", ".");
  const n = Number(t);
  return Number.isFinite(n) ? (neg ? -n : n) : NaN;
}
const MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const iso = (y, m, d) => {
  y = Number(y); m = Number(m); d = Number(d);
  if (y < 100) y += 2000;
  if (!(y >= 2000 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return "";
  return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
};
export function buscarFecha(texto) {
  const t = String(texto || "");
  let m = t.match(/(\d{1,2})\s*(?:de\s+)?(enero|febrero|marzo|abril|mayo|junio|julio|agosto|sep?tiembre|octubre|noviembre|diciembre)\s*(?:de[l]?\s+)?(\d{4})/i);
  if (m) { const mes = MESES.findIndex((x) => x.startsWith(m[2].toLowerCase().slice(0, 3))) + 1; const f = iso(m[3], mes, m[1]); if (f) return f; }
  m = t.match(/\b(\d{4})-(\d{2})-(\d{2})\b/);
  if (m) { const f = iso(m[1], m[2], m[3]); if (f) return f; }
  m = t.match(/\b(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4}|\d{2})\b/);
  if (m) { const f = iso(m[3], m[2], m[1]); if (f) return f; }
  return "";
}

// ---------- categorías ----------
const REGLAS_CATEGORIA = [
  ["Viáticos y traslados", /\b(flete|traslado|pasaje|peaje|tag|combustible|bencina|petr[oó]leo|di[eé]sel|gasolina|estacionamiento|hotel|hostal|alojamiento|almuerzo|colaci[oó]n|cena|desayuno|comida|restaurant|vi[aá]tico|taxi|uber|bus|vuelo|a[eé]reo)\b/i],
  ["Subcontratos", /\b(montaje|instalaci[oó]n|subcontrat|mano de obra|cuadrilla|servicio de|asesor[ií]a|ingenier[ií]a|programaci[oó]n|calibraci[oó]n|mantenci[oó]n)\b/i],
  ["Equipos", /\b(plc|variador|servidor|notebook|computador|equipo|licencia|switch|router|sensor|transmisor|ups|hmi|pantalla|m[oó]dulo|controlador|medidor|analizador|motor|bomba|tablero|gateway|c[aá]mara)\b/i],
  ["Otros", /\b(arriendo|alquiler|seguro|comisi[oó]n|multa|interes|inter[eé]s)\b/i],
  ["Materiales", /\b(cable|conductor|tornillo|perno|tuerca|golilla|conector|terminal|canaleta|ducto|tubo|ca[ñn]er[ií]a|codo|abrazadera|escalerilla|soporte|riel|din|borne|fusible|interruptor|automático|enchufe|caja|pintura|cinta|amarra|prensaestopa|huincha|silicona|adhesivo|ferreter|material|repuesto|filtro|aceite|electrodo|disco)\b/i],
];
export function adivinarCategoria(descripcion, porDefecto = "Materiales") {
  const d = String(descripcion || "");
  for (const [cat, re] of REGLAS_CATEGORIA) if (re.test(d)) return cat;
  return porDefecto;
}

// ---------- XML DTE (SII) ----------
const decodeXml = (s) => String(s ?? "").replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
  .replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n))).replace(/&amp;/g, "&").trim();
const tag = (xml, nombre) => { const m = String(xml || "").match(new RegExp(`<(?:\\w+:)?${nombre}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${nombre}>`)); return m ? decodeXml(m[1]) : ""; };
const tags = (xml, nombre) => [...String(xml || "").matchAll(new RegExp(`<(?:\\w+:)?${nombre}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${nombre}>`, "g"))].map((m) => m[1]);
const numXml = (s) => (s === "" ? 0 : Number(s) || 0);

export const esXmlDte = (texto) => /<(?:\w+:)?(DTE|EnvioDTE|EnvioBOLETA|Documento)\b/.test(String(texto || ""));

// Lee el primer documento de un XML del SII (DTE suelto, EnvioDTE o EnvioBOLETA).
export function leerXmlDte(xml) {
  const doc = tags(xml, "Documento")[0] || xml;
  const enc = tag(doc, "Encabezado");
  if (!enc) throw new Error("El XML no parece una factura o boleta electrónica del SII.");
  const idDoc = tag(enc, "IdDoc"), emisor = tag(enc, "Emisor"), tot = tag(enc, "Totales");
  const codigo = Number(tag(idDoc, "TipoDTE")) || 0;
  const rut = normalizarRut(tag(emisor, "RUTEmisor"));
  const items = tags(doc, "Detalle").map((d) => {
    const nombre = tag(d, "NmbItem"), dsc = tag(d, "DscItem");
    const monto = numXml(tag(d, "MontoItem"));
    return { descripcion: [nombre, dsc && dsc !== nombre ? dsc : ""].filter(Boolean).join(" · ").replace(/\s+/g, " ").slice(0, 250),
      cantidad: numXml(tag(d, "QtyItem")) || 1, precio: numXml(tag(d, "PrcItem")) || monto, monto,
      exento: tag(d, "IndExe") === "1" };
  }).filter((it) => it.descripcion || it.monto);
  // Descuentos o recargos globales (DscRcgGlobal): se agregan como una línea más para que la suma cuadre.
  for (const dr of tags(doc, "DscRcgGlobal")) {
    const valor = numXml(tag(dr, "ValorDR")), pct = tag(dr, "TpoValor") === "%", esDesc = tag(dr, "TpoMov") === "D";
    const base = items.reduce((s, it) => s + (it.exento ? 0 : it.monto), 0);
    const monto = Math.round(pct ? (base * valor) / 100 : valor) * (esDesc ? -1 : 1);
    if (monto) items.push({ descripcion: tag(dr, "GlosaDR") || (esDesc ? "Descuento" : "Recargo"), cantidad: 1, precio: monto, monto });
  }
  const r = {
    origen: "xml", codigoTipo: codigo, tipo: TIPOS_DTE[codigo] || (codigo ? `Documento ${codigo}` : "Documento"),
    folio: tag(idDoc, "Folio"), fecha: tag(idDoc, "FchEmis"),
    proveedor: tag(emisor, "RznSoc") || tag(emisor, "RznSocEmisor"), rut, rutValido: rutValido(rut),
    neto: numXml(tag(tot, "MntNeto")), exento: numXml(tag(tot, "MntExe")), iva: numXml(tag(tot, "IVA")), total: numXml(tag(tot, "MntTotal")),
    items: items.map(({ exento, ...it }) => it), avisos: [],
  };
  return completarTotales(r);
}

// ---------- texto (PDF o foto) ----------
const RE_RUT = /(\d{1,2}[.,\s]?\d{3}[.,\s]?\d{3})\s*-\s*([\dkK])\b/g;
// Montos al final de una línea: "1.234.567", "$ 1.990", "12,5". Los porcentajes no cuentan.
const RE_NUM = /-?\$?\s?\d{1,3}(?:\.\d{3})+(?:,\d+)?(?!\s*%)|-?\$?\s?\d+(?:,\d{1,3})?(?![\d%.,])/g;
const numeros = (linea) => [...String(linea).matchAll(RE_NUM)].map((m) => ({ txt: m[0], n: parseMonto(m[0]), i: m.index }))
  .filter((x) => Number.isFinite(x.n) && !/%/.test(String(linea).slice(x.i + x.txt.length, x.i + x.txt.length + 2)));
const ultimoMonto = (linea) => { const ns = numeros(linea.replace(RE_RUT, " ")); return ns.length ? ns[ns.length - 1].n : NaN; };

const TIPOS_TEXTO = [
  [61, /nota\s+de\s+cr[eé]dito/i], [56, /nota\s+de\s+d[eé]bito/i], [52, /gu[ií]a\s+de\s+despacho/i],
  [34, /factura\s+(?:electr[oó]nica\s+)?(?:no\s+afecta\s+o\s+)?exenta/i], [46, /factura\s+de\s+compra/i], [33, /factura/i],
  [41, /boleta\s+(?:electr[oó]nica\s+)?(?:no\s+afecta\s+o\s+)?exenta/i], [39, /boleta/i],
];
const ETIQUETAS = /\b(r\.?\s*u\.?\s*t|giro|direcci[oó]n|domicilio|comuna|ciudad|fono|tel[eé]fono|e-?mail|correo|fecha|se[ñn]or(?:es)?|factura|boleta|electr[oó]nica|s\.?\s*i\.?\s*i|folio|n[°º]|p[aá]gina|original|copia|vendedor|cajero|caja|sucursal|casa matriz|www\.|@)/i;
const FIN_ITEMS = /^\W*(monto\s+neto|total\s+neto|neto|sub\s*-?\s*total|monto\s+exento|exento|i\.?\s*v\.?\s*a\.?|total|timbre|forma\s+de\s+pago|son:)/i;
const INICIO_ITEMS = /\b(descripci[oó]n|detalle|producto|art[ií]culo|[ií]tem|cantidad|cant\.?|glosa)\b/i;
const NO_ITEM = /\b(r\.?\s*u\.?\s*t\.?|giro|direcci[oó]n|comuna|ciudad|fono|tel[eé]fono|fecha|folio|www\.|resoluci[oó]n|timbre|verifique|s\.\s*i\.\s*i\.?)(\b|:)|@|^\W*(vuelto|efectivo|tarjeta|d[eé]bito|cr[eé]dito|pago|cambio|caja|cajero|vendedor|sucursal|n[°º])\b/i;

export function leerTextoDocumento(texto, { rutPropio = "" } = {}) {
  const lineas = String(texto || "").split(/\r?\n/).map((l) => l.replace(/[|]/g, " ").replace(/\s+$/g, "").trim()).filter(Boolean);
  const todo = lineas.join("\n");
  const avisos = [];

  // Tipo: el primero que aparece en el documento (el recuadro del tipo va arriba; las referencias, abajo).
  let codigo = 0, posTipo = Infinity, lineaTipo = -1;
  for (const [c, re] of TIPOS_TEXTO) { const m = todo.match(re); if (m && m.index < posTipo) { posTipo = m.index; codigo = c; } }
  if (codigo) lineaTipo = todo.slice(0, posTipo).split("\n").length - 1;

  // Folio: "N° 12345" cerca del tipo, o "Folio: 12345".
  let folio = "";
  // El OCR suele leer "N°" como "N*", "Nº", "No" o "N\"".
  const reFolio = /(?:\bfolio|\bn(?:[°º*"']|ro\.?|o\.?|\.|úmero)?)\s*[:#.]?\s*[°º]?\s*(\d{1,10})\b/i;
  const cerca = lineaTipo >= 0 ? lineas.slice(Math.max(0, lineaTipo - 2), lineaTipo + 4) : [];
  // Cerca del tipo, una línea "N? 12345" sola es el folio aunque el OCR cambie el símbolo (NS, N9, N?).
  for (const l of cerca) { const m = l.match(/^\W*n\s?\S?\s+(\d{3,10})\s*$/i); if (m) { folio = m[1].replace(/^0+(?=\d)/, ""); break; } }
  if (!folio) for (const l of [...cerca, ...lineas]) { if (/folio|\bn\s*[°º*"'.]|\bnro|\bno\.?\s*\d|número/i.test(l)) { const m = l.replace(RE_RUT, " ").match(reFolio); if (m) { folio = m[1].replace(/^0+(?=\d)/, ""); break; } } }

  // RUT del proveedor: el primero que no sea el nuestro.
  const propio = normalizarRut(rutPropio);
  const ruts = [...todo.matchAll(RE_RUT)].map((m) => ({ rut: normalizarRut(m[1] + m[2]), i: m.index })).filter((x) => x.rut && x.rut !== propio);
  const rut = ruts[0]?.rut || "";
  if (rut && !rutValido(rut)) avisos.push(`Revisa el RUT ${rut}: su dígito verificador no calza.`);

  // Fecha: la línea de "emisión" o "fecha" primero.
  const lFecha = lineas.find((l) => /emisi[oó]n/i.test(l) && buscarFecha(l)) || lineas.find((l) => /fecha/i.test(l) && buscarFecha(l));
  const fecha = buscarFecha(lFecha || "") || buscarFecha(todo);

  // Proveedor: la primera línea con texto antes del primer RUT (en las facturas, la razón social va arriba).
  const iRut = ruts[0] ? todo.slice(0, ruts[0].i).split("\n").length - 1 : Math.min(lineas.length, 6);
  const fin = lineas.findIndex((l) => /se[ñn]or(?:es)?|cliente|raz[oó]n social\s*:/i.test(l));
  // Cada línea se parte en columnas (3+ espacios): la razón social suele compartir línea con el recuadro del RUT.
  const candidatos = lineas.slice(0, Math.max(1, fin >= 0 ? Math.min(fin, Math.max(iRut, 1) + 1) : Math.max(iRut, 1) + 1))
    .flatMap((l) => l.split(/\s{3,}/)).map((l) => l.replace(RE_RUT, " ").replace(/\s+/g, " ").trim())
    .filter((l) => (l.match(/[a-záéíóúñ]/gi) || []).length >= 4 && !ETIQUETAS.test(l));
  const proveedor = (candidatos.find((l) => /\b(spa|s\.?\s?a\.?|ltda\.?|limitada|e\.?i\.?r\.?l\.?|y c[ií]a)\b/i.test(l)) || candidatos[0] || "").slice(0, 120);

  // Totales por etiqueta (el monto va al final de la línea o en la siguiente).
  const montoEtiqueta = (re, excluir) => {
    // La última línea con la etiqueta y un monto (los totales van al final del documento).
    let ultimo = NaN;
    lineas.forEach((l, i) => {
      if (!re.test(l) || (excluir && excluir.test(l))) return;
      let n = ultimoMonto(l.replace(re, " "));
      if (!Number.isFinite(n) && lineas[i + 1] && !/[a-z]{3}/i.test(lineas[i + 1])) n = ultimoMonto(lineas[i + 1]);
      if (Number.isFinite(n) && n > 0) ultimo = n;
    });
    return ultimo;
  };
  const neto = montoEtiqueta(/\b(monto\s+neto|neto|sub\s*-?\s*total|afecto)\b/i, /total\s+neto\s+exento/i);
  const exento = montoEtiqueta(/\b(monto\s+)?exento\b/i, /no\s+afecta\s+o\s+exenta|factura\s+exenta/i);
  const iva = montoEtiqueta(/\bi\.?\s*v\.?\s*a\.?\b/i, /incluido|incluye|no\s+afecta/i);
  // Total: el mayor monto en una línea con "total" que no sea subtotal ni neto.
  let total = NaN;
  lineas.forEach((l, i) => {
    if (!/\btotal\b/i.test(l) || /sub\s*-?\s*total|total\s+neto|total\s+exento|total\s+iva|total\s+descuento|cantidad|items?\b/i.test(l)) return;
    let n = ultimoMonto(l);
    if (!Number.isFinite(n) && lineas[i + 1] && !/[a-z]{3}/i.test(lineas[i + 1])) n = ultimoMonto(lineas[i + 1]);
    if (Number.isFinite(n) && (!Number.isFinite(total) || n > total)) total = n;
  });

  const items = leerItems(lineas);
  const r = { origen: "texto", codigoTipo: codigo, tipo: TIPOS_DTE[codigo] || "Documento", folio, fecha, proveedor, rut, rutValido: rut ? rutValido(rut) : false,
    neto: Number.isFinite(neto) ? neto : 0, exento: Number.isFinite(exento) ? exento : 0, iva: Number.isFinite(iva) ? iva : 0, total: Number.isFinite(total) ? total : 0,
    items, avisos };
  return completarTotales(r);
}

// Líneas de detalle: texto seguido de montos, entre el encabezado de la tabla (si se ve) y los totales.
export function leerItems(lineas) {
  // Encabezado de la tabla: "Cantidad  Descripción  Precio  Total" (sin montos).
  const ini = lineas.findIndex((l) => INICIO_ITEMS.test(l) && !numeros(l).some((x) => Math.abs(x.n) >= 10));
  let finI = lineas.findIndex((l, i) => i > ini && FIN_ITEMS.test(l));
  if (finI < 0) finI = lineas.length;
  const zona = lineas.slice(ini + 1, finI);
  const out = [];
  for (const l of zona) {
    if (NO_ITEM.test(l) || FIN_ITEMS.test(l)) continue;
    const ns = numeros(l);
    if (!ns.length) continue;
    const ult = ns[ns.length - 1];
    // Números pegados al final de la línea (los montos de las columnas).
    let k = ns.length - 1;
    while (k > 0 && /^\s*(?:[x×*@]|c\/u|un\.?|und\.?)?\s*$/i.test(l.slice(ns[k - 1].i + ns[k - 1].txt.length, ns[k].i))) k--;
    const cola = ns.slice(k);
    const monto = ult.n;
    if (!(Math.abs(monto) >= 1)) continue;
    const prev = cola.slice(0, -1).map((x) => x.n);
    // cantidad × precio ≈ monto (se tolera el redondeo). Se busca el par desde la derecha; los números antes de la
    // cantidad son parte del texto ("CINTA 3M SUPER 33   10   1.590   15.900").
    const cuadra = (q, p) => q > 0 && p > 0 && Math.abs(q * p - Math.abs(monto)) <= Math.max(2, Math.abs(monto) * 0.01);
    let par = -1;
    for (let j = prev.length - 2; j >= 0; j--) if (cuadra(prev[j], prev[j + 1])) { par = j; break; }
    let texto = l.slice(0, cola[Math.max(0, par)].i).trim();
    let cantidad = 0, precio = monto;
    if (par >= 0) { cantidad = prev[par]; precio = prev[par + 1]; }
    // Cantidad al comienzo ("2 UN Cable ...", "2 x Cable").
    const mc = texto.match(/^(\d{1,4}(?:,\d+)?)\s*(?:x\s+|un\.?\s+|und\.?\s+|c\/u\s+)?(?=[a-záéíóúñ])/i);
    if (mc) { if (!cantidad) cantidad = parseMonto(mc[1]); texto = texto.slice(mc[0].length).trim(); }
    if (par < 0 && prev.length) {
      const p = prev[prev.length - 1];
      if (cantidad && cuadra(cantidad, p)) precio = p;
      else if (!cantidad && p > 0 && Number.isInteger(Math.abs(monto) / p) && Math.abs(monto) / p <= 999) { cantidad = Math.abs(monto) / p; precio = p; }
    }
    // Códigos de producto al comienzo ("10023 Cable", "AB-1020 Cable") se quitan.
    texto = texto.replace(/^[-*·.:]+/, "").replace(/^(?=[\w-]*\d{3})[A-Z0-9-]{4,}\s+(?=\S)/i, "").replace(/\s{2,}/g, " ").trim();
    if ((texto.match(/[a-záéíóúñ]/gi) || []).length < 3) continue;
    const desc = /descuento|dcto\.?|rebaja/i.test(texto);
    out.push({ descripcion: texto.slice(0, 250), cantidad: cantidad || 1, precio: desc ? -Math.abs(precio) : precio, monto: desc ? -Math.abs(monto) : monto });
  }
  return out;
}

// Rellena lo que falte de neto/IVA/total y revisa que cuadren.
export function completarTotales(r) {
  const boleta = r.codigoTipo === 39 || r.codigoTipo === 41;
  const exenta = r.codigoTipo === 34 || r.codigoTipo === 41;
  if (!r.total && (r.neto || r.exento)) r.total = Math.round(r.neto + r.exento + (r.iva || (exenta ? 0 : Math.round(r.neto * IVA))));
  if (!r.iva && r.neto && !exenta && r.total && Math.abs(r.total - r.exento - r.neto * (1 + IVA)) <= 2) r.iva = r.total - r.exento - r.neto;
  if (!r.neto && r.total && !exenta) { const base = r.total - r.exento; r.neto = r.iva ? base - r.iva : Math.round(base / (1 + IVA)); if (!r.iva) r.iva = base - r.neto; }
  if (exenta && !r.exento && r.total && !r.neto) r.exento = r.total;
  if (r.neto && r.iva && r.total && Math.abs(r.neto + r.iva + r.exento - r.total) > 2) r.avisos.push("Neto + IVA no suma el total: revisa los montos.");
  // Ítems: deberían sumar el neto (facturas) o el total (boletas).
  const suma = r.items.reduce((s, it) => s + (Number(it.monto) || 0), 0);
  const esperado = montoGasto(r);
  if (r.items.length && esperado && Math.abs(suma - esperado) > Math.max(2, esperado * 0.005)) {
    // Facturas con precios con IVA incluido: se pasan a neto si así cuadran.
    if (!boleta && r.neto && Math.abs(suma - (r.neto + r.iva)) <= Math.max(2, r.total * 0.005)) {
      r.items = r.items.map((it) => ({ ...it, precio: it.precio / (1 + IVA), monto: Math.round(it.monto / (1 + IVA)) }));
      ajustarRedondeo(r.items, esperado);
    }
  }
  if (!r.fecha) r.avisos.push("No encontré la fecha del documento.");
  if (!esperado) r.avisos.push("No encontré el monto total.");
  return r;
}
const ajustarRedondeo = (items, esperado) => {
  const dif = Math.round(esperado - items.reduce((s, it) => s + it.monto, 0));
  if (items.length && Math.abs(dif) <= items.length) items[items.length - 1].monto += dif;
};

// Monto que se registra como gasto: facturas en neto (el IVA se recupera como crédito fiscal); boletas con IVA
// (no se recupera, el gasto es lo pagado). Lo exento se suma siempre.
export function montoGasto(r) {
  const boleta = r.codigoTipo === 39 || r.codigoTipo === 41;
  if (boleta) return r.total || r.neto + r.iva + r.exento;
  return (r.neto || 0) + (r.exento || 0) || r.total || 0;
}
export const etiquetaMonto = (r) => (r.codigoTipo === 39 || r.codigoTipo === 41 ? "con IVA (boleta: el IVA no se recupera)" : "neto (el IVA va como crédito fiscal)");

// Texto para el campo Documento del gasto: "Factura 18233".
export const textoDocumento = (r) => [r.tipo && r.tipo !== "Documento" ? r.tipo : "", r.folio].filter(Boolean).join(" ") || "";

// Clave para avisar si el mismo documento ya se registró (mismo proveedor, tipo y folio).
export const claveDocumento = (d) => (d && d.rut && d.folio ? `${normalizarRut(d.rut)}|${d.codigoTipo || ""}|${String(d.folio).replace(/^0+/, "")}` : "");
export function documentoRepetido(doc, gastos = []) {
  const k = claveDocumento(doc);
  if (!k) return null;
  return gastos.find((g) => claveDocumento(g.documentoTributario) === k) || null;
}

// Gastos a guardar a partir de lo revisado: uno por ítem o uno solo por el total.
//   base: campos comunes del gasto (centroId, fecha, moneda, proveedor, documento…); items: [{ descripcion, categoria, monto }]
export function gastosDeDocumento(base, items, { separar = true, descripcion = "", categoria = "Otros", grupo = "" } = {}) {
  const validos = items.filter((it) => String(it.descripcion || "").trim() && Number(it.monto));
  if (separar && validos.length) {
    return validos.map((it, i) => ({ ...base, descripcion: String(it.descripcion).trim(), categoria: it.categoria || categoria, monto: Number(it.monto),
      ...(grupo ? { grupoDocumento: grupo, itemDocumento: `${i + 1}/${validos.length}` } : {}) }));
  }
  const total = validos.reduce((s, it) => s + Number(it.monto), 0);
  const desc = String(descripcion || "").trim() || validos.map((it) => String(it.descripcion).trim()).join(", ").slice(0, 250);
  return [{ ...base, descripcion: desc, categoria, monto: base.monto ?? total }];
}
