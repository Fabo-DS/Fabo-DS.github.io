// Corrector ortográfico en segundo plano: carga el diccionario Hunspell es-CL (LibreOffice / RLA-ES)
// con nspell y responde qué palabras están mal y sus sugerencias. Lo usa /compartido/ortografia/ortografia.js.
import nspell from "./nspell.js?v=1";

const DIC = "./es-CL";
let sp = null;
const listo = (async () => {
  const [aff, dic] = await Promise.all([".aff", ".dic"].map((x) => fetch(new URL(DIC + x + "?v=1", import.meta.url)).then((r) => {
    if (!r.ok) throw new Error(`No se pudo descargar el diccionario (${r.status})`);
    return r.text();
  })));
  sp = nspell(aff, dic);
})();

const sinTildes = (s) => s.normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();

// Ordena las sugerencias como Word: primero las que sólo difieren en tildes o mayúsculas, luego las demás.
function sugerencias(p) {
  const base = sinTildes(p), todas = sp.suggest(p);
  const cerca = todas.filter((s) => sinTildes(s) === base);
  const resto = todas.filter((s) => sinTildes(s) !== base);
  return [...cerca, ...resto].slice(0, 6);
}

self.onmessage = async ({ data }) => {
  const { id, tipo } = data;
  try {
    await listo;
    let r = null;
    if (tipo === "revisar") r = data.palabras.filter((p) => !sp.correct(p));
    else if (tipo === "sugerir") r = sugerencias(data.palabra);
    else if (tipo === "agregar") { for (const p of data.palabras) sp.add(p); r = true; }
    self.postMessage({ id, r });
  } catch (e) { self.postMessage({ id, error: String(e?.message || e) }); }
};
