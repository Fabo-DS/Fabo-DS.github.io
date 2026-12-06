// SPDX-License-Identifier: GPL-3.0-or-later
// Planos DWG: se convierten a DXF en el propio navegador con LibreDWG (WebAssembly, licencia
// GPL-3.0, ver /compartido/libredwg/COPYING) y se dibujan con el visor DXF de la plataforma.
// El módulo (unos 8 MB, 2 MB comprimido) se baja sólo la primera vez que se abre un DWG; luego
// queda en la caché de la app y sirve sin señal.

const BASE = new URL("./libredwg/", import.meta.url).href;
let modulo = null;

function cargar() {
  if (!modulo) {
    modulo = import(BASE + "libredwg-web.js")
      .then(({ default: crear }) => crear({ locateFile: (f) => BASE + f, print: () => {}, printErr: () => {} }))
      .catch((e) => { modulo = null; throw e; });
  }
  return modulo;
}

// Texto del DXF: UTF-8 si es válido; si no (planos antiguos), Windows-1252.
export function decodificarDxf(bytes) {
  try { return new TextDecoder("utf-8", { fatal: true }).decode(bytes); }
  catch { return new TextDecoder("windows-1252").decode(bytes); }
}

let n = 0;
export async function dwgADxf(buffer) {
  const m = await cargar();
  const id = ++n, ent = `/tmp-${id}.dwg`, sal = `/tmp-${id}.dxf`;
  try {
    m.FS.writeFile(ent, new Uint8Array(buffer));
    const err = m.dwg_write_dxf(ent, sal);
    const ok = m.FS.analyzePath(sal, false).exists;
    if (!ok) throw new Error(`no se pudo leer el DWG (código ${err})`);
    return decodificarDxf(m.FS.readFile(sal));
  } finally {
    for (const f of [ent, sal]) { try { m.FS.unlink(f); } catch { /* no existía */ } }
  }
}
