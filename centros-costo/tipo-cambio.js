// Tipo de cambio del día (pesos chilenos por unidad) para UF, dólar y euro.
//
// Los valores son los que publica el Banco Central de Chile (UF y dólar observado). La API propia del
// Banco Central (si3.bcentral.cl) pide usuario y clave y no acepta llamadas desde el navegador, así que
// esta página estática los lee de mindicador.cl, que republica esas mismas series con acceso abierto.
// La fuente se cambia en /config/cotizaciones.js (centrosCosto.tipoCambio.fuente) si más adelante hay un
// servicio propio con la API del Banco Central; debe responder igual: GET <fuente>/<serie>/<año>.
//
// Parte pura (se prueba con node --test): SERIES, valorEnFecha.

export const SERIES = { UF: "uf", USD: "dolar", EUR: "euro", UTM: "utm" };
export const FUENTE_DEFECTO = "https://mindicador.cl/api";

// serie: [{ fecha: "AAAA-MM-DD…", valor }]. Devuelve el valor vigente en esa fecha: el de ese día o, si ese día
// no hubo publicación (fin de semana o feriado, en el dólar), el último anterior. null si no hay ninguno.
export function valorEnFecha(serie, fechaISO) {
  const dia = String(fechaISO).slice(0, 10);
  let mejor = null;
  for (const p of serie || []) {
    const f = String(p.fecha || "").slice(0, 10);
    if (f <= dia && Number(p.valor) > 0 && (!mejor || f > mejor.fecha)) mejor = { fecha: f, valor: Number(p.valor) };
  }
  return mejor;
}

export class TipoCambio {
  constructor({ fuente = FUENTE_DEFECTO, fetchFn = (u) => fetch(u) } = {}) {
    this.fuente = fuente.replace(/\/+$/, "");
    this.fetchFn = fetchFn;
    this.cache = new Map(); // "uf-2026" → Promise<serie>
  }
  async _serie(codigo, anio) {
    const k = `${codigo}-${anio}`;
    if (!this.cache.has(k)) {
      const p = (async () => {
        const clave = `abs.tc.${k}`, hoy = new Date().toISOString().slice(0, 10);
        try { const c = JSON.parse(localStorage.getItem(clave) || "null"); if (c?.dia === hoy) return c.serie; } catch {}
        const r = await this.fetchFn(`${this.fuente}/${codigo}/${anio}`);
        if (!r.ok) throw new Error(`tipo de cambio ${r.status}`);
        const serie = ((await r.json()).serie || []).map((x) => ({ fecha: String(x.fecha).slice(0, 10), valor: Number(x.valor) }));
        try { localStorage.setItem(clave, JSON.stringify({ dia: hoy, serie })); } catch {}
        return serie;
      })();
      p.catch(() => this.cache.delete(k));
      this.cache.set(k, p);
    }
    return this.cache.get(k);
  }
  // { valor, fecha, fuente } en pesos por unidad de la moneda. Pesos = 1. null si no se pudo obtener.
  async valor(moneda, fechaISO) {
    if (!moneda || moneda === "CLP") return { valor: 1, fecha: String(fechaISO).slice(0, 10), fuente: "" };
    const codigo = SERIES[moneda];
    if (!codigo) return null;
    const anio = Number(String(fechaISO).slice(0, 4));
    try {
      // Los primeros días del año el dólar puede no tener publicación aún: se usa el último del año anterior.
      const v = valorEnFecha(await this._serie(codigo, anio), fechaISO) || valorEnFecha(await this._serie(codigo, anio - 1), fechaISO);
      return v ? { ...v, fuente: "Banco Central de Chile" } : null;
    } catch (e) { console.warn("Sin tipo de cambio", moneda, fechaISO, e); return null; }
  }
}

// Valores fijos para el modo demo y las pruebas.
export class TipoCambioDemo {
  constructor(valores = { UF: 39650.12, USD: 948.35, EUR: 1003.2 }) { this.valores = valores; }
  async valor(moneda, fechaISO) {
    if (!moneda || moneda === "CLP") return { valor: 1, fecha: String(fechaISO).slice(0, 10), fuente: "" };
    const v = this.valores[moneda];
    return v ? { valor: v, fecha: String(fechaISO).slice(0, 10), fuente: "Banco Central de Chile (demo)" } : null;
  }
}
