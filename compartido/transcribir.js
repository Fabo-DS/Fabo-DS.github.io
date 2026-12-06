// Transcripción en vivo con el reconocimiento de voz del navegador (Web Speech API).
//
// Funciona en Chrome y Edge (PC y Android) y en Safari de iPhone/iPad. Firefox no lo trae:
// soportaTranscripcion() devuelve false y la nota lo explica. En la app de Android (el WebView no lo
// trae) se usa el reconocedor de Android con el plugin nativo VozNativa (app-nativa/…/VozNativaPlugin.java).
// Chrome envía el audio a su servicio de reconocimiento de voz para convertirlo en texto; no se
// guarda audio en ninguna parte (guardar la grabación queda para más adelante, columna AudioUrl).
//
// Uso:
//   const tr = new Transcriptor({ onParcial(texto), onFinal(texto), onEstado(activo), onError(msg) });
//   tr.iniciar(); … tr.detener();
// El reconocimiento del navegador se corta solo tras unos segundos de silencio o un minuto:
// mientras esté activo se vuelve a encender sin que la persona haga nada.

const Rec = () => (typeof window !== "undefined" ? window.SpeechRecognition || window.webkitSpeechRecognition : null);
// La app nativa trae el plugin VozNativa (APK desde diciembre 2026; las anteriores hay que actualizarlas).
const vozNativa = () => {
  const cap = typeof window !== "undefined" ? window.Capacitor : null;
  return !!(cap?.isNativePlatform?.() && (cap.PluginHeaders || []).some((p) => p.name === "VozNativa"));
};
export const soportaTranscripcion = () => vozNativa() || !!Rec();

const ERRORES = {
  "not-allowed": "No hay permiso para usar el micrófono. Actívalo en el candado de la barra de direcciones y vuelve a intentarlo.",
  "service-not-allowed": "El navegador no permite el reconocimiento de voz en esta página.",
  "audio-capture": "No se encontró un micrófono en este equipo.",
  network: "Sin conexión con el servicio de reconocimiento de voz. La transcripción necesita internet.",
  "language-not-supported": "El navegador no reconoce voz en español.",
};

export class Transcriptor {
  constructor({ idioma = "es-CL", onParcial = () => {}, onFinal = () => {}, onEstado = () => {}, onError = () => {} } = {}) {
    Object.assign(this, { idioma, onParcial, onFinal, onEstado, onError });
    this.activo = false; this.rec = null; this.fallos = 0;
  }

  iniciar() {
    if (vozNativa()) return this._iniciarNativo();
    const R = Rec();
    if (!R) { this.onError("Este navegador no puede transcribir. Abre la nota en Chrome o Edge (en el celular, en Chrome)."); return false; }
    if (this.activo) return true;
    this.activo = true; this.fallos = 0;
    this._encender(R);
    this.onEstado(true);
    return true;
  }

  detener() {
    if (!this.activo) return;
    this.activo = false;
    if (this.nativo) window.Capacitor.nativePromise("VozNativa", "detener", {}).catch(() => {});
    try { this.rec?.stop(); } catch { /* ya detenido */ }
    this.onParcial("");
    this.onEstado(false);
  }

  // App de Android: el plugin reconoce frase por frase y se vuelve a encender solo hasta detener().
  _iniciarNativo() {
    const cap = window.Capacitor;
    this.nativo = true; this.activo = true;
    this.oyente ??= cap.addListener("VozNativa", "voz", (e) => {
      if (!e) return;
      if (e.tipo === "parcial") this.onParcial(e.texto || "");
      else if (e.tipo === "final") {
        const t = (e.texto || "").trim();
        this.onParcial("");
        if (t) this.onFinal(t.charAt(0).toUpperCase() + t.slice(1));
      } else if (e.tipo === "error") { this.onError(e.mensaje || "La transcripción se detuvo."); this.detener(); }
      else if (e.tipo === "estado" && !e.activo && this.activo) { this.activo = false; this.onParcial(""); this.onEstado(false); }
    });
    cap.nativePromise("VozNativa", "iniciar", { idioma: this.idioma }).catch((err) => {
      this.onError(err?.message || "No se pudo iniciar el micrófono.");
      this.detener();
    });
    this.onEstado(true);
    return true;
  }

  // Chrome en Android no maneja bien el modo continuo (corta, repite o pierde frases): ahí se reconoce
  // frase por frase y se vuelve a encender al instante. En PC y iPhone se usa el modo continuo.
  _encender(R) {
    const rec = new R();
    const android = /Android/i.test(navigator.userAgent || "");
    rec.lang = this.idioma; rec.continuous = !android; rec.interimResults = true; rec.maxAlternatives = 1;
    let pendiente = "", oyo = false;
    const final = (txt) => {
      const t = txt.trim();
      if (!t) return;
      const f = t.charAt(0).toUpperCase() + t.slice(1);
      // Android a veces entrega dos veces la misma frase seguida.
      if (f === this.ultimo && Date.now() - this.ultimoT < 4000) return;
      this.ultimo = f; this.ultimoT = Date.now();
      this.onFinal(f);
    };
    rec.onresult = (e) => {
      oyo = true;
      let parcial = "";
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const r = e.results[i], txt = r[0]?.transcript || "";
        if (r.isFinal) final(txt);
        else parcial += txt;
      }
      pendiente = parcial.trim();
      this.onParcial(pendiente);
    };
    rec.onerror = (e) => {
      if (e.error === "no-speech" || e.error === "aborted" || e.error === "network") return; // onend lo vuelve a encender
      const msg = ERRORES[e.error];
      if (msg) { this.onError(msg); this.detener(); }
    };
    rec.onend = () => {
      // Se cortó antes de confirmar la última frase: se guarda lo que alcanzó a reconocer.
      if (pendiente) { final(pendiente); pendiente = ""; this.onParcial(""); }
      if (!this.activo) return;
      // Se cortó solo (silencio, fin de frase, límite de tiempo): se enciende de nuevo. Si se corta
      // apenas encendido sin oír nada muchas veces seguidas (micrófono ocupado, sin red), se detiene.
      this.fallos = !oyo && Date.now() - this.inicio < 1500 ? this.fallos + 1 : 0;
      if (this.fallos > 20) { this.onError("La transcripción se detuvo (sin red o el micrófono está ocupado). Vuelve a tocar Transcribir."); this.detener(); return; }
      setTimeout(() => { if (this.activo) this._encender(R); }, this.fallos ? Math.min(2000, 150 * this.fallos) : 60);
    };
    this.rec = rec; this.inicio = Date.now();
    try { rec.start(); }
    catch (e) {
      // El anterior aún no termina de cerrarse: se reintenta en un momento.
      this.fallos++;
      if (this.fallos > 20) { this.onError("No se pudo iniciar el micrófono: " + e.message); this.detener(); return; }
      setTimeout(() => { if (this.activo) this._encender(R); }, 300);
    }
  }
}
