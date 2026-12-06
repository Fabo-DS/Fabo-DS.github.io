// Transcripción en vivo con el reconocimiento de voz del navegador (Web Speech API).
//
// Funciona en Chrome y Edge (PC y Android) y en Safari de iPhone/iPad. Firefox y la app nativa
// (WebView de Android) no lo traen: soportaTranscripcion() devuelve false y la nota lo explica.
// Chrome envía el audio a su servicio de reconocimiento de voz para convertirlo en texto; no se
// guarda audio en ninguna parte (guardar la grabación queda para más adelante, columna AudioUrl).
//
// Uso:
//   const tr = new Transcriptor({ onParcial(texto), onFinal(texto), onEstado(activo), onError(msg) });
//   tr.iniciar(); … tr.detener();
// El reconocimiento del navegador se corta solo tras unos segundos de silencio o un minuto:
// mientras esté activo se vuelve a encender sin que la persona haga nada.

const Rec = () => (typeof window !== "undefined" ? window.SpeechRecognition || window.webkitSpeechRecognition : null);
export const soportaTranscripcion = () => !!Rec();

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
    try { this.rec?.stop(); } catch { /* ya detenido */ }
    this.onParcial("");
    this.onEstado(false);
  }

  _encender(R) {
    const rec = new R();
    rec.lang = this.idioma; rec.continuous = true; rec.interimResults = true; rec.maxAlternatives = 1;
    rec.onresult = (e) => {
      let parcial = "";
      for (let i = e.resultIndex; i < e.results.length; i++) {
        const r = e.results[i], txt = r[0]?.transcript || "";
        if (r.isFinal) { const t = txt.trim(); if (t) this.onFinal(t.charAt(0).toUpperCase() + t.slice(1)); }
        else parcial += txt;
      }
      this.onParcial(parcial.trim());
    };
    rec.onerror = (e) => {
      if (e.error === "no-speech" || e.error === "aborted") return; // silencio: onend lo vuelve a encender
      const msg = ERRORES[e.error];
      if (msg) { this.onError(msg); this.detener(); }
    };
    rec.onend = () => {
      if (!this.activo) return;
      // Se cortó solo (silencio, límite de tiempo): se enciende de nuevo. Si se corta apenas
      // encendido varias veces seguidas (micrófono ocupado, sin red), se detiene.
      this.fallos = Date.now() - this.inicio < 1500 ? this.fallos + 1 : 0;
      if (this.fallos > 6) { this.onError("La transcripción se detuvo. Vuelve a tocar Transcribir."); this.detener(); return; }
      setTimeout(() => { if (this.activo) this._encender(R); }, 250);
    };
    this.rec = rec; this.inicio = Date.now();
    try { rec.start(); } catch (e) { this.onError("No se pudo iniciar el micrófono: " + e.message); this.detener(); }
  }
}
