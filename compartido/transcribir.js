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

// Fuentes de audio. "mic" = micrófono (en todas partes). En Chrome/Edge de PC además se puede transcribir
// el audio de una reunión de Teams compartiendo la pestaña de Teams (o la pantalla con el audio del
// sistema): Chrome 139+ acepta una pista de audio en SpeechRecognition.start(pista).
//   "sistema" = todo lo que suena en el notebook (pantalla completa + "Compartir audio del sistema"; Windows),
//   "reunion" = sólo la pestaña de Teams; "ambos" = reunión o notebook + mi micrófono (mezclados).
// Además se puede elegir el dispositivo de entrada (micId): un micrófono externo o una entrada que
// devuelve la salida del notebook ("Mezcla estéreo"/Stereo Mix, CABLE Output de VB-Audio…).
export const FUENTES = {
  mic: "Micrófono",
  sistema: "Audio del notebook (todo lo que suena)",
  reunion: "Pestaña de Teams en el navegador",
  ambos: "Audio del notebook o Teams + mi micrófono",
};
// Entradas de audio del equipo (los nombres aparecen después de dar permiso al micrófono una vez).
export async function entradasAudio() {
  try {
    const ds = await navigator.mediaDevices.enumerateDevices();
    return ds.filter((d) => d.kind === "audioinput" && d.deviceId && d.deviceId !== "default" && d.deviceId !== "communications")
      .map((d, i) => ({ id: d.deviceId, nombre: d.label || `Entrada de audio ${i + 1}`, salida: /est[eé]reo|stereo mix|what u hear|loopback|cable output|voicemeeter|blackhole|monitor of/i.test(d.label || "") }));
  } catch { return []; }
}
const versionChromium = () => {
  const ua = navigator.userAgentData?.brands?.find((b) => /Chromium|Google Chrome|Microsoft Edge/.test(b.brand));
  if (ua) return +ua.version || 0;
  const m = /(?:Chrome|Edg)\/(\d+)/.exec(navigator.userAgent || "");
  return m ? +m[1] : 0;
};
export function fuentesDisponibles() {
  if (typeof window === "undefined" || vozNativa() || !Rec()) return ["mic"];
  const movil = navigator.userAgentData?.mobile ?? /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent || "");
  if (movil || !navigator.mediaDevices?.getDisplayMedia || versionChromium() < 139) return ["mic"];
  return ["mic", "sistema", "reunion", "ambos"];
}

const ERRORES = {
  "not-allowed": "No hay permiso para usar el micrófono. Actívalo en el candado de la barra de direcciones y vuelve a intentarlo.",
  "service-not-allowed": "El navegador no permite el reconocimiento de voz en esta página.",
  "audio-capture": "No se encontró un micrófono en este equipo.",
  network: "Sin conexión con el servicio de reconocimiento de voz. La transcripción necesita internet.",
  "language-not-supported": "El navegador no reconoce voz en español.",
};

export class Transcriptor {
  constructor({ idioma = "es-CL", fuente = "mic", micId = "", onParcial = () => {}, onFinal = () => {}, onEstado = () => {}, onError = () => {} } = {}) {
    Object.assign(this, { idioma, fuente, micId, onParcial, onFinal, onEstado, onError });
    this.activo = false; this.rec = null; this.fallos = 0;
  }

  iniciar() {
    if (vozNativa()) return this._iniciarNativo();
    const R = Rec();
    if (!R) { this.onError("Este navegador no puede transcribir. Abre la nota en Chrome o Edge (en el celular, en Chrome)."); return false; }
    if (this.activo) return true;
    if (this.fuente !== "mic" && fuentesDisponibles().includes(this.fuente)) { this._iniciarCaptura(R); return true; }
    if (this.micId && fuentesDisponibles().length > 1) { this._iniciarEntrada(R); return true; }
    this.activo = true; this.fallos = 0; this.pista = null;
    this._encender(R);
    this.onEstado(true);
    return true;
  }

  detener() {
    if (!this.activo) return;
    this.activo = false;
    if (this.nativo) window.Capacitor.nativePromise("VozNativa", "detener", {}).catch(() => {});
    try { this.rec?.stop(); } catch { /* ya detenido */ }
    this._soltarCaptura();
    this.onParcial("");
    this.onEstado(false);
  }

  // Audio de la reunión: la persona elige en Chrome la pestaña de Teams (o la pantalla) y marca
  // "Compartir audio". Sólo se usa el audio (el video se descarta al tiro); no se graba nada.
  // Micrófono elegido (o entrada que devuelve la salida del notebook).
  _pedirMic() {
    const extra = this.micId ? { deviceId: { exact: this.micId } } : {};
    // Una entrada que devuelve la salida del notebook se usa tal cual (sin cancelar eco ni ruido).
    const limpio = !this.micSalida;
    return navigator.mediaDevices.getUserMedia({ audio: { ...extra, echoCancellation: limpio, noiseSuppression: limpio, autoGainControl: limpio } });
  }
  async _iniciarEntrada(R) {
    this.activo = true; this.fallos = 0; this.onEstado(true);
    let mic;
    try { mic = await this._pedirMic(); }
    catch (e) {
      this.onError(e?.name === "OverconstrainedError" || e?.name === "NotFoundError"
        ? "No se encontró la entrada de audio elegida. Elige otra en \"Entrada\"."
        : "No hay permiso para usar el micrófono. Actívalo en el candado de la barra de direcciones.");
      this.activo = false; this.onEstado(false); return;
    }
    this.pistas = mic.getAudioTracks();
    if (!this.activo) { this._soltarCaptura(); return; }
    this.pista = this.pistas[0];
    this._encender(R);
  }

  async _iniciarCaptura(R) {
    this.activo = true; this.fallos = 0; this.onEstado(true);
    const md = navigator.mediaDevices;
    let pantalla;
    try {
      pantalla = await md.getDisplayMedia({
        // "sistema": Chrome abre directo en Pantalla completa, donde está "Compartir audio del sistema".
        video: this.fuente === "sistema" ? { displaySurface: "monitor" } : this.fuente === "reunion" ? { displaySurface: "browser" } : true,
        audio: { echoCancellation: false, noiseSuppression: false, autoGainControl: false, suppressLocalAudioPlayback: false },
        systemAudio: "include", selfBrowserSurface: "exclude", surfaceSwitching: "include",
      });
    } catch {
      this.onError(this.fuente === "reunion" ? "No se compartió el audio de la reunión. Vuelve a tocar Empezar y elige la pestaña de Teams."
        : "No se compartió el audio. Vuelve a tocar Empezar, elige la pantalla completa y activa \"Compartir audio del sistema\".");
      this.activo = false; this.onEstado(false); return;
    }
    const audio = pantalla.getAudioTracks()[0];
    pantalla.getVideoTracks().forEach((t) => t.stop());
    if (!audio) {
      this.onError("No llegó audio. Al compartir, activa \"Compartir audio de la pestaña\" (o \"Compartir audio del sistema\" si eliges la pantalla completa).");
      this.activo = false; this.onEstado(false); return;
    }
    this.pistas = [audio];
    audio.addEventListener("ended", () => {
      if (!this.activo) return;
      this.onError("Se dejó de compartir el audio de la reunión: la transcripción se detuvo.");
      this.detener();
    });
    let pista = audio;
    if (this.fuente === "ambos") {
      try {
        const mic = await this._pedirMic();
        this.pistas.push(...mic.getAudioTracks());
        const ctx = (this.ctx = new AudioContext());
        const dest = ctx.createMediaStreamDestination();
        ctx.createMediaStreamSource(new MediaStream([audio])).connect(dest);
        ctx.createMediaStreamSource(mic).connect(dest);
        pista = dest.stream.getAudioTracks()[0];
      } catch {
        this.onError("No hay permiso para el micrófono: se transcribe sólo el audio de la reunión.");
      }
    }
    if (!this.activo) { this._soltarCaptura(); return; }
    this.pista = pista;
    this._encender(R);
  }
  _soltarCaptura() {
    for (const t of this.pistas || []) { try { t.stop(); } catch { /* ya detenida */ } }
    this.pistas = []; this.pista = null;
    if (this.ctx) { this.ctx.close().catch(() => {}); this.ctx = null; }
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
    try { if (this.pista) rec.start(this.pista); else rec.start(); }
    catch (e) {
      // El anterior aún no termina de cerrarse: se reintenta en un momento.
      this.fallos++;
      if (this.fallos > 20) { this.onError("No se pudo iniciar el micrófono: " + e.message); this.detener(); return; }
      setTimeout(() => { if (this.activo) this._encender(R); }, 300);
    }
  }
}
