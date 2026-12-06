package cl.abscontrol.documentos;

import android.Manifest;
import android.content.Intent;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.speech.RecognitionListener;
import android.speech.RecognizerIntent;
import android.speech.SpeechRecognizer;
import com.getcapacitor.JSObject;
import com.getcapacitor.PermissionState;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import com.getcapacitor.annotation.Permission;
import com.getcapacitor.annotation.PermissionCallback;
import java.util.ArrayList;

/**
 * Transcripción de reuniones en la app (las Notas de Gestión documental).
 *
 * El WebView de Android no trae el reconocimiento de voz del navegador (Web Speech API), así que
 * la app usa el reconocedor de Android. Reconoce frase por frase y se vuelve a encender solo hasta
 * que la web llama a detener(): así se transcribe una reunión completa. No guarda audio.
 *
 * Desde JavaScript (ver /compartido/transcribir.js):
 *   Capacitor.nativePromise("VozNativa", "disponible")            → { disponible }
 *   Capacitor.nativePromise("VozNativa", "iniciar", { idioma })   pide el micrófono la primera vez
 *   Capacitor.nativePromise("VozNativa", "detener")
 *   Capacitor.addListener("VozNativa", "voz", (e) => …)
 *     e.tipo = "parcial" | "final" (con e.texto), "estado" (e.activo), "error" (e.codigo, e.mensaje)
 */
@CapacitorPlugin(name = "VozNativa", permissions = { @Permission(alias = "microfono", strings = { Manifest.permission.RECORD_AUDIO }) })
public class VozNativaPlugin extends Plugin {

    private static final String EVENTO = "voz";
    private final Handler main = new Handler(Looper.getMainLooper());
    private SpeechRecognizer rec;
    private boolean activo = false;
    private String idioma = "es-CL";
    private String parcial = "";
    private int fallos = 0;
    private long inicio = 0;

    @PluginMethod
    public void disponible(PluginCall call) {
        JSObject r = new JSObject();
        r.put("disponible", SpeechRecognizer.isRecognitionAvailable(getContext()));
        call.resolve(r);
    }

    @PluginMethod
    public void iniciar(PluginCall call) {
        idioma = call.getString("idioma", "es-CL");
        if (!SpeechRecognizer.isRecognitionAvailable(getContext())) {
            call.reject("Este teléfono no tiene reconocimiento de voz. Instala o activa la app Google.", "no-disponible");
            return;
        }
        if (getPermissionState("microfono") != PermissionState.GRANTED) {
            requestPermissionForAlias("microfono", call, "permisoMicrofono");
            return;
        }
        arrancar(call);
    }

    @PermissionCallback
    private void permisoMicrofono(PluginCall call) {
        if (getPermissionState("microfono") == PermissionState.GRANTED) arrancar(call);
        else call.reject("No hay permiso para usar el micrófono. Actívalo en Ajustes > Apps > Absolute > Permisos.", "not-allowed");
    }

    @PluginMethod
    public void detener(PluginCall call) {
        main.post(() -> {
            activo = false;
            main.removeCallbacksAndMessages(null);
            if (rec != null) {
                try { rec.stopListening(); } catch (Exception ignored) {}
            }
            // La frase en curso llega en onResults; si no llega en un momento, se guarda lo parcial.
            main.postDelayed(this::cerrar, 1500);
            estado(false);
        });
        call.resolve();
    }

    @Override
    protected void handleOnDestroy() {
        activo = false;
        main.post(this::cerrar);
    }

    private void arrancar(PluginCall call) {
        main.post(() -> {
            main.removeCallbacksAndMessages(null);
            activo = true;
            fallos = 0;
            escuchar();
            estado(true);
        });
        call.resolve();
    }

    private void cerrar() {
        enviarParcialComoFinal();
        if (rec != null) {
            try { rec.destroy(); } catch (Exception ignored) {}
            rec = null;
        }
    }

    private void escuchar() {
        if (!activo) return;
        if (rec == null) {
            rec = SpeechRecognizer.createSpeechRecognizer(getContext());
            rec.setRecognitionListener(new Oyente());
        }
        Intent i = new Intent(RecognizerIntent.ACTION_RECOGNIZE_SPEECH);
        i.putExtra(RecognizerIntent.EXTRA_LANGUAGE_MODEL, RecognizerIntent.LANGUAGE_MODEL_FREE_FORM);
        i.putExtra(RecognizerIntent.EXTRA_LANGUAGE, idioma);
        i.putExtra(RecognizerIntent.EXTRA_PARTIAL_RESULTS, true);
        i.putExtra(RecognizerIntent.EXTRA_MAX_RESULTS, 1);
        i.putExtra(RecognizerIntent.EXTRA_CALLING_PACKAGE, getContext().getPackageName());
        // Pausas largas entre frases sin cortar (algunos teléfonos lo ignoran: igual se vuelve a encender).
        i.putExtra(RecognizerIntent.EXTRA_SPEECH_INPUT_COMPLETE_SILENCE_LENGTH_MILLIS, 4000);
        i.putExtra(RecognizerIntent.EXTRA_SPEECH_INPUT_POSSIBLY_COMPLETE_SILENCE_LENGTH_MILLIS, 3000);
        parcial = "";
        inicio = System.currentTimeMillis();
        try {
            rec.startListening(i);
        } catch (Exception e) {
            reencender(true);
        }
    }

    /** Vuelve a escuchar; si falla muy seguido (micrófono ocupado, sin red), espera más y al final se detiene. */
    private void reencender(boolean fallo) {
        if (!activo) return;
        fallos = fallo ? fallos + 1 : 0;
        if (fallos > 20) {
            error("detenida", "La transcripción se detuvo (sin red o el micrófono está ocupado). Vuelve a tocar Transcribir.");
            activo = false;
            cerrar();
            estado(false);
            return;
        }
        if (fallo && fallos % 4 == 0 && rec != null) {
            // Un reconocedor que quedó trabado se crea de nuevo.
            try { rec.destroy(); } catch (Exception ignored) {}
            rec = null;
        }
        main.postDelayed(this::escuchar, fallo ? Math.min(2000, 150L * fallos) : 50);
    }

    private void enviarParcialComoFinal() {
        if (!parcial.isEmpty()) {
            texto("final", parcial);
            parcial = "";
        }
    }

    private void texto(String tipo, String s) {
        JSObject e = new JSObject();
        e.put("tipo", tipo);
        e.put("texto", s);
        notifyListeners(EVENTO, e);
    }

    private void estado(boolean on) {
        JSObject e = new JSObject();
        e.put("tipo", "estado");
        e.put("activo", on);
        notifyListeners(EVENTO, e);
    }

    private void error(String codigo, String mensaje) {
        JSObject e = new JSObject();
        e.put("tipo", "error");
        e.put("codigo", codigo);
        e.put("mensaje", mensaje);
        notifyListeners(EVENTO, e);
    }

    private static String primero(Bundle b) {
        if (b == null) return "";
        ArrayList<String> m = b.getStringArrayList(SpeechRecognizer.RESULTS_RECOGNITION);
        return m != null && !m.isEmpty() && m.get(0) != null ? m.get(0).trim() : "";
    }

    private class Oyente implements RecognitionListener {
        @Override public void onReadyForSpeech(Bundle params) {}
        @Override public void onBeginningOfSpeech() {}
        @Override public void onRmsChanged(float rmsdB) {}
        @Override public void onBufferReceived(byte[] buffer) {}
        @Override public void onEndOfSpeech() {}
        @Override public void onEvent(int eventType, Bundle params) {}

        @Override
        public void onPartialResults(Bundle b) {
            String s = primero(b);
            if (s.isEmpty() || s.equals(parcial)) return;
            parcial = s;
            texto("parcial", s);
        }

        @Override
        public void onResults(Bundle b) {
            String s = primero(b);
            parcial = "";
            if (!s.isEmpty()) texto("final", s);
            reencender(false);
        }

        @Override
        public void onError(int codigo) {
            enviarParcialComoFinal();
            if (codigo == SpeechRecognizer.ERROR_INSUFFICIENT_PERMISSIONS) {
                error("not-allowed", "No hay permiso para usar el micrófono. Actívalo en Ajustes > Apps > Absolute > Permisos.");
                activo = false;
                cerrar();
                estado(false);
                return;
            }
            // Silencio o frase sin reconocer: es normal en una reunión, se sigue escuchando.
            boolean normal = codigo == SpeechRecognizer.ERROR_NO_MATCH || codigo == SpeechRecognizer.ERROR_SPEECH_TIMEOUT;
            boolean rapido = System.currentTimeMillis() - inicio < 1500;
            reencender(!normal || rapido);
        }
    }
}
