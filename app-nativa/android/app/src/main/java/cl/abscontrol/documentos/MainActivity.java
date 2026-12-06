package cl.abscontrol.documentos;

import android.net.Uri;
import android.os.Bundle;
import android.webkit.CookieManager;
import android.webkit.WebBackForwardList;
import android.webkit.WebView;
import androidx.activity.EdgeToEdge;
import androidx.activity.OnBackPressedCallback;
import com.getcapacitor.BridgeActivity;

/**
 * App "Absolute": un WebView a pantalla completa que carga https://documentos.abscontrol.cl
 * (server.url en capacitor.config.json). Lo publicado en GitHub Pages llega solo a la app.
 */
public class MainActivity extends BridgeActivity {

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        // Los plugins propios de la app se registran antes de crear el puente.
        registerPlugin(AbsoluteNativoPlugin.class);
        registerPlugin(VozNativaPlugin.class);
        super.onCreate(savedInstanceState);
        EdgeToEdge.enable(this);

        WebView webView = getBridge().getWebView();
        // MSAL renueva la sesión de Microsoft 365 en un iframe oculto de login.microsoftonline.com:
        // necesita sus cookies (en el WebView de Android vienen apagadas por defecto).
        CookieManager.getInstance().setAcceptCookie(true);
        CookieManager.getInstance().setAcceptThirdPartyCookies(webView, true);

        // Botón Atrás: vuelve en el historial de la plataforma (el explorador usa ese historial
        // para subir de carpeta) saltándose las páginas del inicio de sesión de Microsoft.
        getOnBackPressedDispatcher().addCallback(this, new OnBackPressedCallback(true) {
            @Override
            public void handleOnBackPressed() {
                int pasos = pasosAtras(webView);
                if (pasos < 0) webView.goBackOrForward(pasos);
                else moveTaskToBack(true);
            }
        });
    }

    /** Cuántas entradas retroceder hasta una página de la plataforma (0 = no hay). */
    private int pasosAtras(WebView webView) {
        WebBackForwardList lista = webView.copyBackForwardList();
        String host = Uri.parse(getBridge().getServerUrl() != null ? getBridge().getServerUrl() : getBridge().getAppUrl()).getHost();
        for (int i = lista.getCurrentIndex() - 1; i >= 0; i--) {
            String url = lista.getItemAtIndex(i).getUrl();
            Uri u = Uri.parse(url);
            if (host != null && host.equalsIgnoreCase(u.getHost())) return i - lista.getCurrentIndex();
        }
        return 0;
    }

    @Override
    public void onPause() {
        super.onPause();
        // Que la sesión y lo guardado no se pierdan si Android cierra la app.
        CookieManager.getInstance().flush();
    }
}
