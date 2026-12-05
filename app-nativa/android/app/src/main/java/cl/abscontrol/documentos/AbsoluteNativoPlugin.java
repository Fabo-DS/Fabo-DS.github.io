package cl.abscontrol.documentos;

import android.content.ContentResolver;
import android.content.ContentValues;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Build;
import android.os.Environment;
import android.os.Handler;
import android.os.Looper;
import android.provider.MediaStore;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.widget.Toast;
import androidx.core.content.FileProvider;
import com.getcapacitor.JSObject;
import com.getcapacitor.Plugin;
import com.getcapacitor.PluginCall;
import com.getcapacitor.PluginMethod;
import com.getcapacitor.annotation.CapacitorPlugin;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.io.RandomAccessFile;
import java.util.UUID;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * Puente entre la plataforma web (https://documentos.abscontrol.cl) y Android.
 *
 * 1) PDF recibidos desde otras apps ("Abrir con", "Compartir"): se copian a la caché
 *    de la app y se abre el visor en /visor-pdf/?compartido=ID. El visor los lee por
 *    trozos con archivoCompartido() y leerTrozo() (ver /compartido/app-nativa.js).
 * 2) Descargas: el WebView no descarga enlaces blob:, así que la web manda el archivo
 *    por trozos (crearArchivo → agregarTrozo → terminarArchivo) y aquí se guarda en
 *    Descargas (Android 10+) o se ofrece compartir (Android 8 y 9).
 *
 * Desde JavaScript: Capacitor.nativePromise("AbsoluteNativo", "metodo", {...}).
 */
@CapacitorPlugin(name = "AbsoluteNativo")
public class AbsoluteNativoPlugin extends Plugin {

    private static final String CARPETA_COMPARTIDOS = "compartidos";
    private static final String CARPETA_DESCARGAS = "descargas";
    private static final int MAX_TROZO = 3 * 1024 * 1024;

    private final ExecutorService hilo = Executors.newSingleThreadExecutor();

    @Override
    public void load() {
        // La app se abrió desde "Abrir con" o "Compartir" (arranque en frío).
        Intent intent = getActivity().getIntent();
        if (recibirIntent(intent)) {
            // Que no se vuelva a abrir el mismo archivo si Android recrea la actividad.
            getActivity().setIntent(new Intent(Intent.ACTION_MAIN));
        }
    }

    @Override
    protected void handleOnNewIntent(Intent intent) {
        super.handleOnNewIntent(intent);
        recibirIntent(intent);
    }

    // ---------- PDF que llegan desde otras apps ----------

    private boolean recibirIntent(Intent intent) {
        if (intent == null || intent.getAction() == null) return false;
        Uri uri = null;
        String accion = intent.getAction();
        if (Intent.ACTION_VIEW.equals(accion)) {
            uri = intent.getData();
            // Un enlace https a la propia plataforma: se abre tal cual en el WebView.
            if (uri != null && "https".equals(uri.getScheme())) {
                abrirEnWebView(uri.toString());
                return true;
            }
        } else if (Intent.ACTION_SEND.equals(accion)) {
            uri = intent.getParcelableExtra(Intent.EXTRA_STREAM);
        }
        if (uri == null) return false;
        final Uri origen = uri;
        hilo.execute(() -> {
            try {
                String id = copiarCompartido(origen, intent.getType());
                abrirEnWebView(origenPlataforma() + "/visor-pdf/?compartido=" + id);
            } catch (Exception e) {
                avisar("No se pudo abrir el archivo: " + e.getMessage());
            }
        });
        return true;
    }

    private String copiarCompartido(Uri uri, String tipo) throws Exception {
        File carpeta = new File(getContext().getCacheDir(), CARPETA_COMPARTIDOS);
        if (!carpeta.exists()) carpeta.mkdirs();
        // Se conservan sólo los últimos archivos recibidos.
        File[] viejos = carpeta.listFiles();
        if (viejos != null && viejos.length > 6) {
            java.util.Arrays.sort(viejos, (a, b) -> Long.compare(a.lastModified(), b.lastModified()));
            for (int i = 0; i < viejos.length - 6; i++) viejos[i].delete();
        }
        String nombre = nombreDe(uri);
        if (nombre == null || nombre.isEmpty()) nombre = "documento.pdf";
        if (!nombre.toLowerCase().endsWith(".pdf") && (tipo == null || tipo.contains("pdf"))) nombre = nombre + ".pdf";
        String id = UUID.randomUUID().toString();
        File destino = new File(carpeta, id);
        try (InputStream in = getContext().getContentResolver().openInputStream(uri); OutputStream out = new FileOutputStream(destino)) {
            if (in == null) throw new Exception("archivo vacío");
            byte[] buf = new byte[64 * 1024];
            int n;
            while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
        }
        // Nombre original junto al archivo (id.nombre), para devolverlo al visor.
        try (OutputStream out = new FileOutputStream(new File(carpeta, id + ".nombre"))) {
            out.write(nombre.getBytes("UTF-8"));
        }
        return id;
    }

    private String nombreDe(Uri uri) {
        if (ContentResolver.SCHEME_FILE.equals(uri.getScheme())) return uri.getLastPathSegment();
        try (Cursor c = getContext().getContentResolver().query(uri, new String[] { OpenableColumns.DISPLAY_NAME }, null, null, null)) {
            if (c != null && c.moveToFirst()) return c.getString(0);
        } catch (Exception ignored) {}
        return uri.getLastPathSegment();
    }

    private File archivoCompartido(String id) {
        if (id == null || !id.matches("[0-9a-f-]{36}")) return null;
        File f = new File(new File(getContext().getCacheDir(), CARPETA_COMPARTIDOS), id);
        return f.exists() ? f : null;
    }

    @PluginMethod
    public void archivoCompartido(PluginCall call) {
        File f = archivoCompartido(call.getString("id"));
        if (f == null) {
            call.reject("El archivo compartido ya no está disponible. Vuelve a compartirlo.");
            return;
        }
        String nombre = "documento.pdf";
        File fn = new File(f.getParentFile(), f.getName() + ".nombre");
        try (InputStream in = new java.io.FileInputStream(fn)) {
            java.io.ByteArrayOutputStream b = new java.io.ByteArrayOutputStream();
            byte[] buf = new byte[1024];
            int n;
            while ((n = in.read(buf)) > 0) b.write(buf, 0, n);
            nombre = b.toString("UTF-8");
        } catch (Exception ignored) {}
        JSObject r = new JSObject();
        r.put("id", f.getName());
        r.put("nombre", nombre);
        r.put("tamano", f.length());
        call.resolve(r);
    }

    @PluginMethod
    public void leerTrozo(PluginCall call) {
        File f = archivoCompartido(call.getString("id"));
        if (f == null) {
            call.reject("El archivo compartido ya no está disponible.");
            return;
        }
        // Los números de JS llegan como Integer o Double: no usar call.getLong().
        Object d = call.getData().opt("desde");
        long desde = d instanceof Number ? ((Number) d).longValue() : 0L;
        int largo = Math.min(call.getInt("largo", MAX_TROZO), MAX_TROZO);
        hilo.execute(() -> {
            try (RandomAccessFile raf = new RandomAccessFile(f, "r")) {
                long resto = Math.max(0, raf.length() - desde);
                byte[] buf = new byte[(int) Math.min(largo, resto)];
                raf.seek(desde);
                raf.readFully(buf);
                JSObject r = new JSObject();
                r.put("datos", Base64.encodeToString(buf, Base64.NO_WRAP));
                r.put("fin", desde + buf.length >= raf.length());
                call.resolve(r);
            } catch (Exception e) {
                call.reject("No se pudo leer el archivo: " + e.getMessage());
            }
        });
    }

    // ---------- Descargas (blob: → Descargas) ----------

    private File archivoDescarga(String id) {
        if (id == null || !id.matches("[0-9a-f-]{36}")) return null;
        File carpeta = new File(getContext().getCacheDir(), CARPETA_DESCARGAS);
        if (!carpeta.exists()) carpeta.mkdirs();
        return new File(carpeta, id);
    }

    @PluginMethod
    public void crearArchivo(PluginCall call) {
        File carpeta = new File(getContext().getCacheDir(), CARPETA_DESCARGAS);
        File[] viejos = carpeta.listFiles();
        if (viejos != null) for (File v : viejos) if (System.currentTimeMillis() - v.lastModified() > 3600_000L) v.delete();
        String id = UUID.randomUUID().toString();
        archivoDescarga(id);
        JSObject r = new JSObject();
        r.put("id", id);
        call.resolve(r);
    }

    @PluginMethod
    public void agregarTrozo(PluginCall call) {
        File f = archivoDescarga(call.getString("id"));
        String datos = call.getString("datos", "");
        if (f == null) {
            call.reject("Descarga desconocida");
            return;
        }
        hilo.execute(() -> {
            try (OutputStream out = new FileOutputStream(f, true)) {
                out.write(Base64.decode(datos, Base64.DEFAULT));
                call.resolve();
            } catch (Exception e) {
                call.reject("No se pudo guardar: " + e.getMessage());
            }
        });
    }

    @PluginMethod
    public void terminarArchivo(PluginCall call) {
        File f = archivoDescarga(call.getString("id"));
        String nombre = limpiarNombre(call.getString("nombre", "archivo"));
        String tipo = call.getString("tipo", "application/octet-stream");
        if (f == null || !f.exists()) {
            call.reject("Descarga desconocida");
            return;
        }
        hilo.execute(() -> {
            try {
                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                    ContentValues v = new ContentValues();
                    v.put(MediaStore.MediaColumns.DISPLAY_NAME, nombre);
                    v.put(MediaStore.MediaColumns.MIME_TYPE, tipo);
                    v.put(MediaStore.MediaColumns.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS);
                    ContentResolver cr = getContext().getContentResolver();
                    Uri destino = cr.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
                    if (destino == null) throw new Exception("sin acceso a Descargas");
                    try (InputStream in = new java.io.FileInputStream(f); OutputStream out = cr.openOutputStream(destino)) {
                        byte[] buf = new byte[64 * 1024];
                        int n;
                        while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
                    }
                    f.delete();
                    avisar("Guardado en Descargas: " + nombre);
                } else {
                    // Android 8 y 9: sin permiso de almacenamiento se ofrece compartir/guardar.
                    File conNombre = new File(f.getParentFile(), nombre);
                    f.renameTo(conNombre);
                    compartir(conNombre, tipo);
                }
                JSObject r = new JSObject();
                r.put("ok", true);
                call.resolve(r);
            } catch (Exception e) {
                call.reject("No se pudo guardar el archivo: " + e.getMessage());
            }
        });
    }

    private void compartir(File f, String tipo) {
        Uri uri = FileProvider.getUriForFile(getContext(), getContext().getPackageName() + ".fileprovider", f);
        Intent enviar = new Intent(Intent.ACTION_SEND);
        enviar.setType(tipo);
        enviar.putExtra(Intent.EXTRA_STREAM, uri);
        enviar.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        Intent selector = Intent.createChooser(enviar, f.getName());
        selector.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK);
        getContext().startActivity(selector);
    }

    private static String limpiarNombre(String n) {
        String s = n.replaceAll("[\\\\/:*?\"<>|\\p{Cntrl}]", "_").trim();
        return s.isEmpty() ? "archivo" : s;
    }

    // ---------- Utilidades ----------

    /** https://documentos.abscontrol.cl (sale de server.url en capacitor.config.json). */
    private String origenPlataforma() {
        Uri u = Uri.parse(getBridge().getServerUrl() != null ? getBridge().getServerUrl() : getBridge().getAppUrl());
        return u.getScheme() + "://" + u.getAuthority();
    }

    private void abrirEnWebView(String url) {
        new Handler(Looper.getMainLooper()).post(() -> getBridge().getWebView().loadUrl(url));
    }

    private void avisar(String texto) {
        new Handler(Looper.getMainLooper()).post(() -> Toast.makeText(getContext(), texto, Toast.LENGTH_LONG).show());
    }
}
