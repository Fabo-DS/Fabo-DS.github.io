import SwiftUI
import UIKit
import Capacitor

/// Vista principal: el WebView de Capacitor que carga https://documentos.abscontrol.cl
/// (server.url en capacitor.config.json). Lo publicado en GitHub Pages llega solo a la app.
public struct CapacitorView: UIViewControllerRepresentable {
    public func makeUIViewController(context: Context) -> CAPBridgeViewController {
        AbsoluteViewController()
    }

    public func updateUIViewController(_ vc: CAPBridgeViewController, context: Context) {}
}

/// Registra el plugin propio de la app (vive en este archivo para no tocar el proyecto de Xcode).
class AbsoluteViewController: CAPBridgeViewController {
    override func capacitorDidLoad() {
        bridge?.registerPluginInstance(AbsoluteNativoPlugin())
    }
}

/// Puente entre la plataforma web y iOS (mismo contrato que AbsoluteNativoPlugin.java en Android).
///
/// 1) PDF recibidos con "Abrir en Absolute" / hoja de Compartir: iOS entrega un archivo
///    (Info.plist declara CFBundleDocumentTypes com.adobe.pdf). Se copia a la carpeta temporal
///    y se abre /visor-pdf/?compartido=ID, que lo lee por trozos (archivoCompartido, leerTrozo).
/// 2) Descargas: WKWebView no descarga enlaces blob:, así que la web manda el archivo por
///    trozos (crearArchivo → agregarTrozo → terminarArchivo) y aquí se abre la hoja de
///    Compartir, con "Guardar en Archivos".
@objc(AbsoluteNativoPlugin)
public class AbsoluteNativoPlugin: CAPPlugin, CAPBridgedPlugin {
    public let identifier = "AbsoluteNativoPlugin"
    public let jsName = "AbsoluteNativo"
    public let pluginMethods: [CAPPluginMethod] = [
        CAPPluginMethod(name: "archivoCompartido", returnType: CAPPluginReturnPromise),
        CAPPluginMethod(name: "leerTrozo", returnType: CAPPluginReturnPromise),
        CAPPluginMethod(name: "crearArchivo", returnType: CAPPluginReturnPromise),
        CAPPluginMethod(name: "agregarTrozo", returnType: CAPPluginReturnPromise),
        CAPPluginMethod(name: "terminarArchivo", returnType: CAPPluginReturnPromise)
    ]

    private let maxTrozo = 3 * 1024 * 1024
    private let cola = DispatchQueue(label: "cl.abscontrol.documentos.archivos")
    private var ultimoAbierto: URL?

    private var carpetaCompartidos: URL { carpeta("compartidos") }
    private var carpetaDescargas: URL { carpeta("descargas") }

    private func carpeta(_ nombre: String) -> URL {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent(nombre, isDirectory: true)
        try? FileManager.default.createDirectory(at: url, withIntermediateDirectories: true)
        return url
    }

    override public func load() {
        NotificationCenter.default.addObserver(self, selector: #selector(abrirURL(_:)), name: .capacitorOpenURL, object: nil)
        // Arranque en frío: la URL pudo llegar antes de registrar el observador.
        if let url = SceneDelegateProxy.shared.lastURL, url.isFileURL {
            recibir(url)
        }
    }

    @objc private func abrirURL(_ aviso: Notification) {
        guard let datos = aviso.object as? [String: Any], let url = datos["url"] as? URL, url.isFileURL else { return }
        recibir(url)
    }

    // ---------- PDF que llegan desde otras apps ----------

    private func recibir(_ url: URL) {
        if ultimoAbierto == url { return }
        ultimoAbierto = url
        cola.async {
            let acceso = url.startAccessingSecurityScopedResource()
            defer { if acceso { url.stopAccessingSecurityScopedResource() } }
            do {
                self.limpiarViejos()
                let id = UUID().uuidString.lowercased()
                let destino = self.carpetaCompartidos.appendingPathComponent(id)
                try FileManager.default.copyItem(at: url, to: destino)
                try url.lastPathComponent.write(to: destino.appendingPathExtension("nombre"), atomically: true, encoding: .utf8)
                // Lo que iOS dejó en Documents/Inbox ya no hace falta.
                if url.path.contains("/Inbox/") { try? FileManager.default.removeItem(at: url) }
                DispatchQueue.main.async { self.abrirVisor(id) }
            } catch {
                CAPLog.print("AbsoluteNativo: no se pudo copiar \(url): \(error)")
            }
        }
    }

    private func limpiarViejos() {
        let fm = FileManager.default
        guard let archivos = try? fm.contentsOfDirectory(at: carpetaCompartidos, includingPropertiesForKeys: [.contentModificationDateKey]) else { return }
        let fecha = { (u: URL) in (try? u.resourceValues(forKeys: [.contentModificationDateKey]).contentModificationDate) ?? .distantPast }
        let ordenados = archivos.sorted { fecha($0) < fecha($1) }
        if ordenados.count > 12 { ordenados.prefix(ordenados.count - 12).forEach { try? fm.removeItem(at: $0) } }
    }

    private func abrirVisor(_ id: String) {
        guard let bridge = bridge, let webView = bridge.webView else { return }
        let base = bridge.config.serverURL
        var partes = URLComponents()
        partes.scheme = base.scheme
        partes.host = base.host
        partes.port = base.port
        partes.path = "/visor-pdf/"
        partes.queryItems = [URLQueryItem(name: "compartido", value: id)]
        if let url = partes.url { webView.load(URLRequest(url: url)) }
    }

    private func archivo(_ id: String?, en carpeta: URL) -> URL? {
        guard let id = id, id.range(of: "^[0-9a-f-]{36}$", options: .regularExpression) != nil else { return nil }
        return carpeta.appendingPathComponent(id)
    }

    @objc func archivoCompartido(_ call: CAPPluginCall) {
        guard let url = archivo(call.getString("id"), en: carpetaCompartidos), FileManager.default.fileExists(atPath: url.path) else {
            return call.reject("El archivo compartido ya no está disponible. Vuelve a compartirlo.")
        }
        let nombre = (try? String(contentsOf: url.appendingPathExtension("nombre"), encoding: .utf8)) ?? "documento.pdf"
        let tamano = (try? FileManager.default.attributesOfItem(atPath: url.path)[.size] as? NSNumber)?.intValue ?? 0
        call.resolve(["id": url.lastPathComponent, "nombre": nombre, "tamano": tamano])
    }

    @objc func leerTrozo(_ call: CAPPluginCall) {
        guard let url = archivo(call.getString("id"), en: carpetaCompartidos) else {
            return call.reject("El archivo compartido ya no está disponible.")
        }
        let desde = UInt64(max(0, call.getDouble("desde") ?? 0))
        let largo = min(call.getInt("largo") ?? maxTrozo, maxTrozo)
        cola.async {
            do {
                let h = try FileHandle(forReadingFrom: url)
                defer { try? h.close() }
                let total = try h.seekToEnd()
                try h.seek(toOffset: desde)
                let datos = try h.read(upToCount: largo) ?? Data()
                call.resolve(["datos": datos.base64EncodedString(), "fin": desde + UInt64(datos.count) >= total])
            } catch {
                call.reject("No se pudo leer el archivo: \(error.localizedDescription)")
            }
        }
    }

    // ---------- Descargas (blob: → hoja de Compartir / Guardar en Archivos) ----------

    @objc func crearArchivo(_ call: CAPPluginCall) {
        let id = UUID().uuidString.lowercased()
        FileManager.default.createFile(atPath: carpetaDescargas.appendingPathComponent(id).path, contents: nil)
        call.resolve(["id": id])
    }

    @objc func agregarTrozo(_ call: CAPPluginCall) {
        guard let url = archivo(call.getString("id"), en: carpetaDescargas),
              let datos = Data(base64Encoded: call.getString("datos") ?? "") else {
            return call.reject("Descarga desconocida")
        }
        cola.async {
            do {
                let h = try FileHandle(forWritingTo: url)
                defer { try? h.close() }
                try h.seekToEnd()
                try h.write(contentsOf: datos)
                call.resolve()
            } catch {
                call.reject("No se pudo guardar: \(error.localizedDescription)")
            }
        }
    }

    @objc func terminarArchivo(_ call: CAPPluginCall) {
        guard let url = archivo(call.getString("id"), en: carpetaDescargas), FileManager.default.fileExists(atPath: url.path) else {
            return call.reject("Descarga desconocida")
        }
        var nombre = (call.getString("nombre") ?? "archivo").replacingOccurrences(of: "/", with: "_")
        if nombre.isEmpty { nombre = "archivo" }
        let carpetaFinal = carpetaDescargas.appendingPathComponent(url.lastPathComponent + "-f", isDirectory: true)
        let final = carpetaFinal.appendingPathComponent(nombre)
        do {
            try FileManager.default.createDirectory(at: carpetaFinal, withIntermediateDirectories: true)
            try? FileManager.default.removeItem(at: final)
            try FileManager.default.moveItem(at: url, to: final)
        } catch {
            return call.reject("No se pudo preparar el archivo: \(error.localizedDescription)")
        }
        DispatchQueue.main.async {
            guard let vc = self.bridge?.viewController else { return call.reject("Sin vista") }
            let hoja = UIActivityViewController(activityItems: [final], applicationActivities: nil)
            // En iPad la hoja se muestra como globo: necesita un punto de anclaje.
            hoja.popoverPresentationController?.sourceView = vc.view
            hoja.popoverPresentationController?.sourceRect = CGRect(x: vc.view.bounds.midX, y: vc.view.bounds.maxY - 40, width: 1, height: 1)
            hoja.completionWithItemsHandler = { _, _, _, _ in try? FileManager.default.removeItem(at: carpetaFinal) }
            vc.present(hoja, animated: true)
            call.resolve(["ok": true])
        }
    }
}
