import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { existsSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

// La SPA se publica en https://documentos.abscontrol.cl/plataforma/
const BASE = "/plataforma/";
const configDir = fileURLToPath(new URL("../config/", import.meta.url));
const serviceWorker = fileURLToPath(new URL("../sw.js", import.meta.url));

// En desarrollo, sirve /config/*.js (auth, marca, tema...) desde la raíz del repo
// (en producción esos archivos los publica directamente GitHub Pages).
function sharedAuthConfig() {
  return {
    name: "absolute-shared-auth-config",
    configureServer(server) {
      // En dev Vite reescribe el src con la base (/plataforma/config/auth.js).
      const serve = (req, res, next) => {
        const nombre = (req.url || "").split("?")[0].replace(/^\//, "");
        const archivo = configDir + nombre;
        if (!/^[\w-]+\.js$/.test(nombre) || !existsSync(archivo)) return next();
        res.setHeader("Content-Type", "text/javascript; charset=utf-8");
        res.end(readFileSync(archivo, "utf8"));
      };
      server.middlewares.use("/config", serve);
      server.middlewares.use(`${BASE}config`, serve);
      // El service worker vive en la raíz del repo (/sw.js) para controlar todo el sitio.
      server.middlewares.use("/sw.js", (_req, res) => {
        res.setHeader("Content-Type", "text/javascript; charset=utf-8");
        res.end(readFileSync(serviceWorker, "utf8"));
      });
    },
  };
}

// Genera dist/precache.json con los archivos compilados (con hash) del portal,
// para que el service worker los guarde al instalarse y la app abra sin conexión.
function precacheManifest() {
  return {
    name: "absolute-precache-manifest",
    apply: "build",
    generateBundle(_opts, bundle) {
      const archivos = Object.keys(bundle).filter(
        (f) => !f.endsWith(".map") && f !== "index.html"
      );
      this.emitFile({
        type: "asset",
        fileName: "precache.json",
        source: JSON.stringify(archivos.sort(), null, 2),
      });
    },
  };
}

export default defineConfig({
  base: BASE,
  plugins: [react(), sharedAuthConfig(), precacheManifest()],
  server: { port: 5173, strictPort: true },
  build: { chunkSizeWarningLimit: 700 },
});
