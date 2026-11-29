import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

// La SPA se publica en https://fabo-ds.github.io/plataforma/
const BASE = "/plataforma/";
const sharedConfig = fileURLToPath(new URL("../config/auth.js", import.meta.url));

// En desarrollo, sirve /config/auth.js desde la raíz del repo (en producción
// ese archivo lo publica directamente GitHub Pages).
function sharedAuthConfig() {
  return {
    name: "absolute-shared-auth-config",
    configureServer(server) {
      // En dev Vite reescribe el src con la base (/plataforma/config/auth.js).
      const serve = (_req, res) => {
        res.setHeader("Content-Type", "text/javascript; charset=utf-8");
        res.end(readFileSync(sharedConfig, "utf8"));
      };
      server.middlewares.use("/config/auth.js", serve);
      server.middlewares.use(`${BASE}config/auth.js`, serve);
    },
  };
}

export default defineConfig({
  base: BASE,
  plugins: [react(), sharedAuthConfig()],
  server: { port: 5173, strictPort: true },
  build: { chunkSizeWarningLimit: 700 },
});
