# Plataforma documental Absolute (SPA)

Vite + React + MSAL (`@azure/msal-browser` 5 / `@azure/msal-react` 5). Se publica en
`https://documentos.abscontrol.cl/plataforma/`.

```bash
cd app
npm install
npm run dev      # http://localhost:5173/plataforma/
npm run build    # genera app/dist
```

- Configuración de Entra ID: [`../config/auth.js`](../config/auth.js) (compartida con
  otras páginas del sitio). Guía de registro: [`../docs/REGISTRO-ENTRA-ID.md`](../docs/REGISTRO-ENTRA-ID.md).
- La sesión se guarda en `localStorage`, así que otras páginas del mismo origen con el
  mismo `clientId` pueden pedir tokens en silencio.
- La SPA expone `window.AbsoluteAuth` con `getAccount()`, `login()`, `logout()` y
  `getToken(scopes)` para módulos que se carguen dentro de ella.
- Despliegue: `.github/workflows/deploy-pages.yml`.

## App instalable (PWA)

- Manifest: `public/manifest.webmanifest` (id `/plataforma/`, alcance `/`, así el
  explorador `/sharepoint/` y el visor `/visor-pdf/` se abren dentro de la app).
- Íconos: `public/icons/` (generados con `python3 scripts/generar-iconos.py`).
  SUPUESTO: no hay logo oficial; se usa la "A" sobre el azul de la marca.
- Service worker: `../sw.js`, en la raíz del sitio para controlar todas las páginas.
  Al compilar, Vite genera `dist/precache.json` con los archivos con hash que el
  service worker guarda al instalarse.
- Sin conexión: el portal, el explorador y el visor abren desde la caché; los últimos
  30 documentos abiertos (`/drives/{id}/items/{id}/content` de Graph) se guardan solos y
  se listan en **Sin conexión**. Se borran al cerrar sesión.
- En desarrollo el service worker no se registra; añade `?sw=1` a la URL para probarlo.
- Navegación: barra inferior en pantallas de menos de 720 px, pestañas en escritorio.
