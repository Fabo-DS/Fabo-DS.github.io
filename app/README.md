# Plataforma documental Absolute (SPA)

Vite + React + MSAL (`@azure/msal-browser` 5 / `@azure/msal-react` 5). Se publica en
`https://fabo-ds.github.io/plataforma/`.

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
