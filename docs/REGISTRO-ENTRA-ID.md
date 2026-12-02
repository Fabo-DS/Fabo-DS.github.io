# Registrar la plataforma en Microsoft Entra ID

Guía para que la plataforma documental (`https://documentos.abscontrol.cl/plataforma/`) pueda
iniciar sesión con cuentas de Microsoft 365 de Absolute y leer SharePoint mediante
Microsoft Graph. Se hace **una sola vez** y requiere una cuenta con rol
*Application Developer* (o superior) en el tenant; el consentimiento de administrador
requiere *Cloud Application Administrator* o *Global Administrator*.

> El Client ID y el Tenant ID **no son secretos**. Esta app es una SPA (cliente
> público): **no** se crea ni se usa ningún *client secret* ni certificado.

## 1. Crear el registro

1. Entra en <https://entra.microsoft.com> con una cuenta de la organización.
2. Ve a **Entra ID → App registrations → New registration**.
3. Rellena:
   - **Name:** `Absolute Plataforma Documental`
   - **Supported account types:** *Accounts in this organizational directory only (Single tenant)*.
   - **Redirect URI:** plataforma **Single-page application (SPA)** con
     `https://documentos.abscontrol.cl/plataforma/`
4. Pulsa **Register**.
5. En la página **Overview** copia:
   - **Application (client) ID** → `clientId`
   - **Directory (tenant) ID** → `tenantId`

## 2. Añadir el resto de redirect URIs

En **Authentication → Single-page application → Add URI** añade (todas tipo SPA):

| URI | Para qué |
| --- | --- |
| `https://documentos.abscontrol.cl/plataforma/` | Plataforma publicada (ya añadida) |
| `https://documentos.abscontrol.cl/sharepoint/explorador.html` | Explorador de biblioteca SharePoint |
| `https://documentos.abscontrol.cl/visor-pdf/` | Visor PDF con comentarios |
| `https://documentos.abscontrol.cl/control-documental/` | Control documental |
| `http://localhost:5173/plataforma/` | Desarrollo local (`npm run dev`) |

> Dominio: el sitio se publica en `documentos.abscontrol.cl` (CNAME en Cloudflare, solo DNS, hacia `fabo-ds.github.io`; dominio personalizado en GitHub Pages). Las direcciones antiguas `https://fabo-ds.github.io/...` siguen registradas en Entra por compatibilidad; GitHub redirige ese dominio al nuevo.

En la misma página:
- **Front-channel logout URL:** déjala vacía.
- **Implicit grant and hybrid flows:** deja **sin marcar** *Access tokens* e *ID tokens*
  (MSAL usa *Authorization Code + PKCE*).
- **Allow public client flows:** *No*.

> Las URIs deben coincidir **exactamente** (incluida la barra final). Si otro módulo
> tiene su propia página e inicia sesión desde ella, añade aquí también su URL.

## 3. Permisos de Microsoft Graph

En **API permissions → Add a permission → Microsoft Graph → Delegated permissions**:

| Permiso | Uso | ¿Admin consent? |
| --- | --- | --- |
| `User.Read` | Iniciar sesión y leer el perfil (ya viene por defecto) | No |
| `Files.ReadWrite.All` | Leer/subir documentos en bibliotecas de SharePoint y OneDrive | Recomendado |
| `Sites.ReadWrite.All` | Listar sitios y bibliotecas de SharePoint, metadatos, columnas y comentarios del visor PDF | Recomendado |
| `Sites.Manage.All` | *Opcional:* solo si el visor PDF crea él mismo la lista de comentarios en SharePoint | Recomendado |
| `Mail.Send` | *Opcional:* botón **Enviar ahora desde mi correo** de Finanzas (`/finanzas/`): manda el resumen de vencimientos desde el correo de quien lo aprieta. Los avisos diarios los manda Power Automate y no lo necesitan | Recomendado |

Y en **Add a permission → SharePoint → Delegated permissions**:

| Permiso | Uso | ¿Admin consent? |
| --- | --- | --- |
| `AllSites.FullControl` | Sólo lo usan los administradores de la plataforma: permisos reales por carpeta (ISO 9001) y **proteger las listas del sitio de administración** (`/sites/Administracion`): crear grupos y cortar herencias, cosa que Microsoft Graph no puede hacer | **Sí** |

Después pulsa **Grant admin consent for <tu organización>**. Aunque algunos de estos
permisos delegados no lo exigen, muchos tenants bloquean el consentimiento de usuarios;
concederlo evita que cada persona vea la pantalla de permisos o reciba un error.

> Todos los permisos son **delegados**: la app solo puede ver lo que ya puede ver la
> persona que ha iniciado sesión. Si más adelante se quiere restringir a un único sitio
> de SharePoint, se puede cambiar a `Sites.Selected`.

## 4. Configurar el sitio

Edita [`config/auth.js`](../config/auth.js) en la raíz del repo:

```js
window.ABSOLUTE_AUTH_CONFIG = {
  clientId: "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx", // Application (client) ID
  tenantId: "yyyyyyyy-yyyy-yyyy-yyyy-yyyyyyyyyyyy", // Directory (tenant) ID
  authority: "",
};
```

Haz commit en `main`. El workflow *Desplegar en GitHub Pages* publica el cambio en uno
o dos minutos. Para pruebas locales sin tocar ese archivo puedes usar `app/.env.local`
(ver `app/.env.example`).

## 5. Activar GitHub Pages con Actions (una vez)

En el repo: **Settings → Pages → Build and deployment → Source = GitHub Actions**.
Desde ese momento cada push a `main` compila `app/` y publica:

- `https://documentos.abscontrol.cl/plataforma/` → la plataforma (SPA)
- el resto de archivos de la raíz (`/config`, `/sharepoint`, `/visor-pdf`, …) tal cual.

## 6. Comprobar

1. Abre `https://documentos.abscontrol.cl/plataforma/`.
2. Pulsa **Iniciar sesión con Microsoft 365** y entra con una cuenta de Absolute.
3. Debes ver “Hola, <nombre>” con tu correo y cargo leídos de Microsoft Graph.

### Errores frecuentes

| Error | Causa / solución |
| --- | --- |
| `AADSTS50011` redirect URI mismatch | La URL no está registrada como **SPA** o le falta/sobra la barra final. |
| `AADSTS9002326` cross-origin token redemption | La URI está registrada como *Web* en vez de *Single-page application*. |
| `AADSTS700016` application not found | `clientId` o `tenantId` incorrectos en `config/auth.js`. |
| `AADSTS65001` / “Need admin approval” | Falta el consentimiento de administrador del paso 3. |
| `AADSTS50020` user from another tenant | La cuenta no pertenece al tenant de Absolute (app single tenant). |
