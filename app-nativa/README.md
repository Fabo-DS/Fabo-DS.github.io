# App nativa Absolute (Android / iOS)

App hecha con [Capacitor](https://capacitorjs.com) que abre la plataforma a pantalla completa,
sin barra de navegador. **No lleva el sitio empaquetado**: carga
`https://documentos.abscontrol.cl/plataforma/` (`server.url` en `capacitor.config.json`), así que
todo lo que se publica en GitHub Pages llega solo a la app, igual que en la web.

| Qué cambia | ¿Hay que recompilar la app? |
|---|---|
| Cualquier página del sitio (`/plataforma/`, `/sharepoint/`, `/visor-pdf/`, …) | **No.** Basta con publicar en `main`. |
| Algo de esta carpeta (permisos, ícono, nombre, plugin nativo, dominios permitidos) | Sí, y reinstalar o actualizar la app. |

## Qué hace la app además del sitio

- **Abrir PDF desde otras apps.** En Android aparece en "Abrir con" y en "Compartir" para PDF, y se
  puede dejar como app predeterminada. En iOS aparece en la hoja de Compartir ("Abrir en Absolute").
  El PDF se abre en el visor (`/visor-pdf/?compartido=…`) como archivo local: los comentarios quedan
  en ese equipo, como al abrir un PDF del computador.
- **Descargas.** El WebView no descarga enlaces `blob:`. `/compartido/app-nativa.js` los intercepta y
  el plugin nativo guarda el archivo en **Descargas** (Android 10 o más nuevo) o abre la hoja de
  Compartir con "Guardar en Archivos" (iOS y Android 8–9).
- **Botón Atrás de Android.** Retrocede en el historial de la plataforma (sube de carpeta en el
  explorador) y se salta las páginas del inicio de sesión de Microsoft. Al llegar al inicio, deja la
  app en segundo plano.
- **Fotos.** Los botones "Sacar foto" del sitio abren la cámara del teléfono.

Todo lo nativo está en dos archivos con el mismo contrato:
`android/app/src/main/java/cl/abscontrol/documentos/AbsoluteNativoPlugin.java` y
`ios/App/App/CapacitorView.swift`. La parte web está en `/compartido/app-nativa.js`, que en el
navegador no hace nada.

## Inicio de sesión con Microsoft 365

El login es el mismo MSAL de la web (flujo redirect). Las páginas de Microsoft
(`login.microsoftonline.com` y las demás de `server.allowNavigation`) se abren **dentro de la app** y
vuelven a `https://documentos.abscontrol.cl/...`, que ya está registrada en Entra.

- **En Entra no hay que cambiar nada:** las direcciones de retorno son las mismas de la web.
- La sesión queda guardada en la app (localStorage y cookies del WebView), igual que en el navegador.
- Android: la app activa las cookies de terceros del WebView (vienen apagadas) para que MSAL pueda
  renovar la sesión en su iframe oculto. Si aun así se vence, la app vuelve a pedir el login y entra
  directo porque Microsoft recuerda la cuenta.
- Límites conocidos de un WebView: no sirven las **llaves de acceso (passkeys) ni llaves FIDO2**. La
  contraseña con aprobación en **Microsoft Authenticator** o código SMS sí funcionan. Si un día se
  activa en Entra una directiva de Acceso condicional que exija "aplicación cliente aprobada" o
  "dispositivo compatible", el login en la app dejará de funcionar y habrá que pasar a MSAL nativo.
- Si un enlace de Microsoft que no está en la lista se abre fuera de la app durante el login, se
  agrega su dominio a `server.allowNavigation` (y en iOS a `WKAppBoundDomains` de `Info.plist`) y se
  recompila.

## Sin conexión

El service worker del sitio (`/sw.js`) funciona dentro de la app igual que en el navegador:

- **Android:** el WebView de Chrome soporta service workers. `android.resolveServiceWorkerRequests`
  está en `false` para que Capacitor no se meta en las peticiones del service worker.
- **iOS:** WKWebView sólo activa service workers en "dominios de la app" (App-Bound Domains).
  `Info.plist` declara `WKAppBoundDomains` (documentos.abscontrol.cl, login de Microsoft y SharePoint)
  y `capacitor.config.json` activa `ios.limitsNavigationsToAppBoundDomains`. El máximo es 10 dominios.
- La primera vez hay que abrir la app con señal. Si no hay red y nada guardado, se muestra
  `www/sin-conexion.html` con un botón Reintentar.

## Android: conseguir el APK

### Para los usuarios: https://documentos.abscontrol.cl/descargar-app/

Cada compilación de `main` deja el APK en la release **app-android** del repo
(`/releases/download/app-android/Absolute.apk`, enlace fijo). La página `/descargar-app/` tiene el
botón de descarga, la fecha de la versión y los pasos para instalar (orígenes desconocidos, Play
Protect). La página detecta el equipo: en un PC ofrece la app de Windows (`/app-windows/`) y
en el celular la de Android; `?para=android|windows|ios` muestra otra. El portal la enlaza desde la
pestaña Cuenta. Para publicar una versión nueva sin cambiar
nada: Actions → App nativa → Run workflow sobre `main`.

### Sin instalar nada (GitHub Actions)

1. En GitHub, pestaña **Actions** → **App nativa (Android / iOS)** → **Run workflow** (o se ejecuta
   solo al cambiar esta carpeta).
2. Al terminar, en el resumen de la ejecución descarga el artefacto **absolute-android** (un .zip con
   el APK).
3. En el teléfono abre el APK y permite "instalar apps de origen desconocido" cuando lo pida.

Sin secretos de firma sale un APK **debug**: sirve para probar, pero cada compilación queda firmada
con otra clave y para instalar una nueva hay que desinstalar la anterior. Para poder **actualizar
encima** (y para Google Play) hay que firmar como se explica abajo.

### Firma (una sola vez)

En un computador con Java (Android Studio lo trae):

```bash
keytool -genkeypair -v -keystore absolute.keystore -alias absolute \
  -keyalg RSA -keysize 2048 -validity 10000
base64 -w0 absolute.keystore > absolute.keystore.b64   # en Mac: base64 -i absolute.keystore
```

En GitHub → Settings → Secrets and variables → Actions → **New repository secret**, crea:

| Secreto | Valor |
|---|---|
| `ANDROID_KEYSTORE_BASE64` | contenido de `absolute.keystore.b64` |
| `ANDROID_KEYSTORE_PASSWORD` | la contraseña del almacén |
| `ANDROID_KEY_ALIAS` | `absolute` |
| `ANDROID_KEY_PASSWORD` | la contraseña de la clave (la misma si no pusiste otra) |

Guarda `absolute.keystore` y sus contraseñas en un lugar seguro y **nunca lo subas al repo**: si se
pierde, la app ya no se puede actualizar y hay que desinstalarla en todos los equipos.

Con los secretos puestos, la siguiente ejecución entrega `Absolute-release-N.apk`. El número de
versión sube solo con cada compilación.

### Compilar en el computador (opcional)

Requisitos: Node 24 o más nuevo, Android Studio (trae el SDK y Java 21).

```bash
cd app-nativa
npm ci
npx cap sync android
npx cap open android      # Android Studio → Run, o Build → Build APK(s)
```

Para Google Play se genera un AAB con `./gradlew bundleRelease` dentro de `android/` (con las
variables `ABS_KEYSTORE_PATH`, `ABS_KEYSTORE_PASSWORD`, `ABS_KEY_ALIAS`, `ABS_KEY_PASSWORD`).

### Dejarla como predeterminada para PDF

Abre un PDF desde Archivos, WhatsApp o Gmail → "Abrir con" → **Absolute** → **Siempre**. Para
deshacerlo: Ajustes → Apps → Absolute → Abrir de forma predeterminada → Borrar preferencias.

## iOS

Apple sólo permite compilar y firmar en un **Mac con Xcode**. GitHub Actions comprueba que el
proyecto compila (sin firmar) en cada cambio de esta carpeta.

1. En el Mac: Node 24 o más nuevo y Xcode.
2. ```bash
   cd app-nativa
   npm ci
   npx cap sync ios
   npx cap open ios
   ```
3. En Xcode: proyecto **App** → Signing & Capabilities → elige el **Team** (tu Apple ID). El
   identificador es `cl.abscontrol.documentos`.
4. Conecta el iPhone o iPad y pulsa Run.

Formas de instalarla en los equipos de la empresa:

- **Cuenta Apple gratuita:** sirve para probar en tu propio equipo; la app caduca a los 7 días.
- **Apple Developer Program (USD 99 al año):** TestFlight para hasta 10.000 testers o publicación en
  App Store. Apple puede rechazar en la App Store apps que sólo muestran un sitio web (norma 4.2);
  la apertura de PDF y las descargas nativas ayudan, pero TestFlight o la distribución privada (Apple
  Business Manager) evitan ese riesgo.

## Valores elegidos (se pueden cambiar)

| Qué | Valor | Dónde |
|---|---|---|
| Nombre visible | Absolute | `capacitor.config.json` (`appName`), `android/app/src/main/res/values/strings.xml`, `ios/App/App/Info.plist` |
| Identificador del paquete | `cl.abscontrol.documentos` | `capacitor.config.json`, `android/app/build.gradle`, proyecto de Xcode |
| Página de inicio | `https://documentos.abscontrol.cl/plataforma/` | `capacitor.config.json` (`server.url`) |
| Ícono y pantalla de carga | Logo de `config/logo.svg` sobre blanco (oscuro en modo noche) | `assets/` → `npx @capacitor/assets generate` |

El identificador del paquete no se puede cambiar después de publicar en Google Play o App Store.
