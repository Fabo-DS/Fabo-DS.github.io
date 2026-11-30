import React from "react";
import ReactDOM from "react-dom/client";
import { PublicClientApplication, EventType } from "@azure/msal-browser";
import { broadcastResponseToMainFrame } from "@azure/msal-browser/redirect-bridge";
import { MsalProvider } from "@azure/msal-react";
import App from "./App.jsx";
import { msalConfig } from "./auth/config.js";
import { createAbsoluteAuth } from "./auth/absoluteAuth.js";
import { isConfigured } from "./auth/config.js";
import { borrarDatosSinConexion, registrarServiceWorker } from "./pwa.js";
import "./styles.css";

// MSAL 5 renueva tokens en un iframe oculto (o popup) que vuelve a esta misma
// página con la respuesta en la URL. Ahí la página solo debe hacer de "puente":
// pasar la respuesta a la ventana principal y no arrancar la app. Si arrancara,
// el iframe intentaría leer el perfil y redirigir, y la ventana principal
// terminaría con el error timed_out.
const enMarcoOPopup = window.self !== window.top || Boolean(window.opener);
const urlAuth = window.location.hash + window.location.search;
const traeRespuestaAuth = /[#?&]state=/.test(urlAuth) && /[#?&](code|error)=/.test(urlAuth);

const msalInstance = new PublicClientApplication(msalConfig);

async function start() {
  await msalInstance.initialize();

  // Procesa la vuelta desde la página de inicio de sesión de Microsoft.
  const response = await msalInstance.handleRedirectPromise().catch((err) => {
    console.error("Error al volver del inicio de sesión:", err);
    return null;
  });
  if (response?.account) {
    msalInstance.setActiveAccount(response.account);
  } else if (!msalInstance.getActiveAccount() && msalInstance.getAllAccounts().length) {
    msalInstance.setActiveAccount(msalInstance.getAllAccounts()[0]);
  }

  // Si no queda ninguna sesión (se cerró aquí o en otro módulo del sitio), no
  // deja documentos de la organización guardados en el dispositivo.
  if (isConfigured && !msalInstance.getAllAccounts().length) {
    await borrarDatosSinConexion().catch(() => {});
  }

  msalInstance.addEventCallback((event) => {
    if (event.eventType === EventType.LOGIN_SUCCESS && event.payload?.account) {
      msalInstance.setActiveAccount(event.payload.account);
    }
  });

  window.AbsoluteAuth = createAbsoluteAuth(msalInstance);

  ReactDOM.createRoot(document.getElementById("root")).render(
    <React.StrictMode>
      <MsalProvider instance={msalInstance}>
        <App />
      </MsalProvider>
    </React.StrictMode>
  );
}

registrarServiceWorker();
if (enMarcoOPopup && traeRespuestaAuth) {
  broadcastResponseToMainFrame().catch((err) => console.error("Puente de inicio de sesión:", err));
} else if (window.self !== window.top) {
  // Dentro de un iframe sin respuesta de login: no se arranca la app.
} else {
  start();
}
