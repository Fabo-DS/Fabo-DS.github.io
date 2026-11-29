import React from "react";
import ReactDOM from "react-dom/client";
import { PublicClientApplication, EventType } from "@azure/msal-browser";
import { MsalProvider } from "@azure/msal-react";
import App from "./App.jsx";
import { msalConfig } from "./auth/config.js";
import { createAbsoluteAuth } from "./auth/absoluteAuth.js";
import "./styles.css";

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

start();
