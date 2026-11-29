import { LogLevel } from "@azure/msal-browser";

/**
 * Lee la configuración de Entra ID.
 * Prioridad: variables VITE_* (solo desarrollo local) > window.ABSOLUTE_AUTH_CONFIG (/config/auth.js).
 */
const shared = (typeof window !== "undefined" && window.ABSOLUTE_AUTH_CONFIG) || {};

export const clientId = import.meta.env.VITE_ENTRA_CLIENT_ID || shared.clientId || "";
export const tenantId = import.meta.env.VITE_ENTRA_TENANT_ID || shared.tenantId || "";

// SUPUESTO: la app es de una sola organización (single tenant). Si no hay
// tenantId se usa "organizations" (cualquier cuenta de trabajo o escuela).
export const authority =
  shared.authority || `https://login.microsoftonline.com/${tenantId || "organizations"}`;

export const isConfigured = Boolean(clientId);

// https://documentos.abscontrol.cl/plataforma/  o  http://localhost:5173/plataforma/
const appUrl = window.location.origin + import.meta.env.BASE_URL;

export const msalConfig = {
  auth: {
    clientId: clientId || "00000000-0000-0000-0000-000000000000",
    authority,
    redirectUri: appUrl,
    postLogoutRedirectUri: appUrl,
  },
  cache: {
    // localStorage para compartir la sesión con otras páginas del mismo
    // origen (/sharepoint/, visor PDF...) que usen el mismo clientId.
    cacheLocation: "localStorage",
  },
  system: {
    loggerOptions: {
      logLevel: import.meta.env.DEV ? LogLevel.Warning : LogLevel.Error,
      piiLoggingEnabled: false,
      loggerCallback: (level, message, containsPii) => {
        if (containsPii) return;
        if (level === LogLevel.Error) console.error(message);
        else if (level === LogLevel.Warning) console.warn(message);
      },
    },
  },
};

// Permisos que se piden al iniciar sesión. Los de SharePoint/archivos se piden
// más adelante, cuando un módulo los necesite (consentimiento incremental).
export const loginRequest = {
  scopes: ["User.Read"],
};

export const graphMeEndpoint = "https://graph.microsoft.com/v1.0/me";
