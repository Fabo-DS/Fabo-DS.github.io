import { InteractionRequiredAuthError } from "@azure/msal-browser";

// Errores de acquireTokenSilent que se arreglan iniciando sesión de nuevo con
// redirección. "timed_out" aparece cuando el refresh token de la SPA caducó
// (24 h) y la renovación en un iframe oculto falla porque el navegador bloquea
// las cookies de terceros (Chrome, Edge, Safari...).
const CODIGOS = new Set([
  "timed_out",
  "monitor_window_timeout",
  "block_iframe_reload",
  "no_tokens_found",
  "refresh_token_expired",
  "login_required",
  "consent_required",
  "interaction_required",
  "native_account_unavailable",
]);

export function necesitaInteraccion(e) {
  return e instanceof InteractionRequiredAuthError || CODIGOS.has(e?.errorCode);
}

// Evita un bucle de redirecciones si Microsoft devuelve el mismo error al volver.
const CLAVE = "absolute.reintentoLogin";
export function puedeRedirigir() {
  if (window.self !== window.top) return false; // nunca redirigir desde un iframe
  try {
    const ultimo = Number(sessionStorage.getItem(CLAVE) || 0);
    if (Date.now() - ultimo < 60_000) return false;
    sessionStorage.setItem(CLAVE, String(Date.now()));
  } catch {
    /* sin sessionStorage: se permite */
  }
  return true;
}
