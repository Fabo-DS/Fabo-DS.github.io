// Adaptador de autenticación.
// Contrato esperado de la base de login del proyecto (window.AbsoluteAuth):
//   getAccount() -> cuenta | null
//   login()      -> Promise
//   logout()     -> Promise | void
//   getToken(scopes) -> Promise<string>
// Si no existe (caso normal fuera de /plataforma/), se usa un MSAL de respaldo
// cargado desde CDN, con el config compartido window.ABSOLUTE_AUTH_CONFIG
// (/config/auth.js) y caché en localStorage para compartir sesión con /plataforma/.
import { CONFIG } from "./config.js";

const MSAL_CDN = "https://cdn.jsdelivr.net/npm/@azure/msal-browser@5.29.0/lib/msal-browser.min.js";

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const s = document.createElement("script");
    s.src = src;
    s.onload = resolve;
    s.onerror = () => reject(new Error("No se pudo cargar MSAL desde " + src));
    document.head.appendChild(s);
  });
}

// Errores de acquireTokenSilent que se arreglan iniciando sesión de nuevo.
// "timed_out" aparece cuando el refresh token caducó (24 h en una SPA) y el
// iframe oculto de renovación falla porque el navegador bloquea cookies de terceros.
const CODIGOS_INTERACCION = new Set(["timed_out", "monitor_window_timeout", "block_iframe_reload",
  "no_tokens_found", "refresh_token_expired", "login_required", "consent_required",
  "interaction_required", "native_account_unavailable"]);
function necesitaInteraccion(e) {
  return e instanceof window.msal.InteractionRequiredAuthError || CODIGOS_INTERACCION.has(e && e.errorCode);
}
// Evita un bucle de redirecciones si el error se repite al volver de Microsoft.
function puedeRedirigir() {
  if (window.self !== window.top) return false; // nunca redirigir desde un iframe
  try {
    const ultimo = Number(sessionStorage.getItem("absolute.reintentoLogin") || 0);
    if (Date.now() - ultimo < 60000) return false;
    sessionStorage.setItem("absolute.reintentoLogin", String(Date.now()));
  } catch (_) { /* sin sessionStorage */ }
  return true;
}

class FallbackMsalAuth {
  async init() {
    if (!window.msal) await loadScript(MSAL_CDN);
    const shared = window.ABSOLUTE_AUTH_CONFIG || {};
    const clientId = shared.clientId || CONFIG.clientId;
    const authority = shared.authority ||
      `https://login.microsoftonline.com/${shared.tenantId || CONFIG.tenantId}`;
    this.pca = new window.msal.PublicClientApplication({
      auth: { clientId, authority, redirectUri: location.origin + location.pathname },
      cache: { cacheLocation: "localStorage" },
    });
    await this.pca.initialize();
    const res = await this.pca.handleRedirectPromise();
    if (res?.account) this.pca.setActiveAccount(res.account);
    if (!this.pca.getActiveAccount()) {
      const all = this.pca.getAllAccounts();
      if (all.length) this.pca.setActiveAccount(all[0]);
    }
  }
  getAccount() { return this.pca.getActiveAccount(); }
  // Se usa redirección (no popup): funciona mejor en móvil y con bloqueadores.
  async login() { await this.pca.loginRedirect({ scopes: CONFIG.scopes }); }
  async logout() { await this.pca.logoutRedirect({ account: this.getAccount() }); }
  async getToken(scopes) {
    const account = this.getAccount();
    try {
      // La renovación en iframe vuelve a /plataforma/, que hace de "puente" de MSAL 5.
      const r = await this.pca.acquireTokenSilent({ scopes, account, redirectUri: location.origin + "/plataforma/" });
      return r.accessToken;
    } catch (e) {
      if (navigator.onLine && necesitaInteraccion(e) && puedeRedirigir()) {
        await this.pca.acquireTokenRedirect({ scopes, account });
        return new Promise(() => {}); // la página se va a redirigir
      }
      throw e;
    }
  }
}

export async function getAuth() {
  if (window.AbsoluteAuth && typeof window.AbsoluteAuth.getToken === "function") {
    if (typeof window.AbsoluteAuth.init === "function") await window.AbsoluteAuth.init();
    return window.AbsoluteAuth;
  }
  const a = new FallbackMsalAuth();
  await a.init();
  return a;
}

// Autenticación ficticia para el modo demo (?demo=1).
export const demoAuth = {
  _acc: { name: "Usuario Demo", username: "demo@absolute.example" },
  getAccount() { return this._acc; },
  async login() { return this._acc; },
  async logout() {},
  async getToken() { return "demo-token"; },
};
