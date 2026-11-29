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
      const r = await this.pca.acquireTokenSilent({ scopes, account });
      return r.accessToken;
    } catch (e) {
      if (e instanceof window.msal.InteractionRequiredAuthError) {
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
