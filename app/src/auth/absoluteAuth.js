import { loginRequest } from "./config.js";
import { necesitaInteraccion, puedeRedirigir } from "./interaccion.js";
import { borrarDatosSinConexion } from "../pwa.js";

/**
 * API pública de autenticación compartida con otros módulos del sitio.
 * Contrato acordado con el explorador de SharePoint:
 *   window.AbsoluteAuth.getAccount()      -> cuenta o null
 *   window.AbsoluteAuth.login()           -> Promise
 *   window.AbsoluteAuth.logout()          -> Promise
 *   window.AbsoluteAuth.getToken(scopes)  -> Promise<string> (silencioso; si falla, interactivo)
 */
export function createAbsoluteAuth(msal) {
  const getAccount = () => msal.getActiveAccount() || msal.getAllAccounts()[0] || null;

  return {
    getAccount,
    login: () => msal.loginRedirect(loginRequest),
    // Al cerrar sesión se borran también los documentos guardados sin conexión.
    logout: async () => {
      await borrarDatosSinConexion().catch(() => {});
      return msal.logoutRedirect({ account: getAccount() });
    },
    async getToken(scopes = loginRequest.scopes) {
      const account = getAccount();
      if (!account) {
        await msal.loginRedirect({ scopes });
        return new Promise(() => {}); // la página navega a Microsoft
      }
      try {
        const result = await msal.acquireTokenSilent({ scopes, account });
        return result.accessToken;
      } catch (error) {
        if (navigator.onLine && necesitaInteraccion(error) && puedeRedirigir()) {
          await msal.acquireTokenRedirect({ scopes, account });
          return new Promise(() => {});
        }
        throw error;
      }
    },
  };
}
