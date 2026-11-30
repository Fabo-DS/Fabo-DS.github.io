import { graphMeEndpoint, loginRequest } from "./auth/config.js";
import { necesitaInteraccion, puedeRedirigir } from "./auth/interaccion.js";

/** Lee el perfil del usuario desde Microsoft Graph (/me). */
export async function getMyProfile(instance, account) {
  let token;
  try {
    token = (await instance.acquireTokenSilent({ ...loginRequest, account })).accessToken;
  } catch (e) {
    if (navigator.onLine && necesitaInteraccion(e) && puedeRedirigir()) {
      await instance.acquireTokenRedirect({ ...loginRequest, account });
      return new Promise(() => {}); // la página navega a Microsoft
    }
    throw e;
  }
  const res = await fetch(graphMeEndpoint, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) throw new Error(`Microsoft Graph respondió ${res.status}`);
  return res.json();
}
