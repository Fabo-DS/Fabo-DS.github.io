import { InteractionRequiredAuthError } from "@azure/msal-browser";
import { graphMeEndpoint, loginRequest } from "./auth/config.js";

/** Lee el perfil del usuario desde Microsoft Graph (/me). */
export async function getMyProfile(instance, account) {
  let token;
  try {
    token = (await instance.acquireTokenSilent({ ...loginRequest, account })).accessToken;
  } catch (e) {
    if (e instanceof InteractionRequiredAuthError) {
      await instance.acquireTokenRedirect({ ...loginRequest, account });
      return new Promise(() => {});
    }
    throw e;
  }
  const res = await fetch(graphMeEndpoint, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) throw new Error(`Microsoft Graph respondió ${res.status}`);
  return res.json();
}
