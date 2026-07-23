import { PublicClientApplication, type AccountInfo } from "@azure/msal-browser";

const tenantId = import.meta.env.VITE_AZURE_TENANT_ID?.trim();
const clientId = import.meta.env.VITE_AZURE_CLIENT_ID?.trim();

export const authConfiguration = {
  isConfigured: Boolean(tenantId && clientId),
  tenantId,
  clientId
};

export const graphScopes = (import.meta.env.VITE_GRAPH_SCOPES || "User.Read Mail.Send")
  .split(/\s+/)
  .filter(Boolean);

export const msalClient = new PublicClientApplication({
  auth: {
    clientId: clientId || "00000000-0000-0000-0000-000000000000",
    authority: `https://login.microsoftonline.com/${tenantId || "common"}`,
    redirectUri: window.location.origin
  },
  cache: {
    cacheLocation: "sessionStorage",
    storeAuthStateInCookie: false
  }
});

export async function getGraphToken(account: AccountInfo) {
  try {
    const result = await msalClient.acquireTokenSilent({
      account,
      scopes: graphScopes
    });

    return result.accessToken;
  } catch {
    const result = await msalClient.acquireTokenPopup({
      account,
      scopes: graphScopes
    });

    return result.accessToken;
  }
}
