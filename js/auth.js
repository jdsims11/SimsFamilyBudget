// Microsoft sign-in with MSAL.js (redirect flow; works in iOS home-screen apps).
import { CONFIG } from "../config.js";

let pca = null;
let account = null;
let loadError = null;

export class AuthRequiredError extends Error {
  constructor(msg = "Sign-in required") {
    super(msg);
    this.name = "AuthRequiredError";
  }
}

function loadScript(src, integrity) {
  return new Promise((resolve, reject) => {
    if (window.msal) return resolve();
    const s = document.createElement("script");
    s.src = src;
    if (integrity) {
      s.integrity = integrity;
      s.crossOrigin = "anonymous";
    }
    s.onload = () => resolve();
    s.onerror = () => reject(new Error("Could not load Microsoft sign-in library (offline?)"));
    document.head.appendChild(s);
  });
}

export function redirectUri() {
  return CONFIG.redirectUri || new URL("./", location.href).href.split("?")[0].split("#")[0];
}

/** Load MSAL, finish any pending redirect, and return the signed-in account (or null). */
export async function initAuth() {
  try {
    await loadScript(CONFIG.msalUrl, CONFIG.msalIntegrity);
  } catch (e) {
    loadError = e;
    throw e;
  }
  pca = new window.msal.PublicClientApplication({
    auth: {
      clientId: CONFIG.clientId,
      authority: CONFIG.authority,
      redirectUri: redirectUri(),
      postLogoutRedirectUri: redirectUri(),
      navigateToLoginRequestUrl: false,
    },
    cache: {
      // localStorage so the sign-in survives the iOS home-screen app being closed.
      cacheLocation: "localStorage",
      storeAuthStateInCookie: true,
    },
  });
  if (pca.initialize) await pca.initialize();
  const result = await pca.handleRedirectPromise();
  if (result && result.account) account = result.account;
  else account = pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
  return account;
}

export const isReady = () => !!pca;
export const getAccount = () => account;
export const getLoadError = () => loadError;

export async function signIn() {
  if (!pca) await initAuth();
  await pca.loginRedirect({ scopes: CONFIG.scopes, prompt: "select_account" });
}

export async function signOut() {
  if (!pca) return;
  const a = account;
  account = null;
  await pca.logoutRedirect({ account: a, postLogoutRedirectUri: redirectUri() });
}

/**
 * Access token for Graph. Never redirects on its own (so background syncs can't
 * yank the user to a login page); throws AuthRequiredError and the UI offers
 * a "Sign in" button instead.
 */
export async function getToken() {
  if (!pca) throw new AuthRequiredError(loadError ? loadError.message : "Sign-in library not loaded");
  if (!account) throw new AuthRequiredError();
  try {
    const r = await pca.acquireTokenSilent({ scopes: CONFIG.scopes, account });
    return r.accessToken;
  } catch (e) {
    if (e instanceof window.msal.InteractionRequiredAuthError) throw new AuthRequiredError("Please sign in again");
    throw e; // most likely a network failure
  }
}

export async function reauthenticate() {
  if (!pca) await initAuth();
  await pca.acquireTokenRedirect({ scopes: CONFIG.scopes, account: account || undefined });
}
