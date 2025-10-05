// msalClient.ts
import { PublicClientApplication, AccountInfo, Configuration } from "@azure/msal-browser";

let msalApp: PublicClientApplication | null = null;
let msalInitialized = false;

async function ensureInitialized() {
  if (!msalApp) return;
  // Some msal-browser versions expose an async initialize() to wire up router/listeners.
  // If present, await it once before using other APIs.
  try {
    const initFn = (msalApp as any).initialize;
    if (typeof initFn === 'function' && !msalInitialized) {
      // initialize may return a Promise
      await initFn.call(msalApp);
      msalInitialized = true;
    }
  } catch (e) {
    // ignore initialize failures; we'll try to proceed
    // but do not set msalInitialized so future attempts may retry
    console.warn('msal initialize failed or not required', e);
  }
}

export function initMsal(options: {
  clientId: string;
  authority: string;
  redirectUri?: string;
}) {
  if (msalApp) return msalApp;
  const config: Configuration = {
    auth: {
      clientId: options.clientId,
      authority: options.authority,
      redirectUri: options.redirectUri || (window.location.origin + window.location.pathname),
    },
    cache: { cacheLocation: "localStorage", storeAuthStateInCookie: false },
  };
  msalApp = new PublicClientApplication(config);
  // attempt async initialization but do not block the caller; acquireToken will await if required
  (async () => { try { await ensureInitialized(); } catch { /* ignore */ } })();
  return msalApp;
}

export async function ensureLogin(scopes: string[]): Promise<AccountInfo> {
  const app = msalApp!;
  await ensureInitialized();
  const accounts = app.getAllAccounts();
  if (accounts.length > 0) return accounts[0];
  const res = await app.loginPopup({ scopes });
  return res.account!;
}

export async function acquireToken(scopes: string[]): Promise<string> {
  const app = msalApp!;
  await ensureInitialized();
  const account = app.getAllAccounts()[0] ?? (await ensureLogin(["openid", "profile", "offline_access"]));
  try {
    const s = await app.acquireTokenSilent({ account, scopes });
    return s.accessToken;
  } catch {
    const i = await app.acquireTokenPopup({ account, scopes });
    return i.accessToken;
  }
}
