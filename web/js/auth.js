// auth.js — Microsoft Entra sign-in via MSAL.js (OAuth auth-code + PKCE, no secret).
// MSAL is loaded as a global (window.msal) from the vendored script in index.html.
// buildMsalConfig is pure and unit-tested; the rest are verified via manual smoke test.

export function buildMsalConfig({ tenantId, clientId, redirectUri }) {
  return {
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      redirectUri,
    },
    cache: {
      cacheLocation: 'sessionStorage',
      storeAuthStateInCookie: false,
    },
  };
}

// ---- MSAL wrapper (verified via manual smoke test) ----

let _pca = null;
let _scopes = [];

export async function initAuth(microsoftConfig) {
  // window.msal comes from web/vendor/msal-browser.min.js (loaded in index.html)
  _pca = new msal.PublicClientApplication(buildMsalConfig(microsoftConfig));
  await _pca.initialize();
  await _pca.handleRedirectPromise();
  _scopes = microsoftConfig.scopes || [];
}

export function getAccount() {
  const accounts = _pca ? _pca.getAllAccounts() : [];
  return accounts[0] || null;
}

export async function signIn() {
  const result = await _pca.loginPopup({ scopes: _scopes });
  if (result?.account) _pca.setActiveAccount(result.account);
  return getAccount();
}

export async function signOut() {
  const account = getAccount();
  await _pca.logoutPopup({ account });
}

export async function getToken() {
  const account = getAccount();
  if (!account) throw new Error('Not signed in');
  try {
    const res = await _pca.acquireTokenSilent({ account, scopes: _scopes });
    return res.accessToken;
  } catch (e) {
    // Silent failed (expired refresh token / consent / conditional access) -> interactive.
    const res = await _pca.acquireTokenPopup({ account, scopes: _scopes });
    return res.accessToken;
  }
}
