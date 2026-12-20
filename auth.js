// ─────────────────────────────────────────────────────────────────────────────
// OAuth 2.0 authorization code flow with PKCE, implemented by hand against the
// Microsoft identity platform. No external libraries, no CDN.
//
// Flow:
//   signIn()          → redirect to login.microsoftonline.com with a PKCE
//                       code challenge; Microsoft redirects back with ?code=
//   handleRedirect()  → on page load, exchanges the code for tokens
//   getAccessToken()  → returns a valid access token, refreshing silently
//                       with the refresh token when needed
//   signOut()         → clears local tokens and ends the Microsoft session
//
// Tokens live in localStorage. This is a personal, single-user app; the
// Files.ReadWrite scope reads lessons and writes lesson-request files.
// ─────────────────────────────────────────────────────────────────────────────

import { CONFIG } from "./config.js";

const TOKEN_KEY = "learnings.tokens.v1";
const VERIFIER_KEY = "learnings.pkce.verifier";
const STATE_KEY = "learnings.pkce.state";

// The redirect URI is this app's own URL. It must match EXACTLY one of the
// redirect URIs registered in Azure (platform: Single-page application).
export function getRedirectUri() {
  const { origin, pathname } = window.location;
  const path = pathname.replace(/index\.html?$/i, "");
  return origin + path;
}

// ── PKCE helpers ─────────────────────────────────────────────────────────────

function base64UrlEncode(bytes) {
  let binary = "";
  bytes.forEach((b) => (binary += String.fromCharCode(b)));
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function randomString(byteLength = 32) {
  const bytes = new Uint8Array(byteLength);
  crypto.getRandomValues(bytes);
  return base64UrlEncode(bytes);
}

async function sha256Base64Url(text) {
  const digest = await crypto.subtle.digest(
    "SHA-256",
    new TextEncoder().encode(text)
  );
  return base64UrlEncode(new Uint8Array(digest));
}

// ── Token storage ────────────────────────────────────────────────────────────

function loadTokens() {
  try {
    return JSON.parse(localStorage.getItem(TOKEN_KEY)) || null;
  } catch {
    return null;
  }
}

function saveTokens(data) {
  const previous = loadTokens() || {};
  const tokens = {
    accessToken: data.access_token,
    // Microsoft rotates refresh tokens; keep the old one if none is returned.
    refreshToken: data.refresh_token || previous.refreshToken || null,
    expiresAt: Date.now() + (data.expires_in || 3600) * 1000,
    scope: data.scope || previous.scope || "",
  };
  localStorage.setItem(TOKEN_KEY, JSON.stringify(tokens));
  return tokens;
}

export function clearTokens() {
  localStorage.removeItem(TOKEN_KEY);
}

export function isSignedIn() {
  const tokens = loadTokens();
  return Boolean(tokens && (tokens.accessToken || tokens.refreshToken));
}

// ── Sign in / out ────────────────────────────────────────────────────────────

export async function signIn() {
  const verifier = randomString(48);
  const state = randomString(16);
  sessionStorage.setItem(VERIFIER_KEY, verifier);
  sessionStorage.setItem(STATE_KEY, state);

  const params = new URLSearchParams({
    client_id: CONFIG.clientId,
    response_type: "code",
    redirect_uri: getRedirectUri(),
    response_mode: "query",
    scope: CONFIG.scopes.join(" "),
    state,
    code_challenge: await sha256Base64Url(verifier),
    code_challenge_method: "S256",
    prompt: "select_account",
  });
  window.location.assign(
    `${CONFIG.authority}/oauth2/v2.0/authorize?${params.toString()}`
  );
}

export function signOut() {
  clearTokens();
  const params = new URLSearchParams({
    post_logout_redirect_uri: getRedirectUri(),
  });
  window.location.assign(
    `${CONFIG.authority}/oauth2/v2.0/logout?${params.toString()}`
  );
}

// ── Token endpoint ───────────────────────────────────────────────────────────

async function requestTokens(body) {
  const response = await fetch(`${CONFIG.authority}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(body).toString(),
  });
  const data = await response.json().catch(() => ({}));
  if (!response.ok) {
    const message =
      data.error_description || data.error || `Token request failed (${response.status})`;
    const error = new Error(message);
    error.code = data.error;
    throw error;
  }
  return saveTokens(data);
}

// Call once on page load. Returns true if this load was an auth redirect.
// Throws with a readable message if Microsoft returned an error.
export async function handleRedirect() {
  const params = new URLSearchParams(window.location.search);
  const code = params.get("code");
  const error = params.get("error");

  if (!code && !error) return false;

  // Clean the URL either way so a refresh doesn't replay the code.
  window.history.replaceState({}, document.title, getRedirectUri());

  if (error) {
    throw new Error(
      params.get("error_description") || `Sign-in failed: ${error}`
    );
  }

  const expectedState = sessionStorage.getItem(STATE_KEY);
  const verifier = sessionStorage.getItem(VERIFIER_KEY);
  sessionStorage.removeItem(STATE_KEY);
  sessionStorage.removeItem(VERIFIER_KEY);

  if (!verifier || (expectedState && params.get("state") !== expectedState)) {
    throw new Error("Sign-in state mismatch. Please try signing in again.");
  }

  await requestTokens({
    client_id: CONFIG.clientId,
    grant_type: "authorization_code",
    code,
    redirect_uri: getRedirectUri(),
    code_verifier: verifier,
    scope: CONFIG.scopes.join(" "),
  });
  return true;
}

// ── Access token with silent refresh ─────────────────────────────────────────

let refreshInFlight = null;

async function refreshTokens() {
  const tokens = loadTokens();
  if (!tokens?.refreshToken) return null;
  if (!refreshInFlight) {
    refreshInFlight = requestTokens({
      client_id: CONFIG.clientId,
      grant_type: "refresh_token",
      refresh_token: tokens.refreshToken,
      scope: CONFIG.scopes.join(" "),
    })
      .catch((error) => {
        // Refresh token dead (revoked/expired): force a fresh sign-in.
        if (error.code === "invalid_grant") clearTokens();
        throw error;
      })
      .finally(() => {
        refreshInFlight = null;
      });
  }
  return refreshInFlight;
}

// Returns a usable access token, or null if the user must sign in.
// Pass { forceRefresh: true } after a 401 from Graph.
export async function getAccessToken({ forceRefresh = false } = {}) {
  const tokens = loadTokens();
  if (!tokens) return null;
  const stillValid = tokens.accessToken && tokens.expiresAt - 60_000 > Date.now();
  if (stillValid && !forceRefresh) return tokens.accessToken;
  try {
    const refreshed = await refreshTokens();
    return refreshed?.accessToken || null;
  } catch {
    return null;
  }
}
