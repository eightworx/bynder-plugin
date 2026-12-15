/* global Office, localStorage, fetch, crypto, btoa, TextEncoder, URL, URLSearchParams, window */
/* Bynder OAuth 2.0 authorization-code flow with PKCE, run in an Office dialog. */

import { AppConfig, cleanDomain } from "./config";

const KEY = "bynder-oauth";
const SCOPE = "offline asset:read collection:read";

interface Tokens {
  access_token: string;
  refresh_token?: string;
  expires_at: number; // epoch ms
}

function endpoint(cfg: AppConfig, path: string): string {
  return `https://${cleanDomain(cfg.bynderDomain)}/v6/authentication/oauth2/${path}`;
}

function redirectUri(): string {
  return new URL("callback.html", window.location.href).toString();
}

function randomString(bytes = 32): string {
  const a = new Uint8Array(bytes);
  crypto.getRandomValues(a);
  return base64url(a);
}

function base64url(buf: ArrayBuffer | Uint8Array): string {
  const bytes = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  let s = "";
  bytes.forEach((b) => (s += String.fromCharCode(b)));
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function load(): Tokens | null {
  try {
    return JSON.parse(localStorage.getItem(KEY) ?? "null");
  } catch {
    return null;
  }
}

function store(res: any, previous?: Tokens | null): Tokens {
  const t: Tokens = {
    access_token: res.access_token,
    refresh_token: res.refresh_token ?? previous?.refresh_token,
    expires_at: Date.now() + (res.expires_in ?? 3600) * 1000,
  };
  localStorage.setItem(KEY, JSON.stringify(t));
  return t;
}

async function tokenRequest(cfg: AppConfig, params: Record<string, string>): Promise<any> {
  const res = await fetch(endpoint(cfg, "token"), {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: cfg.oauthClientId, ...params }),
  });
  if (!res.ok) throw new Error(`Bynder-innlogging feilet (${res.status}).`);
  return res.json();
}

function openDialog(url: string): Promise<string> {
  return new Promise((resolve, reject) => {
    Office.context.ui.displayDialogAsync(url, { height: 60, width: 30 }, (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        reject(new Error(`Kunne ikke åpne innloggingsvinduet: ${result.error.message}`));
        return;
      }
      const dialog = result.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg: any) => {
        dialog.close();
        resolve(arg.message);
      });
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () =>
        reject(new Error("Innloggingen ble avbrutt."))
      );
    });
  });
}

export function isSignedIn(): boolean {
  return load() !== null;
}

export function signOut(): void {
  localStorage.removeItem(KEY);
}

export async function signIn(cfg: AppConfig): Promise<void> {
  if (!cfg.bynderDomain || !cfg.oauthClientId) {
    throw new Error(
      "OAuth er ikke konfigurert (bynderDomain og oauthClientId mangler i config.json)."
    );
  }
  const verifier = randomString(48);
  const state = randomString(16);
  const challenge = base64url(
    await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))
  );
  const authUrl = new URL(endpoint(cfg, "auth"));
  authUrl.search = new URLSearchParams({
    client_id: cfg.oauthClientId,
    response_type: "code",
    redirect_uri: redirectUri(),
    scope: SCOPE,
    state,
    code_challenge: challenge,
    code_challenge_method: "S256",
  }).toString();

  // The dialog must start on the add-in's own origin; login.html forwards to Bynder.
  const start = new URL("login.html", window.location.href);
  start.searchParams.set("to", authUrl.toString());
  const message = await openDialog(start.toString());

  const query = new URLSearchParams(JSON.parse(message).search);
  if (query.get("error")) throw new Error(`Bynder avviste innloggingen: ${query.get("error")}`);
  if (query.get("state") !== state) throw new Error("Ugyldig innloggingssvar (state).");
  const code = query.get("code");
  if (!code) throw new Error("Innloggingen ga ingen kode.");

  store(
    await tokenRequest(cfg, {
      grant_type: "authorization_code",
      code,
      redirect_uri: redirectUri(),
      code_verifier: verifier,
    })
  );
}

/** Returns a valid access token, refreshing it if it is about to expire. Throws if the user must sign in again. */
export async function getAccessToken(cfg: AppConfig): Promise<string> {
  const t = load();
  if (!t) throw new Error("Du må logge inn på Bynder.");
  if (t.expires_at - 60_000 > Date.now()) return t.access_token;
  if (!t.refresh_token) {
    signOut();
    throw new Error("Innloggingen er utløpt. Logg inn på nytt.");
  }
  try {
    return store(
      await tokenRequest(cfg, { grant_type: "refresh_token", refresh_token: t.refresh_token }),
      t
    ).access_token;
  } catch {
    signOut();
    throw new Error("Innloggingen er utløpt. Logg inn på nytt.");
  }
}
