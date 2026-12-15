/* global fetch */
/* Deployment configuration, read from config.json hosted next to the add-in (no rebuild needed to change it). */

export type AuthMode = "token" | "oauth" | "proxy";

export interface AppConfig {
  /** token: each user pastes a Permanent Token. oauth: each user signs in to Bynder. proxy: organisation backend handles credentials. */
  authMode: AuthMode;
  /** Bynder portal, e.g. company.bynder.com. Required for token and oauth; optional prefill for token. */
  bynderDomain: string;
  /** OAuth client id of the Bynder OAuth app (oauth mode). */
  oauthClientId: string;
  /** Base URL of the organisation backend that forwards /api/v4/* to Bynder (proxy mode). */
  proxyUrl: string;
  /** UI language: "auto" (Office display language, then OS/browser language) or a code such as "en" or "nb". */
  language: string;
}

const DEFAULTS: AppConfig = {
  authMode: "token",
  bynderDomain: "",
  oauthClientId: "",
  proxyUrl: "",
  language: "auto",
};

export async function loadAppConfig(): Promise<AppConfig> {
  try {
    const res = await fetch("config.json", { cache: "no-store" });
    if (res.ok) return { ...DEFAULTS, ...(await res.json()) };
  } catch {
    /* fall through to defaults */
  }
  return DEFAULTS;
}

export function cleanDomain(domain: string): string {
  return domain
    .trim()
    .replace(/^https?:\/\//, "")
    .replace(/\/+$/, "");
}
