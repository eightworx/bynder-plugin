/* global localStorage, fetch, URLSearchParams */
/* Bynder REST API client. */

import { cleanDomain } from "./config";

/** How to reach Bynder: base URL plus an optional Authorization header (none when an organisation backend handles credentials). */
export interface BynderConnection {
  baseUrl: string;
  getAuthHeader: () => Promise<string | undefined>;
}

export interface BynderAsset {
  id: string;
  name: string;
  thumbnailUrl: string;
  imageUrl: string; // URL used when inserting into the document
}

/* ---- Permanent Token credentials (authMode "token") ---- */

export interface TokenCredentials {
  domain: string; // e.g. "mycompany.bynder.com"
  token: string; // Permanent Token
}

const STORAGE_KEY = "bynder-config";

export function loadToken(): TokenCredentials | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? (JSON.parse(raw) as TokenCredentials) : null;
  } catch {
    return null;
  }
}

export function saveToken(c: TokenCredentials): void {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(c));
}

export function clearToken(): void {
  localStorage.removeItem(STORAGE_KEY);
}

export function tokenConnection(c: TokenCredentials): BynderConnection {
  return {
    baseUrl: `https://${cleanDomain(c.domain)}`,
    getAuthHeader: async () => `Bearer ${c.token}`,
  };
}

/* ---- Assets ---- */

/** Max size of inserted images. Applied via Bynder Dynamic Asset Transformation (fit = keep aspect ratio). */
export const MAX_WIDTH = 1920;
export const MAX_HEIGHT = 1080;

function resizedUrl(m: any, fallback: string): string {
  // transformBaseUrl is returned by Bynder when Dynamic Asset Transformation is enabled on the portal.
  if (m.transformBaseUrl) {
    const sep = m.transformBaseUrl.includes("?") ? "&" : "?";
    return `${m.transformBaseUrl}${sep}io=transform:fit,width:${MAX_WIDTH},height:${MAX_HEIGHT}`;
  }
  return fallback; // webimage derivative (never the original)
}

/** Fetch image assets from a collection via /api/v4/media/?collectionId=... */
export async function fetchCollectionAssets(
  conn: BynderConnection,
  collectionId: string,
  page = 1,
  limit = 24
): Promise<{ assets: BynderAsset[]; hasMore: boolean }> {
  const params = new URLSearchParams({
    collectionId: collectionId.trim(),
    type: "image",
    limit: String(limit),
    page: String(page),
  });
  const auth = await conn.getAuthHeader();
  const res = await fetch(`${conn.baseUrl.replace(/\/+$/, "")}/api/v4/media/?${params}`, {
    headers: auth ? { Authorization: auth } : {},
  });
  if (res.status === 401 || res.status === 403) {
    throw new Error("Bynder avviste innloggingen (401/403). Sjekk tilgang og logg inn på nytt.");
  }
  if (!res.ok) {
    throw new Error(`Bynder svarte med ${res.status} ${res.statusText}`);
  }
  const items: any[] = await res.json();
  const assets = items
    .map((m) => {
      const t = m.thumbnails ?? {};
      const fallback = t.webimage ?? t.thul ?? t.mini;
      return {
        id: m.id,
        name: m.name ?? m.id,
        thumbnailUrl: t.thul ?? t.mini ?? t.webimage,
        imageUrl: fallback || m.transformBaseUrl ? resizedUrl(m, fallback) : undefined,
      };
    })
    .filter((a): a is BynderAsset => Boolean(a.thumbnailUrl && a.imageUrl)); // skip assets with no usable derivative
  return { assets, hasMore: items.length === limit };
}
