/* Bynder REST API client (Permanent Token auth). */

export interface BynderConfig {
  domain: string; // e.g. "mycompany.bynder.com"
  token: string; // Permanent Token
}

export interface BynderAsset {
  id: string;
  name: string;
  thumbnailUrl: string;
  imageUrl: string; // URL used when inserting into the document
}

const STORAGE_KEY = "bynder-config";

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

export function loadConfig(): BynderConfig | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? (JSON.parse(raw) as BynderConfig) : null;
  } catch {
    return null;
  }
}

export function saveConfig(config: BynderConfig): void {
  localStorage.setItem(STORAGE_KEY, JSON.stringify(config));
}

export function clearConfig(): void {
  localStorage.removeItem(STORAGE_KEY);
}

function baseUrl(domain: string): string {
  const clean = domain.trim().replace(/^https?:\/\//, "").replace(/\/+$/, "");
  return `https://${clean}`;
}

/** Fetch image assets from a collection via /api/v4/media/?collectionId=... */
export async function fetchCollectionAssets(
  config: BynderConfig,
  collectionId: string,
  page = 1,
  limit = 24
): Promise<BynderAsset[]> {
  const params = new URLSearchParams({
    collectionId: collectionId.trim(),
    type: "image",
    limit: String(limit),
    page: String(page),
  });
  const res = await fetch(`${baseUrl(config.domain)}/api/v4/media/?${params}`, {
    headers: { Authorization: `Bearer ${config.token}` },
  });
  if (res.status === 401 || res.status === 403) {
    throw new Error("Bynder avviste tokenet (401/403). Sjekk Permanent Token og rettigheter.");
  }
  if (!res.ok) {
    throw new Error(`Bynder svarte med ${res.status} ${res.statusText}`);
  }
  const items: any[] = await res.json();
  return items.map((m) => {
    const t = m.thumbnails ?? {};
    return {
      id: m.id,
      name: m.name ?? m.id,
      thumbnailUrl: t.thul ?? t.mini ?? t.webimage,
      imageUrl: resizedUrl(m, t.webimage ?? t.thul ?? t.mini),
    };
  });
}
