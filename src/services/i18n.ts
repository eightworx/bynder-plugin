/* global navigator */
/* UI strings. Language: config.json "language", else Office display language, else OS/browser language, else English. */

const en = {
  noImages: "No images found in this collection.",
  inserted: "Inserted “{name}”.",
  proxyMissing: "Configuration error: proxyUrl is missing in config.json.",
  signIn: "Sign in with Bynder",
  signOut: "Sign out",
  domainLabel: "Bynder domain (e.g. company.bynder.com)",
  tokenLabel: "Permanent Token",
  save: "Save",
  changeToken: "Change token / domain",
  collectionLabel: "Collection ID",
  fetch: "Load",
  loading: "Loading images…",
  loadMore: "Load more",
  authRejected: "Bynder rejected the request (401/403). Check access and sign in again.",
  httpError: "Bynder responded with {status} {statusText}",
  readFailed: "Could not read image data.",
  fetchFailed: "Could not fetch the image (network or CORS blocked).",
  downloadFailed: "Image download failed: {status} {statusText}",
  docLocked: "The document is locked or read-only. Remove the protection and try again.",
  badLocation: "The image cannot be inserted here. Place the cursor in the document body.",
  officeError: "Office error {code}: {message}",
  oauthNotConfigured:
    "OAuth is not configured (bynderDomain and oauthClientId are missing in config.json).",
  oauthFailed: "Bynder sign-in failed ({status}).",
  dialogFailed: "Could not open the sign-in window: {message}",
  signInCancelled: "Sign-in was cancelled.",
  signInRejected: "Bynder rejected the sign-in: {error}",
  signInInvalidState: "Invalid sign-in response (state).",
  signInNoCode: "Sign-in returned no code.",
  mustSignIn: "You need to sign in to Bynder.",
  sessionExpired: "Your session has expired. Sign in again.",
};

export type StringKey = keyof typeof en;

const nb: Record<StringKey, string> = {
  noImages: "Ingen bilder funnet i denne samlingen.",
  inserted: "Satt inn «{name}».",
  proxyMissing: "Konfigurasjonsfeil: proxyUrl mangler i config.json.",
  signIn: "Logg inn med Bynder",
  signOut: "Logg ut",
  domainLabel: "Bynder-domene (f.eks. firma.bynder.com)",
  tokenLabel: "Permanent Token",
  save: "Lagre",
  changeToken: "Bytt token / domene",
  collectionLabel: "Collection-ID",
  fetch: "Hent",
  loading: "Henter bilder…",
  loadMore: "Last flere",
  authRejected: "Bynder avviste forespørselen (401/403). Sjekk tilgang og logg inn på nytt.",
  httpError: "Bynder svarte med {status} {statusText}",
  readFailed: "Kunne ikke lese bildedata.",
  fetchFailed: "Kunne ikke hente bildet (nettverk eller CORS-blokkering).",
  downloadFailed: "Bildenedlasting feilet: {status} {statusText}",
  docLocked: "Dokumentet er låst eller skrivebeskyttet. Opphev beskyttelsen og prøv igjen.",
  badLocation: "Bildet kan ikke settes inn her. Plasser markøren i selve dokumentteksten.",
  officeError: "Office-feil {code}: {message}",
  oauthNotConfigured:
    "OAuth er ikke konfigurert (bynderDomain og oauthClientId mangler i config.json).",
  oauthFailed: "Bynder-innlogging feilet ({status}).",
  dialogFailed: "Kunne ikke åpne innloggingsvinduet: {message}",
  signInCancelled: "Innloggingen ble avbrutt.",
  signInRejected: "Bynder avviste innloggingen: {error}",
  signInInvalidState: "Ugyldig innloggingssvar (state).",
  signInNoCode: "Innloggingen ga ingen kode.",
  mustSignIn: "Du må logge inn på Bynder.",
  sessionExpired: "Innloggingen er utløpt. Logg inn på nytt.",
};

/** Add a language: copy `nb`, translate, and register it here with its language code. */
const languages: Record<string, Record<StringKey, string>> = { en, nb };

let current: Record<StringKey, string> = en;

function resolve(tag: string | undefined): string | undefined {
  if (!tag) return undefined;
  const code = tag.toLowerCase().split(/[-_]/)[0];
  const normalized = code === "no" || code === "nn" ? "nb" : code; // Norwegian variants -> Bokmål
  return languages[normalized] ? normalized : undefined;
}

/**
 * Pick the UI language. `configured` comes from config.json ("auto" or a code like "en"/"nb");
 * `officeLanguage` is Office.context.displayLanguage.
 */
export function initLanguage(
  configured: string | undefined,
  officeLanguage: string | undefined
): string {
  const code =
    (configured && configured !== "auto" ? resolve(configured) : undefined) ??
    resolve(officeLanguage) ??
    resolve(typeof navigator !== "undefined" ? navigator.language : undefined) ??
    "en";
  current = languages[code];
  return code;
}

export function t(key: StringKey, vars: Record<string, string | number> = {}): string {
  return current[key].replace(/\{(\w+)\}/g, (_, k) => String(vars[k] ?? ""));
}
