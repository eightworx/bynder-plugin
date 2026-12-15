# Bynder Assets – Word and PowerPoint add-in

Task pane add-in (React + TypeScript + Office.js) that lists images from a Bynder collection and inserts the one you click into the active Word document or PowerPoint slide. Inserted images are capped at 1920×1080.

Your organisation chooses how users authenticate to Bynder (section 3). This is a deployment setting in `config.json`; no code changes or rebuild are needed to switch.

## 1. Build and host

Prerequisites: Node.js 18+.

```bash
npm install
ADDIN_URL=https://addin.example.com npm run build
```

- Upload the contents of `dist/` to the HTTPS address given in `ADDIN_URL` (any static host, e.g. Azure Static Web Apps or an internal web server).
- The build rewrites every `localhost` URL in `manifest.xml`. It fails if `ADDIN_URL` is not set.
- Review `SupportUrl` and the description in `manifest.xml` for your organisation.

## 2. Install in Office (Word and PowerPoint)

### Everyone in the organisation
Microsoft 365 admin center → **Settings → Integrated apps → Upload custom apps** → upload `dist/manifest.xml` → assign users or the whole organisation. The add-in appears under Home → **Bynder Assets** in Word and PowerPoint on Windows, Mac and the web. Mobile/iPad and Office versions without Microsoft 365 are not supported.

### Single user (sideloading)
- **Word/PowerPoint on the web:** Insert → Add-ins → Upload My Add-in → choose `manifest.xml`.
- **Mac:** copy `manifest.xml` to `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (Word) and/or `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/` (PowerPoint), create the folder if missing, and restart the app. Then Insert → My Add-ins → Developer Add-ins.
- **Windows:** share a folder containing `manifest.xml`, add it under File → Options → Trust Center → Trusted Add-in Catalogs, then Insert → My Add-ins → Shared Folder.

### Local development
```bash
npm start          # builds, serves https://localhost:3000 and sideloads into Word desktop
npm run start:ppt  # same, for PowerPoint desktop
npm run stop
```
The first run asks to trust a localhost certificate.

## 3. Install in Bynder (choose an authentication mode)

Nothing is installed inside Bynder itself. Set `authMode` in `config.json` (hosted next to the add-in; edit it on the host, no rebuild). Change `bynderDomain`, `oauthClientId`, `proxyUrl` and `language` as needed.

| `authMode` | Who signs in | Use when |
|---|---|---|
| `token` | Each user pastes their own Bynder **Permanent Token** | Small teams, internal use |
| `oauth` | Each user signs in with their Bynder account (OAuth 2.0, PKCE) | Bynder permissions should apply per user |
| `proxy` | Nobody; your backend holds the credentials | Everyone sees the same assets, tokens never reach the client |

### `token`
```json
{ "authMode": "token", "bynderDomain": "company.bynder.com" }
```
1. In Bynder: Profile → Settings → Advanced settings → Portal settings → generate a **Permanent Token** (menu names vary by portal version). It has the same rights as the user. It is stored in the task pane's local storage.
2. The user enters domain (prefilled from `bynderDomain`) and token on first use.

### `oauth`
```json
{ "authMode": "oauth", "bynderDomain": "company.bynder.com", "oauthClientId": "<client id>" }
```
1. Ask your Bynder admin to register an OAuth app (authorization-code flow, public client/PKCE) with redirect URI `https://<your ADDIN_URL host>/callback.html` and scopes `offline asset:read collection:read`.
2. Put the client id in `config.json`. Users click **Logg inn med Bynder**; sign-in runs in an Office dialog and tokens refresh automatically.

### `proxy`
```json
{ "authMode": "proxy", "proxyUrl": "https://backend.example.com/bynder" }
```
Provide a backend (e.g. an Azure Function) that forwards `GET <proxyUrl>/api/v4/media/…` to `https://<portal>/api/v4/media/…` with its own credentials, and returns CORS headers for the add-in origin. The add-in sends no Authorization header in this mode.

### All modes need
- **Collection ID:** open the collection in Bynder and copy the ID from the URL, or call `GET /api/v4/collections/`.
- **CORS:** the Bynder API and image CDN must allow the add-in origin (`https://localhost:3000` for dev, your `ADDIN_URL` host in production). Otherwise use `proxy`.
- **Image size:** enable Dynamic Asset Transformation in Bynder to get true 1920×1080 downscaling. Without it, the portal's `webimage` derivative is used. Originals are never downloaded.

## Language

The add-in shows its interface in the user's language. Supported languages:

| Code | Language | Also used for |
|---|---|---|
| `en` | English | Fallback for every unsupported language |
| `nb` | Norwegian (Bokmål) | `nn` (Nynorsk) and `no` |

### How the language is chosen
The task pane picks the first match, in this order:

1. `language` in `config.json`, when it is set to a code such as `"en"` or `"nb"`.
2. The Office display language (`Office.context.displayLanguage`, e.g. `nb-NO`). This applies when `language` is `"auto"`, the default.
3. The OS/browser language (`navigator.language`).
4. English.

Only the language part of a code counts, so `nb-NO` and `nb` are the same. An unsupported value in `config.json` (e.g. `"sv"`) is skipped and detection continues from step 2.

Examples:

| `config.json` `language` | Office language | Result |
|---|---|---|
| `"auto"` | Norwegian (Bokmål or Nynorsk) | Norwegian |
| `"auto"` | Swedish | English (unless the OS language is Norwegian) |
| `"en"` | Norwegian | English |
| `"nb"` | English | Norwegian |

### What is translated
- **Task pane:** labels, buttons, status and error messages (`src/services/i18n.ts`).
- **Ribbon and add-in listing:** button label, tooltip, group name and description (`manifest.xml`, `bt:Override` for `nb-NO` and `nn-NO`). Office picks these from its own display language; `config.json` does not affect them.
- **Not translated:** the two short pages shown during OAuth sign-in (`src/auth/`), which are in English.

### Force one language for everyone
Edit `config.json` on the host. No rebuild needed:
```json
{ "language": "nb" }
```
Use `"auto"` to go back to automatic detection. Users get the change the next time they open the task pane.

### Add a language
1. In `src/services/i18n.ts`, copy the `nb` table, rename it (e.g. `sv`) and translate every value. TypeScript reports any missing key.
2. Register it in `languages`: `const languages = { en, nb, sv };`.
3. Keep `{placeholders}` such as `{name}` and `{status}` unchanged; they are filled in at runtime.
4. Optional: add `<bt:Override Locale="sv-SE" Value="…"/>` entries in `manifest.xml` for the ribbon strings and description.
5. Rebuild and redeploy (`npm run build`).

## Use
1. Open the task pane (Home → **Bynder Assets**) in Word or PowerPoint.
2. Sign in as configured above.
3. Enter the collection ID and click **Load** (**Hent** in Norwegian). Use **Load more** for large collections.
4. Place the cursor in the Word document, or select a slide in PowerPoint, and click an image. If the document is locked or read-only, an error message is shown.

## Project layout
- `config.json` – deployment settings (auth mode, domain, client id, proxy URL, language)
- `src/services/i18n.ts` – UI strings and language selection
- `src/services/bynder.ts` – Bynder API client, 1920×1080 cap
- `src/services/oauth.ts` – OAuth 2.0 PKCE sign-in via Office dialog
- `src/services/insertImage.ts` – URL → Blob → Base64 → `setSelectedDataAsync` (Image)
- `src/auth/` – dialog pages for OAuth (`login.html`, `callback.html`)
- `src/taskpane/components/App.tsx` – UI
