# Bynder Assets – Word and PowerPoint add-in

Task pane add-in (React + TypeScript + Office.js) that lists images from a Bynder collection and inserts the one you click into the active Word document or PowerPoint slide.

## 1. Install in Bynder (get token and collection ID)

The add-in talks to the Bynder REST API (`/api/v4/media/`) with a **Permanent Token**. Nothing is installed inside Bynder itself.

1. Log in to your Bynder portal as a user that can see the collection.
2. Go to **Profile → Settings → Advanced settings → Portal settings** (menu names vary by portal version) and **generate a Permanent Token**. Copy it right away – it is shown once. The token has the same rights as your user. Treat it like a password.
3. Find the **collection ID**: open the collection in Bynder and copy the ID from the URL, or call `GET https://<your-domain>/api/v4/collections/` with the token.
4. Note your portal domain, e.g. `company.bynder.com`.
5. If requests are blocked by CORS in the task pane, ask your Bynder admin to allow the add-in origin (`https://localhost:3000` for dev, or your production URL).

## 2. Install in Office (Word and PowerPoint)

### Prerequisites
Node.js 18+, Word or PowerPoint (desktop or web), and a Microsoft 365 account.

### Run locally (development)
```bash
npm install
npm start          # builds, starts https://localhost:3000 and sideloads into Word desktop
npm run start:ppt  # same, but sideloads into PowerPoint desktop
```
The first run asks to install a trusted localhost certificate – accept it. Stop with `npm run stop`.

### Sideload manually
- **Word/PowerPoint on the web:** Insert → Add-ins → Upload My Add-in → choose `manifest.xml`.
- **Mac:** copy `manifest.xml` to `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (Word) and/or `~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/` (PowerPoint), create the folder if missing, and restart the app. Then Insert → My Add-ins → Developer Add-ins.
- **Windows (Word and PowerPoint):** share a folder containing `manifest.xml`, add it under File → Options → Trust Center → Trusted Add-in Catalogs, then Insert → My Add-ins → Shared Folder.

### Deploy for your organisation
1. Build with your hosting URL: `ADDIN_URL=https://addin.example.com npm run build` (the build fails without it). This rewrites all `localhost` URLs in `manifest.xml`. Upload `dist/` to that host and use `dist/manifest.xml` for step 2.
2. Microsoft 365 admin center → **Settings → Integrated apps → Upload custom apps** → upload `manifest.xml`, and assign users.

## Enterprise rollout (all users)

Current state is a working prototype. To make it work for every user in the organisation:

1. **Hosting.** Serve `dist/` from a permanent HTTPS address (e.g. Azure Static Web Apps or an internal web server). Build with `ADDIN_URL` as above. Review `SupportUrl`, `AppDomains` and the description in `manifest.xml` (the Id is already unique).
2. **Authentication (open decision, not yet built).** Today each user pastes their own Permanent Token, which is kept in browser storage and carries that user's full rights. Not suitable for broad rollout. Pick one:
   - **OAuth 2.0 per user:** register an OAuth app in Bynder; users sign in with their own account via an Office dialog, so Bynder permissions apply as normal.
   - **Shared service token behind a small backend** (e.g. Azure Function): the token never reaches the client, and everyone sees the same assets.
3. **CORS.** The Bynder API and image CDN may block calls from the task pane. A backend proxy solves this; otherwise ask Bynder to allow the add-in origin. Test against your portal.
4. **Deployment.** Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps → `dist/manifest.xml`, assign users or everyone. Works in Word and PowerPoint on Windows, Mac and web. Not supported: mobile/iPad and Office versions without Microsoft 365.
5. **Image size.** Enable Dynamic Asset Transformation in Bynder, otherwise only the `webimage` derivative is used.

## Use
1. Open the task pane (Home → **Bynder Assets**) in Word or PowerPoint.
2. Enter your Bynder domain and Permanent Token (stored in the task pane's local storage), then Save.
3. Enter the collection ID and click **Hent**.
4. Place the cursor in the Word document, or select a slide in PowerPoint and click an image to insert it. If the document is locked or read-only, an error message is shown.

## Image size
Inserted images are limited to 1920×1080 (aspect ratio kept) using Bynder Dynamic Asset Transformation when the portal has it enabled; otherwise the portal's `webimage` derivative is used. The originals are never downloaded. Change `MAX_WIDTH` / `MAX_HEIGHT` in `src/services/bynder.ts`.

## Project layout
- `src/services/bynder.ts` – Bynder API client
- `src/services/insertImage.ts` – URL → Blob → Base64 → `setSelectedDataAsync` (Image)
- `src/taskpane/components/App.tsx` – UI
