# My Learnings — PWA Podcast Player

A personal podcast player for your OneDrive learning series. It signs in to
your Microsoft account, reads the **`Skills/My Learnings`** folder in
OneDrive, treats **each subfolder as a series** and **each audio file inside
as an episode**, and plays them like a podcast app — resume, speed control,
offline downloads, lock-screen controls.

New topic folders appear automatically. Nothing to re-upload, ever: the audio
stays in your OneDrive and streams from there.

- Vanilla HTML/CSS/JS, **no build step, no CDN libraries**
- OAuth 2.0 authorization code flow with PKCE, implemented by hand
- Read-only OneDrive access (`Files.Read`)
- Installable PWA (iPhone: Safari → Add to Home Screen)

```
index.html            app shell / views
styles.css            dark podcast UI
config.js             ← the only file you edit (client ID + folder path)
auth.js               Microsoft sign-in (PKCE), token refresh
graph.js              Microsoft Graph: series, episodes, downloads
app.js                player, library, offline cache, Media Session
sw.js                 service worker (app-shell cache)
manifest.webmanifest  PWA manifest
icons/                app icons
```

---

## Step 1 — Register the Azure app (one time, ~5 minutes)

This gives the app permission to ask *you* to sign in and read your OneDrive.
It is free and only your account can use it.

1. Go to <https://portal.azure.com> and sign in with the Microsoft account
   that owns the OneDrive (**alessandrobam@hotmail.com**).
   - If the portal asks you to create an Azure subscription or a directory,
     you can skip/decline paid offers — app registration itself is free.
     Personal accounts get a default directory automatically.
2. Search for **Microsoft Entra ID** and open it.
3. In the left menu, open **App registrations** → **New registration**.
4. Fill in:
   - **Name:** `My Learnings PWA` (anything you like)
   - **Supported account types:** **Personal Microsoft accounts only**
     (this is the "consumers" option — important, the app is configured
     for it)
   - **Redirect URI:** platform **Single-page application (SPA)**, URI =
     the exact URL where the app will live. For GitHub Pages that is:
     `https://<your-github-username>.github.io/<repo-name>/`
     (note the trailing slash — it must match exactly)
5. Click **Register**.
6. On the app's **Overview** page, copy the **Application (client) ID**.
7. Open **`config.js`** in this folder and replace
   `REPLACE_WITH_AZURE_CLIENT_ID` with that ID.
8. (Recommended) In the Azure app, open **API permissions** →
   **Add a permission** → **Microsoft Graph** → **Delegated permissions** →
   add **`Files.Read`** and **`User.Read`**. The app also requests
   `offline_access` at sign-in so you stay signed in; that one doesn't need
   to be pre-added.

> If you later move the app to a different URL, add the new URL under
> **Authentication → Single-page application → Redirect URIs** in the Azure
> app. The redirect URI must match the deployed URL exactly, including the
> trailing slash and any repo-name path.

## Step 2 — Deploy to GitHub Pages

1. Create a new GitHub repository, e.g. `my-learnings`
   (public is fine — the app contains no secrets; your OneDrive still
   requires your sign-in. A private repo also works with GitHub Pages on
   paid plans).
2. Upload **the contents of this folder** to the repo root
   (`index.html` must be at the root, not inside a subfolder).
   The included empty `.nojekyll` file tells GitHub Pages to serve the
   files as-is.
3. In the repo: **Settings → Pages → Build and deployment**:
   Source = **Deploy from a branch**, Branch = **main**, folder = **/ (root)**.
   Save.
4. After a minute the app is live at
   `https://<your-github-username>.github.io/my-learnings/`.
5. Make sure that exact URL (with trailing slash) is the redirect URI in
   Azure (Step 1.4) and the client ID is in `config.js`. If you edited
   `config.js` after uploading, commit the change.

### Alternative hosts (same files, no changes)

- **Netlify:** drag this folder onto <https://app.netlify.com/drop>, then use
  the generated `https://<site>.netlify.app/` URL as the Azure redirect URI.
- **Cloudflare Pages:** create a Pages project and upload this folder
  (direct upload), then use the `https://<project>.pages.dev/` URL as the
  Azure redirect URI.

## Step 3 — Install on your iPhone

1. Open the deployed URL in **Safari** (must be Safari for install).
2. Sign in with your Microsoft account and approve the read-only OneDrive
   permission. Your series should appear.
3. Tap **Share** → **Add to Home Screen** → **Add**.
4. Launch **Learnings** from the home screen — it runs full-screen like a
   native app, with lock-screen playback controls.

## Using it

- **Library** lists every folder under `Skills/My Learnings` as a series.
  Pull down or tap ↻ to refresh after adding a new topic.
- **Episodes** play in natural filename order (Chapter 1, 2, … 10).
  Tap an episode to play; progress, resume position, and played state are
  remembered on the device.
- **Player:** seek bar with buffered indicator, −15s / +30s skip,
  previous/next episode, auto-advance, speed 0.75×–2×.
- **Offline:** tap the download icon on an episode (or **Download** in the
  player) to store it on the phone; downloaded episodes show a green badge
  and play without a connection. Tap the badge to remove a download.
  The library footer shows download count and device storage used.
- **Sign out** is in the library header.

## Configuration (`config.js`)

| Setting | Meaning |
|---|---|
| `clientId` | Azure Application (client) ID |
| `authority` | `https://login.microsoftonline.com/consumers` (personal accounts) |
| `scopes` | `Files.Read`, `User.Read`, `offline_access` |
| `rootFolderPath` | OneDrive folder containing the series, e.g. `Skills/My Learnings` |
| `audioExtensions` | File types treated as episodes |

## How it works / security notes

- Sign-in uses the OAuth 2.0 **authorization code flow with PKCE** against
  `login.microsoftonline.com/consumers`. No client secret exists or is
  needed (SPA platform). Tokens are stored in the browser's `localStorage`
  on your device and refreshed silently; sign-out clears them and ends the
  Microsoft session.
- Access is **read-only** (`Files.Read`). The app cannot modify or delete
  anything in OneDrive.
- Episode audio streams from OneDrive's pre-authenticated download URLs
  (range requests, so seeking works). If a URL expires mid-listen, the app
  fetches a fresh one and resumes at the same position.
- The service worker caches only the app shell. Graph API calls and audio
  streams are network-only; offline episodes live in a separate cache that
  only the download button writes to.
- Because the hosted files contain no secrets, a public GitHub repo is safe:
  anyone opening the URL still has to sign in with *their own* Microsoft
  account and would only ever see *their own* OneDrive.

## Troubleshooting

- **"Setup needed" on the sign-in screen** — `config.js` still has the
  placeholder client ID.
- **`AADSTS50011` redirect URI error** — the deployed URL doesn't exactly
  match a redirect URI in Azure. Check the trailing slash and repo name;
  add the exact URL under Authentication → Single-page application.
- **Sign-in works but library is empty** — check `rootFolderPath` in
  `config.js` matches the OneDrive folder path exactly (`Skills/My Learnings`),
  and that series folders contain audio files (`.m4a`, `.mp3`, …).
- **Asked to sign in again after a while** — refresh tokens for personal
  accounts eventually expire; just sign in again. Progress and downloads
  are kept.
- **Old version after updating files** — bump `SHELL_CACHE` in `sw.js`
  (e.g. `learnings-shell-v2`) when you change shell files, then reopen the app.
- **Downloads fail** — check free space on the phone; iOS may also evict
  web-app storage under storage pressure. Re-download when needed.
