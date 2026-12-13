# Movie Time — enhanced

A personal cinema journal (plain HTML/CSS/JS, no build step). Based on `archive/theatre`; every original feature is kept.

## Files
| File | Purpose |
|---|---|
| `index.html`, `styles.css`, `enhance.css`, `app.js` | The app. `enhance.css` adds dark mode, the detail sheet, insights and iPhone polish. |
| `Code.gs` | Google Sheets receiver (paste into Apps Script from your Sheet). |
| `manifest.json`, `service-worker.js` | Installable app and offline support. |
| `apple-touch-icon.png` (180px), `icon-512.png`, `logo.svg` | Logo files. |
| `palette.css` | Original file, unchanged. It was never linked in the original and still isn't. |

## Run
Serve this folder from any static host (for example `python -m http.server 8000`). The service worker needs http(s). On iPhone open the URL in Safari, then Share → Add to Home Screen.

## Google Sheets sync (optional)
1. In your Sheet, open Extensions → Apps Script and paste `Code.gs`.
2. Run `setup()`. It creates the Movies and Watchlist tabs and a random SYNC_TOKEN, and prints the token in the log.
3. Deploy → Web app (Execute as Me, access Anyone). Paste the `/exec` URL and the token into the app's Settings.
4. Optional: run `installIcon()` and `setAppUrl('https://your-site/')` to brand the status page you see when you open the `/exec` URL.

Sync is one-way: the browser overwrites the two tabs on each change. Treat the token as a secret.

## Data
All data is stored in your browser. Use Settings → Export JSON or CSV for backups, and Import backup to restore.
