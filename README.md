# DineFlow QR — Persistent Cloud Restaurant POS & Table QR System

## One-Time Setup per Restaurant Repository (No Terminal Needed)
1. Create a new Google Sheet -> **Extensions -> Apps Script**, paste `google_apps_script.gs`, click **Save**, run `authorizeScript` once, and **Deploy -> New deployment -> Web app** (`Execute as: Me`, `Who has access: Anyone`). Copy the `/exec` URL.
2. Open `config.js` in this repository and paste your `/exec` URL into `appsScriptUrl` (no passwords or secrets are ever stored in `config.js`).
3. Upload `index.html`, `404.html`, `config.js`, `.nojekyll`, `google_apps_script.gs`, and `README.md` to your GitHub repository and enable **Settings -> Pages -> Deploy from a branch (main / root)**.
4. Open your live GitHub Pages URL once to complete the One-Time Restaurant Setup.
5. Thereafter, opening the same repository URL on ANY device or browser automatically connects to that restaurant's Google Sheet and asks only for the Owner Password (never repeating setup!).
