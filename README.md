# Branch Records Mailer
Static site: splits an Excel file by City ID and emails each branch its own workbook via the Gmail API. No server, no database; data stays in browser memory.

## Run locally
    cd branch-email-automation
    python3 -m http.server 8000      # or: npx serve
Open http://localhost:8000 (Google sign-in will not work from file://). Complete GOOGLE_SETUP.md and set `GOOGLE_CLIENT_ID` in `js/config.js` to enable sending.

## Deploy free on GitHub Pages
1. Create a GitHub repository and upload the contents of this folder.
2. Settings > Pages > Source: *Deploy from a branch* > `main` / root > Save.
3. Add `https://YOUR-USERNAME.github.io` to the OAuth client's Authorized JavaScript origins.

## Test
    npm i xlsx jszip && node test/test.js

## Sign-in memory
After signing in, the app remembers the account email for 7 days (stored in this browser's localStorage together with the expiry date; no tokens or passwords). After 7 days, or after "Sign out" / "Use another account", the user signs in again. Access tokens live in memory only.
