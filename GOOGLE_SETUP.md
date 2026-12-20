# Google setup (one time, free)

1. Go to https://console.cloud.google.com and create a project (e.g. "Branch Mailer").
2. **APIs & Services > Library**: search "Gmail API" and click **Enable**.
3. **APIs & Services > OAuth consent screen**: choose *Internal* if you use Google Workspace (only your organisation can sign in), otherwise *External*. Fill in app name and support email. Add the scopes `https://www.googleapis.com/auth/gmail.send` and `https://www.googleapis.com/auth/userinfo.email` (the second only lets the app show which account is signed in). For External apps in "Testing" mode, add each user's Gmail under **Test users**.
4. **Credentials > Create credentials > OAuth client ID > Web application**. Under **Authorized JavaScript origins** add the exact address where the app runs: `http://localhost:8000` for local use and `https://YOUR-USERNAME.github.io` for GitHub Pages (no path, no trailing slash). No redirect URI is needed.
5. Copy the **Client ID** (ends in `.apps.googleusercontent.com`) and paste it once into `js/config.js` as `GOOGLE_CLIENT_ID`. Employees never enter it. It is public, not a secret, and the same value works on every authorized origin (localhost, GitHub Pages, your own domain); just make sure each origin is listed in step 4. Never create or share a client secret; this app does not use one.

**Workspace admin approval:** if sign-in says the app is blocked, a Workspace admin must allow it under Admin console > Security > API controls > App access control (trust the Client ID). `gmail.send` is a sensitive scope: External apps in Testing mode work for listed test users (tokens may expire after 7 days); publishing publicly requires Google verification.

Gmail's sending limits apply (about 500 emails/day for personal accounts, 2,000 for Workspace). Files must stay under ~25 MB per email.
