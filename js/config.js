/*
 * Deployment configuration (PUBLIC values only).
 * The OAuth Client ID is not a secret: it is visible in the browser by design.
 * Never put a client secret, API key, password or access token in this file.
 * The same Client ID works on every origin listed under "Authorized JavaScript origins"
 * in Google Cloud Console (localhost, GitHub Pages, etc.); no per-site change is needed.
 */
window.APP_CONFIG = Object.freeze({
  GOOGLE_CLIENT_ID: "342542946406-t9c9pj2phmfpr96ik3a9eh35dbj1g5ee.apps.googleusercontent.com" // e.g. "123456789-abcdefg.apps.googleusercontent.com"
});
