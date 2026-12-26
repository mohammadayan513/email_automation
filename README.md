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

## Workflow (v2: records in the email body)
1. Upload the Excel file and pick the prefix column (values like `K-ayan`; prefix = text before the first hyphen, uppercased).
2. **Branch Email Mapping**: enter each prefix's recipient email once. It is saved in this browser's localStorage and reused for later files. Settings are per browser/device.
3. **Email 1** and **Email 2**: each has its own subject, CC, message (all saved in localStorage) and prefix checkboxes. The same prefix may be ticked in both, producing two separate emails.
4. **Preview emails**, then **Send all** and confirm. Each email contains the message plus an HTML table of only that prefix's rows (no attachments). Type `{table}` in the message to place the table before your closing lines.
5. Statuses: Pending / Sending / Sent (only when Gmail returns a message ID) / Failed. **Retry failed only** never resends successful emails.
Excel records are never stored; only mappings, templates and the sign-in marker use localStorage.

## Email layout (v3)
Each email template has: Subject, CC, Message (above the table), a Signature/Disclaimer box (below the table; paste your Gmail signature to keep bold/italic/colours, it is cleaned before use) and a **Columns to show** checklist (remembered by column name). The table has a blue header, black borders and shows cells exactly as formatted in Excel (e.g. 26%, 70,935). Excel cell colours/highlights and merged headers are not copied.

## Multiple recipients, CC and Save Settings (v4)
Each prefix can have several recipient addresses (edit any address, **✕** removes, **+ Add** adds); one email per prefix is sent to all of them. Each email template has its own CC list the same way. Everything autosaves to localStorage and is reloaded for later files; **Save Settings** re-saves and confirms, and warns about invalid addresses (which block sending). Only mappings, templates and the sign-in marker (email + expiry) are stored; never Excel records or access tokens.

## Margin workflow (v5)
1. **Settings** (saved in the browser): margin threshold (default 30%) and a sample Excel template (stored in IndexedDB; only its headings/order are used).
2. Upload the raw Excel. *Net Equity* and *Total Open Position* are found by heading (suffixes like "H.A" allowed); if several or none match, you are asked. Bracketed values such as `(1,250.50)` are negative.
3. Margin % = Net Equity / Total Open Position x 100 is calculated for every row (unrounded value kept). It overwrites the values of the file's own margin column (*Margin Utilized (%)*, else *Margin Percentage* / *Margin*) and keeps its heading; a *Margin Percentage* column is added only if none exists. Qualified rows with no valid prefix are listed under **View records** (with the selected code column). Emails show it rounded to a whole number. Only rows with margin != 0 and <= threshold (unrounded; default 30) qualify: negative margins are included, exactly 0% and anything above the threshold are excluded; rows with zero/missing open position or net equity are flagged and not emailed.
4. Prefixes and counts come from qualifying rows only. Each prefix has its own recipients and CC. The email table uses the sample template's columns in its order; unmatched columns are asked.
5. Two independent email templates, preview, send, per-prefix status, retry failed only.

The prefix is always everything before the last hyphen of the branch code (`l-ali` -> `L`, `l-lhs-lahore` -> `L-LHS`, `l-lhs-lhr-lahore` -> `L-LHS-LHR`); there is no setting for it.

**View records** (next to the "no valid code" message) lists the qualifying rows whose branch code gives no prefix, with the selected code column's value. Type a prefix for each row and press Enter, or click a word of the code to use the code up to that word; rows with the same code are filled together. Rows left empty are not emailed.

## Remembered choices and extras (v6)
Saved in this browser (localStorage), so they are asked only once: prefixes ticked for Email 1 / Email 2, the branch code column, sample-template column choices (including "Leave empty" for columns not in the raw file), and prefixes typed manually for rows with no valid code (remembered by the code value, or by the *Code* column when the code is blank). Within each prefix's email, rows with the same name/code value (e.g. `I - GHULAM BASIT`) are placed together. A rotating notice bar and favicon are built in (no extra files).

## Layout (v7)
Settings (margin threshold, sample template, delete saved data) open from the **Settings** button in the header as a side panel. Step 2 shows the qualifying-records summary as point cards (with a breakdown of why rows were flagged) and the detected prefixes as chips. The two templates are now the **Main Email** and, in a collapsible side panel, an optional **Alternative Email** (same fields, saved separately).

## Side column (v8)
Secondary items sit in a sticky side column: the Gmail account, Notices (records without a valid prefix with a View records button, flagged rows with reasons) and the optional Alternative Email. The Main Email stays in the main column. "The Signature" tab on the right edge is built into index.html.
