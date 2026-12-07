GHSS NASEER KILLI - OFFLINE ATTENDANCE PWA (FINAL PATCH)

IMPORTANT
This package is based on the Code.gs and Index.html supplied in this conversation.
The GitHub bridge has been patched to accept Apps Script postMessage responses
that arrive from a nested Google HtmlService iframe. Earlier it rejected those
responses by requiring event.source === the named iframe window.

FILES
1. Code.gs       -> Paste into the Apps Script project's Code.gs
2. Index.html    -> Create/replace Apps Script HTML file named exactly Index
3. index.html    -> GitHub Pages copy of the same interface (duplicate of Index.html)
4. api-bridge.js -> GitHub Pages Apps Script bridge + offline queue/cache
5. service-worker.js
6. manifest.json
7. icon.svg

APPS SCRIPT INSTALL
1. Open the Google Sheet that stores attendance data.
2. Extensions > Apps Script.
3. Replace Code.gs with this package's Code.gs.
4. Create an HTML file named Index (without .html in Apps Script editor) and paste
   this package's Index.html.
5. Save all files.
6. Deploy > Manage deployments > Edit (pencil) > New version > Deploy.
7. Web app settings: Execute as Me; Who has access Anyone (if permitted by your
   school's Google Workspace policy).
8. Copy the Web app /exec URL. It must match API_URL at the top of api-bridge.js.
   Current configured URL:
   https://script.google.com/macros/s/AKfycbw3s-QLlQ72C1dNOqghvE_rlRlS3fGh4Q4wl4fvYzhyF7mdGsK_PgJa7Zt6ApH6o1Suog/exec

GITHUB PAGES INSTALL
1. Upload/replace these files in the ROOT of the GitHub Pages repository:
   index.html, api-bridge.js, service-worker.js, manifest.json, icon.svg
2. Do not upload Code.gs as a replacement for index.html. Code.gs belongs in Apps Script.
3. Wait for GitHub Pages deployment to finish.
4. Open the GitHub Pages HTTPS URL, hard refresh, and test online login.

FIRST LOGIN / OFFLINE
- The first login on each browser/device must be online while using the GitHub Pages URL.
- Google Apps Script URL login does not create GitHub Pages local offline credentials;
  the two origins have separate browser storage.
- After a successful GitHub Pages online login, this bridge stores a local offline
  password verifier on that device. It is a convenience unlock, not a replacement
  for server authentication.
- Offline Principal data is only the last data cached on that same device. It is
  read-only until online again.
- Attendance submitted offline is queued in IndexedDB and syncs after a fresh
  successful online login. Do not clear site data/uninstall before it syncs.

TEST BEFORE SCHOOL-WIDE USE
This package has not been live-tested against your Google Sheet or GitHub account.
Test on one device first: online teacher login, online principal login, load a class,
mark a test attendance, turn internet off and verify queue, turn internet on and log
in again, then confirm the batch appears in the Google Sheet.
If login still times out, verify the deployed /exec URL is identical to API_URL and
that the deployment is accessible to Anyone. Never share passwords or login sheet data.
