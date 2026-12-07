GHSS NASEER KILLI - ATTENDANCE WEB APP + GITHUB PWA

IMPORTANT FIX
The GitHub version now ALWAYS attempts a real Apps Script login first.
It does not trust navigator.onLine for the first login, because that browser
flag can be inaccurate on some phones/networks. Local offline login is used
only after the server request fails and only if this same GitHub site/device
already completed a successful online login.

FILES
- Code.gs: complete Apps Script backend, including doGet and doPost API bridge.
- index.html: complete attendance UI for Apps Script Index.html and GitHub Pages.
- api-bridge.js: GitHub Pages compatibility layer for existing google.script.run calls.
- service-worker.js: offline app shell cache.
- manifest.json and icon.svg: installable PWA files.

A) GOOGLE APPS SCRIPT URL
1. Open the Google Sheet attached to the attendance system.
2. Open Extensions > Apps Script.
3. Replace Code.gs with the Code.gs in this package.
4. Create/open the HTML file named exactly Index (Apps Script displays it as Index.html).
5. Paste the package index.html contents into that Index file and Save.
6. Run setupAttendanceSystem once from Apps Script and approve permissions if prompted.
7. Deploy > Manage deployments > Edit (pencil) > New version > Deploy.
8. Execute as: Me. Who has access: Anyone (or the access policy approved by your organization).
9. Open the deployed /exec URL and test login.

B) GITHUB PAGES
1. Upload these five files to the ROOT of the GitHub repository, replacing old files:
   index.html, api-bridge.js, service-worker.js, manifest.json, icon.svg
2. Keep the Code.gs backend deployed at the same Apps Script /exec URL configured
   in api-bridge.js. If the deployment URL changes, update API_URL in api-bridge.js.
3. In GitHub Pages, open the HTTPS site (not a local file and not HTTP).
4. While internet is available, perform the FIRST successful login from the GitHub
   Pages site itself on each browser/device. Logging in at script.google.com does
   NOT create offline credentials for github.io because browser storage is separate.
5. Once logged in online, open the classes/reports/dashboard that should be cached.
6. Later, offline login is available on that same device/browser only. Offline
   principal data is read-only and shows only previously cached data.

LOGIN / NETWORK NOTES
- First login on GitHub Pages requires internet and a reachable Apps Script deployment.
- Apps Script deployment must be accessible to the intended users. If the iframe
  request times out, check deployment access and that API_URL ends in /exec.
- The bridge gives the server up to 18 seconds to respond. If it cannot reach the
  server, it tries the locally saved offline login for that GitHub origin.
- Apps Script URL and GitHub Pages URL have separate browser storage. A login on
  the Apps Script URL does not count as a GitHub Pages online login.
- Offline attendance is queued on the device and syncs after a fresh online login.
  Do not clear site data or uninstall before pending attendance has synced.
- Test on one device and a copy of the spreadsheet before school-wide use.
