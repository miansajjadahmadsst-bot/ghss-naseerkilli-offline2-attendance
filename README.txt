GHSS Naseer Killi - GitHub Pages Offline PWA

FILES
- index.html: existing complete attendance + teacher/principal UI, with PWA bridge loaded.
- api-bridge.js: adapts existing google.script.run calls to the Apps Script doPost iframe API; stores snapshots and attendance queue in IndexedDB.
- service-worker.js: caches the app shell for offline opening.
- manifest.json + icon.svg: installable PWA metadata.
- Code.gs: existing Apps Script backend supplied in this chat.

DEPLOY
1. Upload index.html, api-bridge.js, service-worker.js, manifest.json and icon.svg to the ROOT of the GitHub Pages repository.
2. In Apps Script, keep the Code.gs backend, save it, and deploy a NEW VERSION of the Web App. Ensure the deployed URL is the same /exec URL configured in api-bridge.js and access is set appropriately for your school.
3. Open GitHub Pages over HTTPS while online. Sign in once as Teacher and once as Principal on each device, then open the classes/reports/dashboard needed so their latest data is cached. Install/add to home screen if desired.
4. Before the morning offline period, open the app once while online. Offline attendance is stored locally. When internet returns, sign out and perform a fresh online login; queued attendance will then sync.

IMPORTANT LIMITS
- First-time login cannot be verified without internet. Offline login works only after a successful online login on that same browser/device.
- Offline principal dashboard is read-only and shows the most recently cached dashboard data. It cannot show changes made by other devices while disconnected.
- Offline attendance stays on that device until a fresh online login successfully syncs it. Do not clear browser site data or uninstall the PWA before sync.
- Offline password digest is stored on the device for local unlock. This is a convenience gate, not equivalent to server-side authentication; protect the device with its own screen lock.
- Existing backend's attendance lock and server session rules still apply. Test on a copy of the spreadsheet before school-wide use.
