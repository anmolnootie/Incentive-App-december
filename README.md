# Pet Point Incentive Log

Installable web app (PWA) where store staff log daily incentive counts; managers approve; data is stored in a Google Sheet.

- `index.html`, `manifest.webmanifest`, `sw.js`, `config.js`, icons: the app (host with GitHub Pages).
- `apps-script/`: server code. Paste into the Google Sheet's Apps Script, deploy as Web app (Execute as: Me, Access: Anyone).
- After deploying, put the `/exec` URL in `config.js` (`APP_API_URL`).
- Add to Home screen: Android Chrome shows an "Add to Home screen" banner; on iPhone use Share > Add to Home Screen.
- PINs are set by head office in the sheet's Employees tab. Never commit PINs or sheet data.
