# Pretorius Finance – phone app

Installable web app (PWA) for the Pretorius Finance ledger. Hosted on Azure Static Web Apps (Free plan).

- Sign-in: Microsoft identity platform (MSAL.js, personal Microsoft accounts), app registration in Entra.
- Data: reads `Pretorius_Finance/_App/app_data.json` from OneDrive through Microsoft Graph. That file is written by the ledger's daily processing run (`ledger.py export-app`).
- Writes: slip photos go into the ledger's `<Entity>/Slips/<line>/` folders; hours entries go to `_App/inbox/`, which `ledger.py apply-inbox` copies into the Hours sheet.
- The app never edits the Excel workbook itself.

No build step: plain HTML, CSS and JavaScript. `vendor/msal-browser.min.js` is @azure/msal-browser 5.30.0.

## Configure
Put the Entra Application (client) ID into `config.js`.

## Local test
`npx @azure/static-web-apps-cli start .` then open http://localhost:4280 (add that URL as an SPA redirect URI in the app registration).
