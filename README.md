# Lillian's Address Book

A PIN protected address book. This repo is public, so it holds no names, addresses, emails or PIN.
The addresses live in a private Google Sheet. An Apps Script web app checks the PIN on the server and
returns data only when it matches. Five wrong guesses in a row lock it for 15 minutes.

## Setup (one time)
1. Create a new Google Sheet (keep it private). Open Extensions > Apps Script.
2. Paste `apps-script/Code.gs`. Run `setupSampleData` once to create the Addresses tab with made-up rows.
3. Project Settings > Script Properties > add `PIN` with the PIN Lillian will use.
4. Deploy > New deployment > Web app. Execute as Me. Access: Anyone. Copy the `/exec` URL.
5. Paste that URL into `APPS_SCRIPT_URL` in `index.html` and push.
6. Replace the sample rows with real friends in the sheet (or add them from the page with + Add).
