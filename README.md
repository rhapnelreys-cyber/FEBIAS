# FEBIAS Asset Purchase Recorder

Web app for the FEBIAS College of Bible Business Office to record asset purchases into the
**Finance Asset Register** Google Sheet and close each year when it's done.

```
Browser ──► Render (Node/Express, password login) ──► Google Apps Script API ──► Google Sheet
```

- **Front end + login:** this repo, hosted on Render (`server.js`, `public/`).
- **Backend:** Google Apps Script bound to the sheet (`apps-script/Code.gs`, `apps-script/Index.html`).
  The Render server calls it with a secret API key; the browser never sees the key.

## Features

- Form laid out like the paper sketch: Date Purchased, Store, Check #, Sales Invoice #,
  Description, Quantity, Amount, Destination, Remarks, Spread Sheet, CR #1, CR #2
- Auto Record IDs (`FA-2026-0001`), receipt numbers kept as text (leading zeros preserved), amounts in ₱
- Records table with search, year filter, edit and delete
- Export to Excel (.xlsx) or CSV: exports the records shown, so the year filter and search apply
- Each year tab stays sorted by Date Purchased, then Record ID, the same order as the web app
- Duplicate warning (same store + same Sales Invoice #)
- **One tab per year** (2026, 2027, …) with the same columns. Each record goes into the tab for its
  Date Purchased year; the current year's tab is created automatically.
- **Closed for the Year**: adds a TOTAL row to that year's tab, locks it, and blocks new entries,
  edits and deletes for that year
- Reopen a year from the sheet menu: **Purchase App → Reopen a closed year…**

## Environment variables (Render)

| Name | What to put |
|---|---|
| `APPS_SCRIPT_URL` | URL of the Apps Script **API deployment** (access: Anyone), ending in `/exec` |
| `API_KEY` | From the sheet: **Purchase App → Show API key for Render** |
| `APP_PASSWORD` | The password staff will use to log in |
| `SESSION_SECRET` | Generated automatically by Render |

## Deploy

1. In Render: **New → Blueprint**, pick this repo (it reads `render.yaml`), fill in the three values above.
2. Or **New → Web Service**: build `npm install`, start `node server.js`, then add the env vars.

## Updating the Apps Script backend

Paste `apps-script/Code.gs` and `apps-script/Index.html` into the sheet's Apps Script project
(Extensions → Apps Script), save, then **Deploy → Manage deployments → edit → New version** for
each deployment.

## Local run

```bash
npm install
APPS_SCRIPT_URL=... API_KEY=... APP_PASSWORD=... npm start
```
