# FEBIAS IT: Static IP Assignment Registry

Records who each static IP address is assigned to: **Name, Static IP, Department**, plus optional device, location, MAC address, date, status and remarks. The records are kept in a Google Sheet.

There are two ways to open it, and both use the same sheet:

| | Address | Who can open it |
|---|---|---|
| **Google page** (no hosting needed) | The Apps Script web app link | The sheet's owner and the FEBIAS accounts it is shared with as editors |
| **Render site** (optional) | The Render service URL | Anyone with the staff password |

## Features

- Add, edit and delete assignments, with search, department and status filters
- Blocks an IP address that is already Assigned, Reserved or in Maintenance; a Released IP can be given out again
- Rows typed straight into the sheet get a Record ID the next time the app opens, or from **IT Registry → Number the rows I typed**
- Export to Excel (.xlsx) or CSV: exports the records shown, so the filters and search apply
- Record IDs such as `ITIP-2026-0001` are never reused
- Creates, edits and deletes made in the app are written to the `Activity Log` tab

## Spreadsheet

Two tabs: `IP Assignments` and `Activity Log`. Keep the columns of `IP Assignments` in this order, because the app reads them by position:

Record ID | Date Assigned | Name | Static IP | Department | Device / Hostname | Location / Office | MAC Address | Status | Remarks | Created At | Updated At

`setup()` creates any missing tab, so the script also works from an empty spreadsheet.

## Set up the Google page

1. Open the registry spreadsheet and choose **Extensions → Apps Script**.
2. Replace `Code.gs` with `apps-script/Code.gs`.
3. Add an HTML file named `Index` and paste in `apps-script/Index.html`.
4. In **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, then replace that file with `apps-script/appsscript.json`.
5. Select `setup` in the function list, click **Run**, and approve the permissions.
6. Choose **Deploy → New deployment → Web app**. Execute as **Me**; access **Anyone within FEBIAS**. Copy the link.
7. Share the spreadsheet, as editor, with each person who should use the app.

After changing the code, use **Deploy → Manage deployments → Edit → New version**.

## Add the Render site (optional)

Browser → Render (password login) → Apps Script API (secret key) → Google Sheet

1. In Apps Script, make a **second** deployment: execute as **Me**, access **Anyone**. Visitors without the key get a status message and no records.
2. In the spreadsheet, choose **IT Registry → Show API key for Render**.
3. In the Render service (root directory `it-static-ip-registry`, build `npm install`, start `npm start`, health check `/healthz`), set these variables:

| Name | Value |
|---|---|
| `APPS_SCRIPT_URL` | The second deployment's URL, ending in `/exec` |
| `API_KEY` | The key from step 2 |
| `APP_PASSWORD` | The password IT staff will use |
| `SESSION_SECRET` | Optional. A long random value for signing login cookies |

## Security

- IP addresses, MAC addresses and staff names are internal information. Share the sheet only with people who should see them, and never commit the API key or the password.
- Editing access to the sheet is also access to the app. To remove someone from both, remove them from the sheet.
- The registry only records assignments. The IP still has to be set on the device, router or DHCP server.

## Project files

- `apps-script/`: `Code.gs` (backend), `Index.html` (page), `appsscript.json` (settings)
- `server.js`, `public/`: the Render site
