# FEBIAS IT — Static IP Assignment Registry

A Google Apps Script web app backed by a Google Spreadsheet for the FEBIAS Information Technology department. It records who or what a static IPv4 address is assigned to, the department, device/hostname, office location, MAC address, assignment date, status, and remarks.

## Features

- Automatically creates the Google Spreadsheet database on first setup.
- Add, edit, and delete IP assignment records.
- Validates IPv4 addresses and blocks duplicate IPs while an existing record is Assigned, Reserved, or in Maintenance.
- Released IP addresses may be assigned again.
- Tracks Assigned, Reserved, Maintenance, and Released statuses.
- Dashboard counts, department and status filters, full-text search, and CSV export.
- Writes create, update, and delete events to an Activity Log sheet.
- Spreadsheet stores IP addresses as text to preserve their exact value.
- Responsive interface styled for FEBIAS College of Bible.

## Project files

- `apps-script/Code.gs` — server-side Apps Script and spreadsheet setup.
- `apps-script/Index.html` — browser UI.
- `apps-script/appsscript.json` — Apps Script V8 manifest; domain-only access is the intended deployment configuration.

## Install and deploy

1. Sign in to the Google account that will own the registry spreadsheet and deployment.
2. Open [Google Apps Script](https://script.google.com/) and create a **New project** named `FEBIAS IT Static IP Registry`.
3. Replace the default `Code.gs` with `apps-script/Code.gs` from this project.
4. Add an HTML file named `Index` and paste `apps-script/Index.html` into it.
5. Open Project Settings, enable **Show `appsscript.json` manifest file**, and replace the manifest with `apps-script/appsscript.json`.
6. Select `setup` in the Apps Script function picker and click **Run**. Review the requested Google permissions and authorize. The setup function creates the spreadsheet with the `IP Assignments` and `Activity Log` tabs.
7. In Apps Script, choose **Deploy → New deployment → Web app**.
8. Set **Execute as** to the deploying account. Set **Who has access** to users in the FEBIAS Google Workspace domain. Do **not** publish this internal network registry to anonymous/public access.
9. Click Deploy, authorize if prompted, and copy the web app URL for the IT team.

The spreadsheet URL is available from the **Open spreadsheet** link in the app header. The spreadsheet ID is saved in Script Properties under `IT_IP_REGISTRY_SPREADSHEET_ID`.

## Important security notes

- Static IPs, MAC addresses, staff names, and office locations are internal IT information. Restrict the deployment to the organization's Google Workspace users and share the backing spreadsheet only with the appropriate IT administrators.
- The app runs as the deploying account, so actions in the sheet are performed using that account's permissions.
- Google Apps Script deployment access is a Google-side setting. The manifest documents the intended domain-only deployment, but verify the access setting in the deployment dialog before distributing the URL.
- This registry records assignments; it does not configure routers, switches, DHCP reservations, firewalls, or endpoint network adapters. The IT team must still apply the network configuration on the relevant equipment.

## GitHub repository suggestion

Suggested repository name: `FEBIAS-IT-IP-Registry`

Suggested description: `Internal IT static IPv4 assignment registry for FEBIAS College of Bible, built with Google Apps Script and Google Sheets.`

## Render hosting (added December 2026)

The Render-ready app is in this subdirectory. Its architecture is Browser → Render (Express password session) → Google Apps Script JSON API (secret key) → Google Sheets.

1. In the Apps Script project, replace Code.gs and appsscript.json with the files in apps-script/. Run setup() once and authorize it.
2. In the Apps Script editor, select the `showRenderApiKey` function and click Run. Copy the key printed in the execution log. (The spreadsheet menu is also available if the script is later bound to the spreadsheet.)
3. Deploy Apps Script as a Web App, executing as the owner and accessible to Anyone. The public GET response contains no data; POST operations require the API key.
4. Create a Render Web Service from this repository with Root Directory it-static-ip-registry, Node runtime, build command npm install, start command npm start, Singapore region, and /healthz health check.
5. Add APPS_SCRIPT_URL (the Apps Script /exec URL) and API_KEY (the key from the spreadsheet menu) to Render Environment. APP_PASSWORD and SESSION_SECRET are also required and should be long unique secrets.
6. Save environment changes and let Render redeploy.

The website does not put the API key in browser code. Static IP assignment does not automatically configure routers, switches, DHCP, or endpoint network adapters.
