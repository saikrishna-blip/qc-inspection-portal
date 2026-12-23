# QC Inspection Portal

Web portal for Lumio returned-unit QC inspections. Works on mobile and desktop.

- **Front end:** this repository, served by GitHub Pages (**index.html**, no build step).
- **Back end:** the Apps Script project bound to the **QC check list** Google Sheet. All data stays in the sheet (**QC_Inspection** tab). The API code is in **apps-script/Portal.gs** (a copy of what runs in the script).
- **Photos:** saved to the Drive folder **QC Inspection Photos** (one sub-folder per unit serial). Links are written to the **Photos** column of **QC_Inspection**.

## Features

- Login IDs with passwords (hashed, stored in the script's properties — not in the sheet). New users must set their own password at first sign-in.
- New inspection and edit existing (Open or Closed) records.
- Model filled automatically from the unit serial number (BIS model numbers).
- VOC looked up from **VOC_Mirror** automatically.
- Live camera: take several photos in a row; each uploads immediately.
- Barcode scan for serial numbers (Android Chrome / Edge; on iPhone type or use a scanner).
- Live feed of the latest inspections and today's counts, refreshed every 15 seconds.
- Admins manage login IDs on the **Login IDs** tab.
- Can be added to the phone home screen (Chrome menu → *Add to Home screen*).

## Changing the back end URL

**API_URL** at the top of the script in **index.html** points at the Apps Script web app **/exec** URL. After changing the Apps Script code, use **Deploy → Manage deployments → Edit → New version** so the same URL keeps working.

## TV QC (tv.html)

- Same login IDs. **index.html** is the only sign-in page; the **Projector | TV** switch at the top changes tool.
- Back end: **apps-script/TvPortal.gs**, called from **Portal.gs** for every action that starts with "tv".
- Data: **TV_QC** tab (one row per TV) and **TV_Lists** tab (dropdown values) in the same Google Sheet, created on first use.
- The pending list is read from the WH report on Drive (**SOURCE_ID** in TvPortal.gs). Admins pull in new TVs with **Pending > Update from WH list**. The report itself is never changed.
