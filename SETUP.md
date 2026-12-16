# KAO NGIO COMMUNITY HEALTH — Deployment Guide

## Package
- `index.html` — standalone responsive KAO NGIO COMMUNITY HEALTH frontend
- `assets/logo-khao-ngio.jpg` and `assets/hospital-khao-ngio.jpg` — official logo and community health center photo used on the welcome page
- `assets/hospital-khao-ngio-exterior.png`, `assets/director-sasithon.jpg`, and `assets/community-members.png` — facility, director, and staff-structure images used on the About pages
- `Code.gs` — Google Apps Script backend
- `SETUP.md` — setup and deployment instructions

## 1. Create the database
1. Open the Google Spreadsheet linked in the app sidebar using an organization-controlled Google account with edit access.
2. In Apps Script project settings, add a Script property named `SPREADSHEET_ID` and set its value to the ID from the sheet URL (`/spreadsheets/d/THIS_IS_THE_ID/edit`). Keep the ID out of source files and GitHub.
3. Paste `Code.gs` into the Apps Script project and save.
4. Add a temporary Script Property named `INITIAL_ADMIN_PASSWORD` with a unique value of at least 12 characters, then run `initializeSystem()` once from the Apps Script editor. The helper removes the property after successful setup. On a new spreadsheet, this creates the initial `admin` account with that password. Never put the password in source code or share it in chat.
5. To create or update only the basic-profile sheets immediately, select and run `initializeBasicProfiles()` in Apps Script; it is safe to run again and does not change user accounts. The feature also creates a missing `BasicProfiles` sheet (and its audit sheet when saving or deleting) on first authenticated use. For recognized older headers, it appends the missing `fatherCitizenId`, `motherCitizenId`, `houseNo`, and `moo` columns without deleting or moving existing data. The old `parentCitizenId` value is retained and is never guessed as the father's or mother's ID. Unexpected sheet headers are not overwritten; an administrator must review them.

## 2. Deploy backend
1. Apps Script → Deploy → New deployment → Web app.
2. Execute as: **Me**.
3. Who has access: choose the narrowest option that permits the GitHub Pages frontend to reach the web app. Data actions require an app login; never remove the backend session checks or make the spreadsheet itself public.
4. Deploy and copy the `/exec` URL. For an existing deployment, choose **Edit** and deploy a new version after updating `Code.gs`. The NCD dashboard requires API `version: "2.0"` from `stats`; the overview also receives aggregate age/gender counts from the `BasicProfiles` sheet (only the ID, age, and gender columns are read for that summary). These charts require the latest `Code.gs` deployment but no spreadsheet schema change or setup rerun. Basic-profile sheet recovery also requires deploying the updated `Code.gs`.
5. Confirm `API_URL` in `index.html` points to this deployment's `/exec` URL. Update it if you created a new Apps Script project or deployment.
6. Test login and save using a non-sensitive test record first.

## 3. Host frontend
- GitHub Pages: push to the `main` branch and set repository Pages source to **GitHub Actions**. The included workflow deploys `index.html` and `assets`.
- Or host `index.html` and its `assets` folder together on an approved web host. Keep the relative folder name `assets` so the logo and photo load.
- The Google Sheets link is returned only to an authenticated administrator. Google Sheets permissions still control whether the signed-in Google account can open it.
- Never publish the spreadsheet ID, credentials, or real health records in a public repository. Keep the spreadsheet shared only with authorized accounts.

## 4. Roles
- Admin: dashboard, household and basic-profile records, create/deactivate users, delete records, account password change.
- Survey staff: dashboard, create/edit household and basic-profile records, GPS capture, view/export basic household register.
- User passwords are SHA-256 hashed in the Users sheet. Sessions expire after six hours and are stored in Apps Script Cache.

## 5. Data model
- Users: account and role information.
- Households: one row per household; full survey JSON is stored in `payload`.
- Members: normalized member index linked to household ID; member details are also included in household payload.
- BasicProfiles: one row per person in the basic-information survey, including household `houseNo` and `moo` stored as text. Use **บันทึกและเพิ่มสมาชิกคนถัดไป** to save each person immediately while carrying the same address into the next member. Citizen IDs, including the separate father and mother IDs, are stored as text to preserve leading zeroes; search results mask the person's ID and full details are loaded only when opening a record. Personal fields are optional, but at least one member field must contain a value to save. Existing `parentCitizenId` data remains untouched until its owner is confirmed.
- Household map: uses Leaflet with OpenStreetMap tiles, centered on Tambon Kao Ngio, Phon District, Khon Kaen Province. Geocoded households appear as map markers; completed surveys use a house sticker with icons for recorded chronic conditions. Disease categories are returned only for completed records and rendered in the browser. Opening a location in Google Maps sends that household's GPS coordinates to Google.
- NCD and behavior dashboard: the authenticated `stats` API aggregates saved household survey member entries aged 15 and older. Blank responses are shown separately from “no”; charts are descriptive summaries, not diagnoses. The response includes `version: "2.0"`; the frontend displays analytics only when this version and the analytics data are present.
- Overview charts: household survey status is summarized from household records, while basic-profile age and gender are aggregated server-side; no names or citizen IDs are included in the chart summary.
- AuditLogs: login, create, update, delete and password-change events.

## 6. Important limitations / production hardening
This package is a functional foundation, not a certification of PDPA compliance or a completed security audit.
- Apps Script `ContentService` cross-origin behavior can vary by deployment/browser. The frontend uses a JSON POST request; if your browser reports a CORS/redirect error, host the UI inside Apps Script HTML Service and call the backend with `google.script.run`, or use an approved authenticated API gateway. Do not weaken data security to bypass CORS.
- Offline mode with background synchronization is not enabled in this initial package. Do not enter identifiable health data while disconnected. Add a reviewed encrypted local queue and conflict-resolution strategy before claiming offline capability.
- The included export is a basic household register CSV, not a full sensitive health-data export.
- GPS requires browser permission and HTTPS.
- OpenStreetMap receives map-tile requests for the area being viewed. Household disease categories are rendered locally and are not included in tile requests; opening Google Maps from a household listing sends that household's coordinates to Google.
- Apply least-privilege sharing to the spreadsheet and Apps Script project. Do not share the raw spreadsheet with survey staff unless necessary.
- Add retention rules, consent/notice workflow, breach response, access review, backup/restore testing, and a formal PDPA impact assessment before production.
- Validate all survey fields and role permissions with representative staff. The original paper form has some free-text/other fields and multi-select details that should be checked against the official approved questionnaire before field deployment.
