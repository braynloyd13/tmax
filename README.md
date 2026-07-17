# TMAX BIM Suite v2 — Google Drive Records Edition

This version runs as a Google Apps Script web app. It does not require a privately maintained Node.js server.

## What is saved

- Shared project records
- Latest progress for every BIM Suite module
- Revision history for every module save
- Audit log with user, project, module, action, revision, and timestamp
- Optional project JSON backups inside project folders

The Google Sheet database and project folders are created inside a **TMAX BIM Suite** folder in the deploying Google account's Drive.

## Installation

1. Go to **script.google.com** and create a new project.
2. Delete the default code.
3. Add the files from the `Google_Apps_Script_Project` folder:
   - `Code.gs`
   - `appsscript.json`
   - every `.html` file
4. In **Project Settings**, enable **Show "appsscript.json" manifest file in editor**, then replace the manifest with the included one.
5. Select `setup` in the function list and click **Run**.
6. Approve the requested Google Drive and Google Sheets permissions.
7. Run `setup` again only if the first authorization run did not complete.
8. Click **Deploy → New deployment → Web app**.
9. Recommended deployment:
   - **Execute as:** Me
   - **Who has access:** Anyone with Google account, or your Google Workspace domain
10. Open and share the deployment URL.

## User identity

When deployed as the owner, Google may not expose the visitor's email in every account configuration. The application therefore uses the email when available and otherwise records Google's temporary active-user key.

For reliable staff email identification, deploy inside the same Google Workspace domain and restrict access to that domain, or deploy to execute as the user accessing the web app.

## Auto-save

The app saves approximately 0.9 seconds after a form change. A floating status bar shows:

- Unsaved changes
- Saving to Google Drive
- Saved revision number
- Load or save errors

## Database sheets

- `Projects`
- `Records`
- `Revisions`
- `Audit_Log`

## Important

Do not publish with anonymous access if the records are confidential. Use Google-account or Workspace-domain access.
