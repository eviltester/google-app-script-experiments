# Google Sheets Todo App

This project contains:

- `Code.gs`: Google Apps Script server logic
- `Index.html`: the HTML/JavaScript UI for the web app
- `appsscript.json`: Apps Script manifest configured for a multi-user web app
- `.clasp.json`: local clasp project mapping for this Apps Script project
- `.claspignore`: controls which files clasp pushes
- `scripts/build-workbook.mjs`: optional helper for generating a sample workbook artifact

## Sheet Schema

Each todo is one row with these columns:

1. `id`
2. `created_date`
3. `title`
4. `description`
5. `status`
6. `expected_date`
7. `status_updates`

`status_updates` stores newline-separated notes in the form `[YYYY-MM-DD HH:mm] note text`.

## How It Works

- The app runs as `User accessing the web app`.
- Each user stores their connected spreadsheet ID in Apps Script `UserProperties`.
- Users can either:
  - create a fresh spreadsheet from inside the app, or
  - connect an existing spreadsheet by pasting a Google Sheets URL or spreadsheet ID.
- When an existing spreadsheet is connected, the app automatically creates or repairs the required `Todos` tab, headers, formatting, validation, and filter.

## Expected Apps Script Setup

1. Open the Apps Script project for the todo web app.
2. Replace the project files with `Code.gs`, `Index.html`, and `appsscript.json`.
3. Deploy as a web app:
   - Execute as: `User accessing the web app`
   - Who has access: `Anyone with a Google account`
4. After manifest changes, create a new deployment or redeploy the existing web app so the updated access settings take effect.

## Deployment

### Option 1: Deploy from the Apps Script editor

1. Open the Apps Script project.
2. Replace the project files with the contents of:
   - `Code.gs`
   - `Index.html`
   - `appsscript.json`
3. Save the project.
4. Click `Deploy` -> `New deployment`.
5. Choose deployment type `Web app`.
6. Set:
   - `Execute as`: `User accessing the web app`
   - `Who has access`: `Anyone with a Google account`
7. Click `Deploy`.
8. Authorize the app if Google prompts you.
9. Copy the `/exec` URL for the live app.

### Option 2: Deploy with clasp

1. Change into the project folder:
   ```powershell
   cd google-sheet-backed-todos-ui
   ```
2. Install clasp if needed:
   ```powershell
   npm install @google/clasp
   ```
3. Log into Apps Script:
   ```powershell
   npx clasp login
   ```
4. Confirm `.clasp.json` points at the target Apps Script project.
5. Push the local files:
   ```powershell
   npx clasp push --force
   ```
6. Create a version:
   ```powershell
   npx clasp version "Deploy description"
   ```
7. Create a new deployment or update an existing one:
   ```powershell
   npx clasp deploy -V <version-number> -d "Todo web app"
   ```
   or:
   ```powershell
   npx clasp redeploy <deployment-id> -V <version-number>
   ```
8. Use the resulting web app URL:
   ```text
   https://script.google.com/macros/s/<deployment-id>/exec
   ```

### Optional workbook artifact

If you want a local sample workbook for reference or testing, run:

```powershell
node scripts/build-workbook.mjs
```

This script is not used by the deployed web app at runtime. It is only a local helper that generates a reference workbook version of the todo schema.

It creates generated files under `outputs/`, which are ignored by git, including:

- `todos.xlsx`: a sample workbook with the expected `Todos` columns and one example row
- `todos-preview.png`: a preview image of the workbook layout

The generated workbook includes:

- the `Todos` sheet
- the expected headers
- example todo data
- column widths and formatting
- status validation
- filters and frozen header row
- conditional formatting for done and overdue items

### Verify the deployment

1. Open the deployed `/exec` URL.
2. Confirm Google prompts for authorization for a first-time user.
3. Confirm the app shows the onboarding screen with:
   - `Create my todo spreadsheet`
   - `Use an existing spreadsheet`
4. Test both paths:
   - create a new spreadsheet
   - connect an existing spreadsheet by URL or ID
5. Confirm the connected spreadsheet gets a `Todos` tab with the expected headers and formatting.
6. Confirm you can add, edit, filter, sort, mark complete, and add status updates.

## Revoking access

If a user wants to revoke this app's access to their Google account:

1. Open `https://myaccount.google.com/connections`
2. Find this Apps Script web app in `Your connections to third-party apps & services`
3. Open the app entry
4. Click `Delete all connections you have with ...`
5. Confirm the removal

Revoking access removes the app's ability to act on that user's behalf until they authorize it again.

This does not automatically delete any spreadsheets that were created or connected earlier. Those remain in the user's Google Drive until they delete them separately.

## Features

- First-run onboarding to create or connect a spreadsheet
- Add new todos
- Edit title, description, status, and expected date
- Add timestamped status update notes
- List all todos from the spreadsheet
- Filter by text and status
- Sort by created date, expected date, title, or status
- Switch to a different spreadsheet later by clearing the current user mapping
