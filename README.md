# Bill Tracker

A household bill tracker: monthly, weekly and custom bills, paycheck planning, debts, history, reminders and separate logins.

- **The app:** https://autotriggerchl-glitch.github.io/bill-tracker/ — open on your phone and choose **Add to Home Screen**.
- **The data** lives in a private Google Sheet and is reached through a Google Apps Script web app (`apps-script/`). Every request needs a login, so this public page holds no bill data.

## Files
| File | What it is |
|---|---|
| `index.html` | The full-screen app (same as `apps-script/Index.html`, plus the server link and home-screen icon) |
| `manifest.webmanifest`, `*.png` | Home-screen name and icons |
| `apps-script/Code.gs`, `apps-script/Index.html` | Copy of the Apps Script project (backup / reference) |

## Auto-deploy (GitHub → Apps Script)
When `apps-script/` changes on `main`, the **Deploy Apps Script** action pushes `Code.gs` and `Index.html` to the live project and updates the existing web app deployment (the link stays the same).

One-time setup, on a computer:
1. Turn on **Google Apps Script API** at https://script.google.com/home/usersettings.
2. Run `npx @google/clasp@2.4.2 login` and sign in with the Google account that owns the script.
3. In this repo: **Settings → Secrets and variables → Actions → New repository secret**:
   - `CLASPRC_JSON` = the whole contents of `~/.clasprc.json` (made by step 2)
   - `SCRIPT_ID` = the Script ID from Apps Script **Project Settings ⚙️**
4. **Actions → Deploy Apps Script → Run workflow** to deploy right away.

To revoke access later: https://myaccount.google.com/permissions → remove "clasp".
