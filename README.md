# CineLog Google Sheets sync

## Deploy in three steps

1. Create a blank Google Sheet. Open **Extensions → Apps Script**, paste `Code.gs`, save, select **setup** and run it once. Approve the Google Sheets permissions. This creates the Movies tab and records the spreadsheet ID.
2. Choose **Deploy → New deployment → Web app**. Set **Execute as: Me** and **Who has access: Anyone**, then deploy and copy the URL ending in `/exec`. If your Google Workspace administrator restricts anonymous access, this deployment setting may be unavailable.
3. In `index.html`, replace `PASTE_YOUR_WEB_APP_URL_HERE` in `SYNC_URL` with the URL, or enter it in **Cloud sync settings** in the app. Commit and push `index.html` to the branch used by GitHub Pages. Open the app, connect, choose **Use cloud copy** for a new empty sheet if prompted, then use **Backup → Import JSON Backup** to restore your movie backup.

## Sync behavior

- The default GET returns a JSON array. GET with `?action=state` also returns the revision used for writes.
- POST accepts `{ "movies": [...], "revision": "..." }`. A script lock and revision comparison prevent overwriting a changed cloud copy.
- Edits are saved in browser localStorage first. Failed writes remain local. Reconnecting retries if the cloud revision still matches. If copies differ, use **Upload local copy** or **Use cloud copy** in settings after reviewing the conflict.
- JSON import appends entries, as in the original app. Importing the same backup twice creates duplicates. JSON export and CSV export remain available.
- The Movies tab includes the requested fields plus `rewatch` and `createdAt` to preserve existing app data. Keep its header row intact.

## Access and limitations

An **Anyone** web app can be read and written by anyone who has its URL. GitHub Pages source and its configured URL are public. This deployment is suitable only for data you are comfortable exposing and allowing others to change. A revision check prevents accidental conflicts, not unauthorized access. Use an authenticated architecture if the movie history must be private.

Apps Script changes require deploying a new version of the web app. Browser storage is per browser and can be cleared. Export a JSON backup before changing copies or clearing browser data.
