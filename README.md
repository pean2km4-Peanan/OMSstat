# OMSstat
Statistic of OMS

Dashboard: https://pean2km4-peanan.github.io/OMSstat/

The dashboard supports multiple selections in the **การไฟฟ้า** checkbox filter. Its upload link opens the authenticated Google Apps Script uploader; the refresh control loads the latest shared publication. The projects below provide shared imports.

## Shared Drive data

The fixed destination is the existing [Report50 folder](https://drive.google.com/drive/folders/1MpK7YejaUfHtX2ynfpMtjQSOZ2eepM0u). Its existing sharing permissions are retained. The public reader exposes dashboard records from published generations in that folder. The uploader requires a Google account with explicit folder edit permission.

Each successful publication adds four files, without editing or deleting older files:

1. The original low-voltage Excel workbook.
2. The original high-voltage Excel workbook.
3. `oms-dashboard.<generation>.dataset.json`: a canonical JSON array of normalized dashboard records.
4. `oms-dashboard.commit.json`: created **last**, referencing that generation's three files, record counts and SHA-256 digests.

The reader selects the newest complete, valid commit. Interrupted uploads cannot replace the last complete generation. Repeating an upload with the same generation and content returns the existing result. A stale `expectedRevision` is rejected before writing. Failed attempts can leave unreferenced files in the folder; these are ignored and never automatically deleted.

Both Excel files are required for each publication, with a 10 MB limit per workbook, 25 MB for normalized data, and 100,000 total records. The server accepts only the dashboard's field allowlist. Workbook parsing runs in the authenticated upload page using the same `workbook-parser.js` as the dashboard.

## Deploy the Apps Script projects

Create **two separate standalone projects** at https://script.google.com/. Do not place the uploader code in the public reader project. Keep one uploader project for subsequent deployments so its script lock serializes publications.

For each project, open **Project Settings**, enable **Show appsscript.json manifest file in editor**, and replace the manifest with the corresponding file below. Add the listed source files with their exact names.

| Project | Files to add | Execute as | Who has access |
| --- | --- | --- | --- |
| OMSstat Reader | `apps-script/reader/Code.gs`, `Protocol.gs`, `appsscript.json` | Me / deploying user | Anyone, including anonymous users |
| OMSstat Uploader | `apps-script/uploader/Code.gs`, `Protocol.gs`, `Index.html`, `appsscript.json` | User accessing the web app | Anyone with a Google account |

For each project, choose **Deploy → New deployment → Web app**, verify the settings above, then deploy. Google authorization must be completed by the relevant account. Use the production URL ending in `/exec`, rather than the editor-only `/dev` URL.

The reader requires only `drive.readonly`. The uploader requires `drive` to create files and `userinfo.email` to compare the active and effective identities. The uploader rejects blank or mismatched identities and users without an explicit writable folder role. Folder creation operations also execute with that user's Drive permissions. No OAuth token or client secret is returned to the browser.

Set the returned public deployment URLs in `drive-config.js`:

```js
window.OMS_DRIVE_CONFIG = Object.freeze({
  folderId: "1MpK7YejaUfHtX2ynfpMtjQSOZ2eepM0u",
  readUrl: "https://script.google.com/macros/s/READER_DEPLOYMENT_ID/exec",
  uploadUrl: "https://script.google.com/macros/s/UPLOADER_DEPLOYMENT_ID/exec",
  refreshMs: 60000
});
```

Deploy `index.html`, `drive-sync.js`, `drive-config.js`, and `workbook-parser.js` through the existing GitHub Pages workflow. The uploader loads the public parser URL, so publish the parser before using the upload page. Keep both copies of `Protocol.gs` identical when updating the backend; deploy a new version in each corresponding Apps Script project.

## Verify after deployment

1. Open `READER_EXEC_URL?action=latest` while signed out. An empty folder publication history returns `{ "ok": true, "schemaVersion": 1, "latest": null }`.
2. Open the uploader while signed in as a folder editor, complete Google authorization, select both workbooks, and publish. Check its displayed filenames and record counts.
3. Open GitHub Pages in another browser/session. Confirm the same published names/counts, filtering, and CSV export.
4. Test the reader from the actual Pages origin. Apps Script Content Service redirects JSON to `script.googleusercontent.com`; the browser must be able to follow the redirect and read the JSON response. Do not work around a failed browser check with JSONP or `no-cors`, which would prevent reliable private/error handling. Leave the existing data displayed if refresh fails.
5. Confirm an account without folder edit access cannot publish. Neither project changes folder or file permissions.

The reader supports only `GET ?action=latest` and `GET ?action=dataset&revision=COMMIT_FILE_ID`; POST is rejected. Dataset responses are pinned to the requested commit, and the dataset SHA-256 is verified before records are returned. References outside the fixed folder are rejected. Workbook byte hashes are recorded when uploaded; the reader also checks original-file membership and sizes.

## Local checks

```sh
node --test tests/drive-backend.test.cjs
```

The backend tests use in-memory fake Drive files, locks, and identities. They do not read or write the live Drive folder. Coverage includes publication order, all four file-creation failure stages, generation retries, concurrent revision conflicts, authorization rejection, corrupt-generation fallback, canonical dataset hashing, and cross-folder reference rejection. Live Google authorization and cross-origin browser behavior require the deployment checks above.

Google references: [web app execution identity](https://developers.google.com/apps-script/guides/web), [Apps Script authorization](https://developers.google.com/apps-script/guides/services/authorization), [Session identity scopes](https://developers.google.com/apps-script/reference/base/session), [Content Service redirects](https://developers.google.com/apps-script/guides/content).
