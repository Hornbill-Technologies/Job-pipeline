# Job Pipeline — Microsoft Teams app setup

Setup takes about 30–45 minutes. Steps 3 and 5 need someone with **Microsoft 365 admin rights** for Hornbill's tenant.

## What's in this folder

| Path | What it is |
|---|---|
| `app/` | The web app: `index.html` (the scheduler), `store.js` (Microsoft sign-in + SharePoint storage), `config.js` (your IDs), `config.html` (tab setup page), `redirect.html` (sign-in helper) |
| `teams-package/` | Teams manifest template, icons and `make-package.py`, which builds the zip you upload to Teams |

## How it works

- People sign in with their **Hornbill Microsoft account**. No other accounts are needed.
- Jobs and settings are stored in two SharePoint lists (`PipelineJobs`, `PipelineConfig`) on the Team's own SharePoint site. They're created automatically the first time someone opens the app. Everyone who is a member of the Team can read and edit them.
- The app pulls changes from others every 20 seconds, and whenever someone returns to the tab.

---

## Step 1 — Create a Team (skip if you have one)

In Teams, create a Team such as **"Processing"** and add the 3 analysts, the QC lead and the coordinator as members. Note its SharePoint site address: in the Team, open **Files → Open in SharePoint** and copy the part up to the site name, e.g. `https://hornbill.sharepoint.com/sites/Processing`.

## Step 2 — Host the web app (pick one)

The page holds no data (all data lives in SharePoint), and the client and tenant IDs in `config.js` are not secrets, so simple public hosting is fine.

**Option A — GitHub Pages (simplest)**
1. Create a GitHub repository, e.g. `job-pipeline`.
2. Upload everything inside the `app/` folder to the repository root.
3. Go to Settings → Pages, set Source to "Deploy from a branch", choose `main` and `/ (root)`, then Save.
4. Your address will be `https://<your-github-name>.github.io/job-pipeline/`.

**Option B — Azure Static Web Apps (free tier)**
1. In the Azure portal: Create resource → Static Web App → Free plan. Deploy from a GitHub repo containing the `app/` files (app location `/`, no build).
2. Your address will be something like `https://<name>.azurestaticapps.net/`.

Write down this **app address** (ending with `/`). It's used below as `APP_URL`, and its host part (e.g. `narasimha.github.io`) as `APP_HOST`.

## Step 3 — Register the app in Microsoft Entra (admin)

1. Go to <https://entra.microsoft.com> → **Applications → App registrations → New registration**.
   - Name: `Job Pipeline`
   - Supported account types: **Accounts in this organizational directory only**
   - Click Register.
2. **Authentication → Add a platform → Single-page application**. Add these two redirect URIs:
   - `APP_URL` + `redirect.html` (e.g. `https://narasimha.github.io/job-pipeline/redirect.html`)
   - `brk-multihub://APP_HOST` (e.g. `brk-multihub://narasimha.github.io`). This lets the sign-in happen silently inside Teams.
3. **API permissions → Add a permission → Microsoft Graph → Delegated permissions**: add `User.Read` and `Sites.ReadWrite.All`. Then click **Grant admin consent for Hornbill**.
4. From the **Overview** page, copy the **Application (client) ID** and the **Directory (tenant) ID**.

> `Sites.ReadWrite.All` (delegated) lets the app act only as the signed-in person. It can never reach SharePoint content that person couldn't already open.

## Step 4 — Fill in `config.js` and re-upload it

Edit `app/config.js`:
- `clientId`: the Application (client) ID
- `tenantId`: the Directory (tenant) ID
- `siteUrl`: the Team's SharePoint site from Step 1, e.g. `https://hornbill.sharepoint.com/sites/Processing`. Setting this makes the personal "Pipeline" app in the left sidebar use the same data as the channel tab.

Upload the changed `config.js` to your hosting (replacing the old one).

## Step 5 — Build and upload the Teams app (admin)

1. Build the package (needs Python 3):
   `python3 teams-package/make-package.py APP_URL`
   This creates `teams-package/JobPipeline-teams-app.zip`. (Or send Claude your `APP_URL` and get the zip back.)
2. Upload it:
   - **Org-wide (recommended):** Teams admin center → **Teams apps → Manage apps → Upload new app**, then select the zip. To pin it for everyone, use **Setup policies**.
   - **Just for testing:** in Teams → **Apps → Manage your apps → Upload an app → Upload a custom app**. This only works if your org allows custom app upload.

## Step 6 — Add it to the Team

1. In the Team's channel, click **+** at the top, choose **Job Pipeline**, then **Save**.
2. The first person to open it signs in. If Teams can't sign in silently, a "Sign in with Microsoft" button appears. The app then creates the two SharePoint lists.
3. Open **Team & settings**: rename people to match your team, set the real default hours for each step and your working hours. Then add jobs in **Jobs**.
4. Each team member can also open **Job Pipeline** from the Apps sidebar. Its "Pipeline" tab opens straight to **My pipeline**.

---

## Troubleshooting

| Problem | Fix |
|---|---|
| "The app isn't configured yet" | `config.js` still has the zero IDs, or the new file wasn't uploaded. Browsers cache old copies, so do a hard refresh. |
| `AADSTS50011` redirect URI mismatch | The redirect URI in Entra must match `APP_URL` + `redirect.html` exactly, including any `/job-pipeline/` path. |
| `AADSTS65001` consent required | Admin consent wasn't granted in Step 3.3. |
| "No SharePoint site found" | Set `siteUrl` in `config.js`, or open the app from a channel tab rather than the personal app. |
| "read-only access" message | That person isn't a member of the Team, or only has Visitor rights on the SharePoint site. |
| Blank page | Your network may block the two libraries loaded from CDNs (`res.cdn.office.net` for Teams JS, `cdn.jsdelivr.net` for MSAL). If so, download them and host them next to `index.html`, then change the two `<script src>` lines. |

## Notes and limits

- Edits are last-writer-wins per job: if two people edit the *same job* within a few seconds, the later save wins. Edits to different jobs never clash.
- The SharePoint lists can be opened directly (Site contents → PipelineJobs) for backup or export. Each job is stored as one row, with its task data in the `Data` column.
- To change the app's name or icon later, edit `manifest.template.json` or the PNGs, bump `"version"` (e.g. `1.0.1`), rebuild the zip and upload it again as an update.
