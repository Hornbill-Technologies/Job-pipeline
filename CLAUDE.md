# Job Pipeline — project context for Claude

A Microsoft Teams app used by Hornbill Technologies to schedule drone-survey processing work. The team is 3 analysts, 1 QC lead and 1 coordinator, plus 2 remote processing PCs (Old PC, New PC). Every project job goes through the same sequence of steps, and the app assigns each step to whoever can finish it earliest, keeping idle time low.

Owner: Narasimha (Hornbill co-founder, Digital).

## Deployment

- **Hosting:** GitHub Pages, from `main` at `/` (root). Live at `https://hornbill-technologies.github.io/Job-pipeline/`. **Pushing to `main` deploys the change** (GitHub takes about 1 minute).
- **Teams:** a custom app uploaded in the Teams admin center. The package is built from `teams-package/` (see below). It only needs re-uploading when the manifest, icons or URLs change, never for changes to the page code.
- **Auth:** Microsoft Entra app registration "Job Pipeline" (single tenant). Its SPA redirect URIs are `https://hornbill-technologies.github.io/Job-pipeline/redirect.html` and `brk-multihub://hornbill-technologies.github.io`. Graph delegated permissions: `User.Read`, `Sites.ReadWrite.All`, with admin consent granted.
- **Data:** two SharePoint lists on the Team's site, `PipelineJobs` (one item per job: Title = job id, `Data` = job JSON) and `PipelineConfig` (one item, Title = `main`, `Data` = config JSON). The lists are created automatically on first run.

## Files

| File | Purpose |
|---|---|
| `index.html` | The whole UI and scheduler, as one file with inline CSS and JS. Almost all changes happen here. |
| `store.js` | MSAL sign-in (nested app auth inside Teams, popup fallback) and Microsoft Graph SharePoint list CRUD. Exposes `window.Store` with `init / connect / load / saveJob / deleteJob / saveCfg`. |
| `config.js` | Tenant-specific IDs (`clientId`, `tenantId`, `siteUrl`). **Contains real values. Never overwrite it with placeholders.** `siteUrl` must be the Team's **SharePoint** site (e.g. `https://<tenant>.sharepoint.com/sites/<Team>`), not the GitHub Pages URL. |
| `config.html` | Teams configurable-tab setup page. |
| `redirect.html` | Blank page used as the MSAL popup redirect target. |
| `teams-package/` | `manifest.template.json`, `color.png` (192×192), `outline.png` (32×32 white on transparent) and `make-package.py`. |
| `SETUP.md` | Human setup guide (Entra, hosting, Teams upload, troubleshooting). |

External scripts loaded by `index.html`: Teams JS `https://res.cdn.office.net/teams-js/2.22.0/js/MicrosoftTeams.min.js` and MSAL `https://cdn.jsdelivr.net/npm/@azure/msal-browser@3.27.0/lib/msal-browser.min.js`.

## Teams package

```
python3 teams-package/make-package.py https://hornbill-technologies.github.io/Job-pipeline/
```
This produces `teams-package/JobPipeline-teams-app.zip`. The manifest is schema **1.25** and must keep `"supportsChannelFeatures": "tier1"`, because Teams admin rejects the upload without it. Bump `"version"` on every manifest change (currently 1.0.1). Keep the app `id` (`7b7bc818-86ad-41f6-9b3a-4567d78f07fe`) stable. Don't commit the built zip.

## Data model (in `index.html`)

- `cfg = { people:[{id,name,roles[]}], stages:[{k,name,role,h,pc}], set:{dayStart,hours,days[],horizon,stick} }`
  - Roles: `Analyst`, `QC`, `Coordinator`, `Remote PC`. `Remote PC` is exclusive: a row is either a machine or a person, and the UI enforces this with `roleLocked()`.
  - Default people: Analyst 1–3, QC lead, Coordinator, Old PC (`pc1`), New PC (`pc2`).
  - Stages (standard flow, in order): Input data quality check, Ortho creation (`pc:true`, needs an analyst **and** a Remote PC at the same time), Ortho editing & overlay, Anomalies detection, Module mapping (all Analyst), Quality Control (QC), Report out (Coordinator). `h` = hours **for a 10 MW plant**. Users can add, reorder and remove standard steps; Ortho creation can't be removed.
  - `set.stick`: keep a job's same-role steps with the same person unless that delays the step by more than this many hours.
- `job = { id, no, name, site, pr:'High'|'Normal'|'Low', due:'YYYY-MM-DD', mw, mult, c, tasks[] }`
  - Step hours at creation = stage `h` × (`mw`/10, if MW is given) × `mult` (Effort ×), rounded to 0.25 h. Editing MW on an existing job rescales its unfinished steps.
  - `no` is the user-facing **Job ID** (`JOB-0001`…). The last number issued is kept in `cfg.set.jobSeq` so numbers aren't reused. Jobs created before this have none.
  - The Reports tab (`report()`) counts finished steps backwards from `doneAt` and unfinished steps from the current schedule. Deleted jobs drop out of reports.
- Remote PC steps have separate durations: `h` (analyst) and `ph` (PC), on both stages and tasks; `ph` falls back to `h`. Both start together and the next step waits for the longer one.
- PCs run 24 hours, every day: they are booked in clock time (`realAt` / `workAt` convert). A run starts only in working hours, with an analyst.
- `task = { id, name, role, h, deps[], who, st:'todo'|'doing'|'done', at, doneAt, pc, mach }`
  - `who` / `mach` empty = auto-assign. Starting or finishing a step locks in its assigned person and PC.

## Saving and change log

- Every edit saves immediately. Failed saves stay in `failed` (header shows "Not saved" with Retry) and polling pauses until they succeed.
- `saveJob()` / `saveCfg()` / `del()` compare with the last known copy (`snapshot()`) and write an entry to the `PipelineLog` SharePoint list (`Store.addLog` / `loadLog`), shown in the History tab. New editable fields need adding to `jobChanges()` / `cfgChanges()`.

## Scheduler (`schedule()`)

Serial list scheduling in **working hours** (t = 0 is today's day start; each working day has `set.hours` hours; non-working days are skipped via `set.days`).
1. In-progress tasks are placed first, at "now", with their remaining hours.
2. Ready tasks (all dependencies done or scheduled) are picked in priority order: priority, then due date, then job creation time, then step index.
3. Each task is placed on the eligible person (and, for PC steps, the person-plus-PC pair) that can **start earliest**, filling gaps in existing bookings. A "stickiness" rule can override this within the `stick` tolerance.
4. Tasks that can't be placed (no one has the role, or the dependencies loop) are listed as unscheduled.

Views: Schedule (By person / By job; Next 2 days / Next week / Next 2 weeks; idle and waiting gaps hatched in coral), My pipeline (per-person queue with Start / Mark done / Copy my plan), Jobs (add a job, edit a job's steps), Team & settings.

## Conventions

- Plain JS, no build step, no framework. Keep `index.html` self-contained apart from the two CDN scripts, `config.js` and `store.js`.
- Escape all stored or user values with `esc()` before they go into HTML strings.
- Writes go through `saveJob()` / `saveCfg()` / `del()`, which queue one write at a time per item via `Store`. Polling (`pull()`) skips while writes are pending or an input has focus.
- After changing `index.html`, run a syntax check on the inline script:
  `python3 -c "import re;s=open('index.html').read();open('/tmp/a.js','w').write(re.findall(r'<script>(.*?)</script>',s,re.S)[-1])" && node --check /tmp/a.js`
- For visual or functional testing without Microsoft sign-in: copy `index.html`, remove the external `<script src>` lines, and inject a mock `window.Store` whose `load()` returns sample `{jobs, cfg}`. Then open it with Playwright.
- User-facing text: plain English, sentence case.

## History

The app began as a claude.ai artifact (that copy used claude.ai's own database, not SharePoint, and is no longer maintained). It then moved to this Teams app on 2 Dec 2026. Features added since: By-job view, Remote PC role (exclusive), Ortho creation needs an analyst and a PC together, job capacity in MW with 10 MW base hours, editable standard steps, and the time-period switch.

Open ideas the owner hasn't decided on yet:
- Book the analyst only for a setup slot on Ortho creation and let the PC run the rest.
- A daily "what's due today" post to the channel via Power Automate.
