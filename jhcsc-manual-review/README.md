# JHCSC Manual Review System — Batch 2 Stakeholder Consultation

Frontend (separate pages) on **GitHub Pages** + one backend file (`Code.gs`) on **Google Apps Script**, with a **Google Sheet** as the database.

```
apps-script/Code.gs          ← the whole backend (paste into Apps Script)
apps-script/appsscript.json  ← manifest (Drive v3 + web app settings)
index.html                   ← welcome / choose role
home.html                    ← dashboard
library.html  submit.html  access.html
issues.html   workspace.html  admin.html
assets/css/style.css   assets/js/app.js   assets/js/config.js
```

## 1. Backend (Google Apps Script)
1. Go to https://script.google.com → **New project**. Name it `JHCSC Manual Review API`.
2. **Project Settings** → tick *Show "appsscript.json" manifest file in editor*. Replace its content with `apps-script/appsscript.json`.
3. Replace the contents of `Code.gs` with `apps-script/Code.gs`.
4. Check **Services (+)** shows **Drive API v3** (the manifest adds it; add it manually if missing).
5. Select function **`mr2Setup`** → Run → authorize. This creates the Google Sheet database (link is in the log).
6. Select **`mr2SetAccessCodes`** → Run → open **Execution log** and copy the generated codes for PROPONENT / ITWG / CHAIR / ADMIN. (You can change them later in *Project Settings → Script properties* as `MR2_<ROLE>_CODE`.)
7. **Deploy → New deployment → Web app** · Execute as **Me** · Who has access **Anyone** → Deploy. Copy the URL ending in `/exec`.
8. The manuals folder (`1T8jOkUvwZ6nx3ZzYi_PhTOTajU2Nh2sS`) must be accessible to the account that owns the script. For the in-page PDF preview, set the folder to *Anyone with the link → Viewer* (otherwise readers can use "Load via system", which streams the PDF through the script).

> After changing `Code.gs`, use **Deploy → Manage deployments → Edit → New version** so the same URL serves the update.

## 2. Frontend (GitHub Pages)
1. Open `assets/js/config.js` and paste the `/exec` URL into `API_URL`.
2. Create a GitHub repo, upload everything **except** the `apps-script/` folder (or keep it — it is harmless).
3. Repo → **Settings → Pages** → Source: *Deploy from a branch* → `main` / `(root)` → Save.
4. Open `https://<user>.github.io/<repo>/`.

## 3. First use
1. Open the site → **Administrator** (enter ADMIN code) → *Admin → Manuals → Sync from Drive*. Manuals and their Drive comments are imported.
2. Fill in version / proponent office / scope per manual; *Reviewers* tab → assign ITWG reviewer emails to each manual; *Settings* tab for logo, dates and report folder.
3. Share the site link with stakeholders. Give ITWG / Chair / Proponent their codes privately.

## Roles
| Role | Needs code | Can do |
|---|---|---|
| Stakeholder | no | read manuals, comment, discuss, request reviewer access |
| Proponent | yes | respond to comments with reasons |
| ITWG | yes + assigned email | vote, verify, link manuals, sync Drive, reports |
| Chair | yes + email | approve/return issues, decide access requests |
| Admin | yes | settings, assignments, manual register, ERP handoff, reports |

Workflow: comment → discussion/votes (threshold = half of assigned reviewers, rounded up) → proponent response → ITWG verifies → Chair archives → Admin marks *Sent to ERP* (blocked while related issues remain open).

## Notes
- Sessions last 6 hours; 8 wrong access-code attempts lock a role for 10 minutes.
- Spreadsheet formula injection is blocked (cells starting with `= + - @` are stored as text).
- Votes are matched to the assigned reviewer **email**; keep the ITWG code private, since anyone holding it can type an assigned email.
- Apps Script quotas apply (about 20,000 URL/API calls per day on consumer accounts); fine for a campus-sized consultation.
