# APEC Homes Utility Bill Submission — Hosting-Ready Multi-File Package (v3.9.0)

This package is pre-configured and ready for 1-click static & PWA-installable deployment on **GitHub Pages**, **Netlify**, **Vercel**, **Google Sites**, or any static web host.

## Included Files
- `index.html`: Fully self-contained, responsive APEC Homes Utility Bill Submission Portal (`v3.9.0`) with full feature parity to the live React preview:
  1. **Authentication & Optional "Remember Me" Persistence** (preserves existing SHA-256 / Google Sheet `UserData` auth with dummy test seeds removed; persists session in `localStorage` when checked or `sessionStorage` when unchecked, with live `BANNED`/`RETIRED` revocation checks and zero plain-text password storage)
  2. **Portal Overview & Quick Actions** (live Announcements sync, 7 workflow quick-action cards including Batch SOA Intake and One-Time Bill Payment & Status, Upcoming Due Dates & Lapsed Accounts panels, resolution-adaptive PC Wide layout, and 6 selectable themes)
  3. **Request Bill Payment** (Power & Water filing with strict file naming `billmonth_accountnumber_duedate`, active-account enforcement that blocks `Inactive` accounts with an explicit `Blocked · Inactive` warning, anti-double-posting lock, and **2-Step Timeline Duplicate / Same-Month Safeguard**: Step 1 inline warning + confirmation -> Step 2 full Existing Account Ledger + randomized strictly case-sensitive confirmation phrase with copy/paste disabled)
  4. **View Request Bill Payment Status** (100% internal Payment Status sync via Direct Read-Only `Utility Bill V2027` feed `?action=getIrV2027` + automatic `IR_RFPReqV2027` transition fallback + legacy `IR_RFPReq` & `IR_PRFPayment` backfill + `AI_SOA_Extractions` — zero `LUT_RBP_Status` formula dependency, December-in-January adjustment, safe automatic **revert-to-`PENDING`**, dedicated **`Actions`** column between `Request ID` and `Requestor` with `Inspect / Edit`, mod-gated `Timeline` & `12-Mo Ledger` buttons, Admin/Mod **`Wrong Attachments (N)`** toggle filter, Viber Number kept in Inspector detail view, Split-Screen Request Inspector with upgraded `₱0.00` Free-Tier AI Statement Reader, Admin Override `✓ Mark Verified` / `⚠ Tag Wrong Attachment`, and Mod-Access-gated `CANCEL` / `REJECTED` visibility)
  5. **Batch SOA Intake & Splitting (`SUBADMIN_BATCH_UPLOAD`)** (scanned hard-copy multi-SOA Meralco PDF splitting by `Account Number / SIN + Due Date` via `pdf-lib`, Billing Cycle duplicate checks vs `Request Bill Payments` & Direct V2027, interactive thumbnail review with `Merge ↑` / `Split` / `Rotate 90°` / `Drop`, local split `.zip` backup, CSV export, and strict Two-Script Routing: Listed & Active -> Untouched Script #1 Route 1A + `Bulk_SOA_Extractions`; Unlisted / Inactive -> Script #2 dedicated `APEC Bulk Unlisted SOAs` folder + `Bulk_SOA_Extractions` only)
  6. **Enroll New Utility Bill & View Enrollment Status** (unique `ENR-...` IDs, dual Google Drive attachment uploads, live ledger, and Split-Screen Inspector)
  7. **One-Time Bill Payment & Status (`EXP_ONETIME_PAYMENT` / Module 5)** (strict JPEG/PNG/PDF upload validation, sequential 3-file Google Drive uploads via `uploadOneTimeFile`, verified Google Sheet row write to `"One Time Bill Payments"`, lossless reading of existing & manual GSheet rows, separated `RFP No.` and `RFP Date` columns, and clickable attachments for authorized moderators)
  8. **Admin Actions & System Setup (4-Module Filtered Layout)** (`1. Regular Bill & Enrollment`, `2. One-Time Bill Payment`, `3. Free AI Statement Reader`, `4. Users & Biller Accounts`) plus User Management (SHA-256 passwords & `[MODS:...]` RBAC) and Account Management (`Billers` / `FILEDBY` + **Running Account Status History** modal writing to `Account_Status_History`)
  9. **Live-Synced Reports** (User Activity Report with Wrong Attachments & One-Time Payments metrics/filters, Account History 12-Month Matrix & Due & Lapsed Tracker with default inactive-account exclusion + **`Include Inactive (N)`** toggle and red `INACTIVE` badges, Historical Payment Timeline modal, automatic live Google Sheets refresh on tab open + manual Refresh buttons, and 1-click CSV exports)
- `404.html`: SPA fallback route for GitHub Pages (identical standalone copy of `index.html`).
- `manifest.webmanifest`, `sw.js`, `pwa-icon-192.png`, `pwa-icon-512.png`, `pwa-icon-maskable-512.png`: Progressive Web App (PWA) manifest (with adaptive `portal > OS` title-bar theming across all 6 portal themes + OS Light/Dark fallback), Network-First app-shell Service Worker (strictly Network-Only for Google Sheets / Apps Script / Drive), and launcher icons so the portal works as a regular browser web app AND can be installed as a standalone desktop/mobile app on GitHub Pages, Netlify, and Vercel.
- `_redirects`: SPA rewrite rule (`/* /index.html 200`) for Netlify.
- `netlify.toml`: Zero-config build & redirect rules for Netlify.
- `vercel.json`: Clean URL & rewrite rules for Vercel.
- `.nojekyll`: Bypasses Jekyll processing on GitHub Pages so files starting with `_` (like `_redirects`) are served properly.
- `apechomes-logo.png`: High-resolution APEC Homes brand logo asset.
- `favicon.png`: Official APEC Homes Bill Submission browser tab icon.
- `Dedicated_AI_AppsScript.js`: Unified Google Apps Script (`v3.9.0-batch-soa-intake`) handling `UserData`, `Announcements`, `Account_Status_History`, `AI_SOA_Extractions`, **`Bulk_SOA_Extractions`** + dedicated **`APEC Bulk Unlisted SOAs`** folder uploads, text-only cell edits, One-Time Bill Payment sequential Drive uploads + verified sheet writes, and the private read-only **`Utility Bill V2027` Direct Feed (`?action=getIrV2027`)**.
- `OneTimePayment_Isolated_AppsScript.js`: Standalone isolated Google Apps Script exclusively for One-Time Bill Payment (`One Time Bill Payments` tab + personal Drive folder `1u7lR6OCbzoYfmLXe4TGeQ2LyGJiLHDa5`).
- `GoogleAppsScript_Code.js`: Master All-Uploads Google Apps Script covering Bill Payment Requests, Enrollments, and One-Time Payments.
- `PATCH_NOTES.txt`: Complete version history and release changelog.
- `WORKFLOW_UI_UX_DATAFLOW.md` & `ui-snapshots/`: Complete living Workflow, UI/UX & Data-Flow Blueprint (self-contained Markdown report with all 15 feature UI snapshots embedded offline, downloadable directly from the Administrator Packages menu).
- `README.md`: Deployment instructions and architecture guide.

---

## Deployment Option 1: GitHub Pages
1. Create or open your GitHub repository (e.g., `apechomes-bill-submission`).
2. Extract `apechomes-bill-submission-hosting-ready.zip` and commit/push all files to your repository's `main` branch root (`/`).
3. In your GitHub repo, go to **Settings** -> **Pages**.
4. Under **Build and deployment** -> **Source**, select `Deploy from a branch`, choose branch `main` and folder `/(root)`, then click **Save**.
5. Your portal will be live at `https://<your-username>.github.io/<repo-name>/`.

---

## Deployment Option 2: Netlify / Universal Static Hosting / Google Sites
1. Go to https://app.netlify.com/drop (or your static host / Vercel / Google Sites).
2. Unzip `apechomes-bill-submission-hosting-ready.zip` and drag the extracted folder directly into the upload box (or paste `index.html` into Google Sites `Embed Code`).
3. Your portal will be live immediately with automatic HTTPS.

---

## Google Sheet Connectivity
- **Bill Payment & Endorsement Spreadsheet**: `1WI4CA4hy1s3oyCZLvgDVA1SeJSj9gN2BfLLeRpUmZDA`
  - Tab `Billers` (`Col A`: Account No, `Col B`: Site, `Col C`: Biller, `Col D`: FILEDBY)
  - Tab `Request Bill Payments` (Live payment requests & statuses)
  - Tab `IR_RFPReq` (Legacy pre-V2027 historical payment timeline archive)
  - Tab `IR_PRFPayment` (Legacy PRF/Online pay dates automatically merged into historical records)
  - Tab `LUT_RBP_Status` & `IR_RFPReqV2027` *(Retired / Transition Fallback Only once `v3.8.1-direct-v2027` is deployed)*
  - Tab `New Bill Endorsement` (Utility bill enrollment ledger)
  - Tab `One Time Bill Payments` (17-column One-Time Bill Payment ledger synced with Drive folder `1u7lR6OCbzoYfmLXe4TGeQ2LyGJiLHDa5`)
- **User Database, Announcements, Account Status History & AI Extractions Spreadsheet**: `1YvMBpPb3s1BVri5WvSSnbbjb0i3zIRk026eJVfciBKY`
  - Tab `UserData` (User credentials, roles, module permissions `[MODS:...]`, email, viber, site)
  - Tab `Announcements` (Live portal overview announcements)
  - Tab `Account_Status_History` (Append-only running audit log for Active/Inactive utility account transitions — latest row determines current status without touching the Billers upload sheet)
  - Tab `AI_SOA_Extractions` (22-column dedicated Free AI SOA extraction cache keyed by `Request ID`)
  - Tab `Bulk_SOA_Extractions` (25-column Batch SOA Intake extraction & split-file audit ledger with Col I Account/SIN plain-text formatting; unlisted/inactive split PDFs upload to auto-created Drive folder `APEC Bulk Unlisted SOAs`)
- **Private Bills Processing System Spreadsheet (`Utility Bill V2027`, Strictly Read-Only via `?action=getIrV2027`)**: `1gcA-Mia4mQowKvCqFAQD0bJUuxDzpirgkowPqz04swc`
  - Tabs `RFP_Request`, `SOA`, `Online_Payment`, `CV_OR` joined in memory with 60-second `CacheService` caching (zero `IMPORTRANGE`, zero link sharing)
