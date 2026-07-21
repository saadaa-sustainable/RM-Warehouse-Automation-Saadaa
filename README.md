# RM Dashboard — Material Requisition, RFQ & PO Portal

Google Apps Script web app for **Saadaa Design** fabric warehouse procurement: raise Material Requisitions (MR), collect vendor quotations (RFQ), and issue Purchase Orders (PO/JO) — backed entirely by Google Sheets and Google Drive.

**Stack:** Google Apps Script (V8) SPA · Google Sheets backend · Google Drive file storage · vanilla JS/HTML/CSS.

## Files

| File | Role |
|---|---|
| `src/Code.js` | Backend: all server functions (auth, sheet I/O, ID generation, file uploads, dashboard aggregation, triggers) |
| `src/index.html` | Main SPA: side-nav shell with MR / RFQ / PO forms + instant admin Dashboard tab |
| `src/admin.html` | Standalone admin dashboard (direct `?view=admin` links) |
| `src/appsscript.json` | Manifest: scopes, timezone (Asia/Kolkata), web app config |
| `.clasp.json` | clasp link to the Apps Script project (script ID, `rootDir: src`) |
| `index.html` (repo root) | GitHub Pages entry — branded full-screen embed of the live web app |
| `docs.html` (repo root) | GitHub Pages docs viewer — renders this README, ARCHITECTURE and CHANGELOG client-side |

## GitHub Pages

The repo is published via GitHub Pages (master branch root):

- **App:** `index.html` embeds the production web app in a full-screen iframe — updating the Apps Script deployment updates this page automatically.
- **Docs:** `docs.html` fetches this README from the repo at view time — every `git push` refreshes the docs page with zero build step (`.nojekyll` keeps raw `.md` fetchable).

## Live URLs

- Main forms: `<web-app-exec-url>` → renders `index.html`
- Admin dashboard: `<web-app-exec-url>?view=admin` → renders `admin.html` (admins only)

## Development workflow (clasp)

The Apps Script project is the source of truth for what runs in production. Local files are synced with [clasp](https://github.com/google/clasp).

```bash
# Before starting work — sync latest remote code down
clasp pull

# After making local changes — push to Apps Script
clasp push

# Then mirror to GitHub (updates the Pages site automatically)
git add -A && git commit -m "..." && git push

# Ship to production (updates live app + the GitHub Pages embed)
clasp deploy -i <prod-deployment-id> -d "release note"

# Open the project in the Apps Script editor
clasp open-script
```

> Note: remote `Code.gs` maps to local `src/Code.js` (clasp `rootDir` is `src`).

`clasp push` updates the script but **not** the versioned production deployment — run the `clasp deploy -i …` step (or Apps Script editor → Deploy → Manage deployments → new version) to go live. The head deployment (`/dev` URL) reflects pushes immediately for testing.

## Key references

- `ARCHITECTURE.md`, `CHANGELOG.md`, `CLAUDE.md` — internal docs, kept local only (not in this repo)
- Technical Design Document — internal Google Doc ("RM - Technical" tab)
- Backing spreadsheet — internal ("Warehouse Automation" mastersheet)

## One-time setup (already done in production)

1. All 8 sheets exist in the backing spreadsheet (see ARCHITECTURE.md for names/columns).
2. Master sheets populated: Supplier Codes DB, Type of Trims, Fabric SKU Code, Expected Delivery Days, Vendor name and emails MASTER.
3. Deployed as Web App — Execute as: **Me (deploying user)**, Access: **Anyone**.
4. `setupAutoSync()` run once from the editor — installs the onChange trigger that keeps RFQ row colors in sync when POs are deleted/edited.
