# SCoR CPGRAMS Daily Report (Web App)

This is a local/offline-capable static web app (also ready for online hosting) that generates your daily CPGRAMS report as **PDF** and **PPT**.

## What it does
- Uploads CPGRAMS Excel export (Age Wise Pendency Detail).
- Auto-fills Cumulative Status from the uploaded cumulative/age-wise pendency Excel.
- Fetches subject/brief history from the two saved Google Sheets (PG / SG) by Registration/Case No (with CSV/Excel fallback).
- Shows cumulative status (formation to till date, as on selected report date).
- Shows Pending CPGRAMS Appeals table (from saved appeals sheet) with Sl. No, Division/Dept, Pending Total.
- Shows the unit-wise breakup for pending cases > 15 days.
- Generates a downloadable PDF and PPT report.

## Open online (recommended)
This folder is ready to host as a static website (no backend needed).

### Option A — GitHub Pages (free, best for  use from anywhere)
1. Create a GitHub repo (or use an existing one).
2. Copy this project into the repo (keep the cpgrams-report/ folder and .github/workflows/deploy-cpgrams-report.yml).
3. Push to the main branch.
4. In GitHub repo: **Settings → Pages → Source = GitHub Actions**.
5. Open the deployed URL shown by the workflow, then open / (the app is the site root when this folder is deployed).

After deployment, you can open the report generator from any device (office/home/mobile) using that URL.

### Option B — Netlify / Cloudflare Pages (drag-and-drop)
- Upload/deploy the cpgrams-report folder as a static site.
- The entry file is index.html.

## Open locally
- Easiest (Windows): double-click Open-CPGRAMS-Report.cmd
- Or double-click index.html
- Or run a local server from this folder:
  - python -m http.server 8000
  - then open http://localhost:8000

## Notes
- PDF/PPT/Excel processing works offline (vendor libraries are bundled in ssets/vendor/).
- Direct online fetch from Google Sheets needs internet and sheet access (Anyone with the link - Viewer). If browser blocks fetch, download the sheet as CSV and upload it in the app.
- The subject sheets are prefilled as PG/SG links (you can replace them in the UI).
- The cumulative status is auto-read from the uploaded Excel (no manual entry).

## Files
- index.html - UI
- ssets/app.js - parsing + report generation logic
- ssets/style.css - styles
- ssets/vendor/ - offline libraries
- Open-CPGRAMS-Report.cmd - Windows launcher
- .github/workflows/deploy-cpgrams-report.yml - GitHub Pages deployment workflow (repo root)
