# 🛰️ BRC Division Kavach Site Maintenance Dashboard

> A single-file, serverless web dashboard — built entirely on **Google Apps Script + Google Sheets** — for tracking monthly Kavach (RDSO Automatic Train Protection) site maintenance across the BRC Division.

<p align="center">
  <img alt="Platform" src="https://img.shields.io/badge/Platform-Google%20Apps%20Script-4285F4?logo=google&logoColor=white">
  <img alt="Frontend" src="https://img.shields.io/badge/Frontend-React%2018%20(CDN)-61DAFB?logo=react&logoColor=black">
  <img alt="Styling" src="https://img.shields.io/badge/Styling-Tailwind%20CSS-38BDF8?logo=tailwindcss&logoColor=white">
  <img alt="Backend" src="https://img.shields.io/badge/Backend-Google%20Sheets%20as%20DB-34A853?logo=googlesheets&logoColor=white">
  <img alt="License" src="https://img.shields.io/badge/Deployment-Web%20App-informational">
</p>

---

## 📋 What this is

Kavach installations across every station, RIU hut, and RRI location in the BRC-URN section need **monthly maintenance**, signed off with supporting paperwork (and now, VSWR test reports). Tracking that on paper or in a plain spreadsheet doesn't scale — so this project turns a single Google Sheet into the database behind a full, modern web dashboard, with **zero external hosting, zero servers, and zero cost**.

Open the web app, click a month's cell for any location, upload the signed maintenance PDF (and optionally the VSWR report), verify the field engineer via OTP/PIN, and the status updates live for every viewer — Admins get full control over locations, staff, sections, OEMs, and review workflow straight from the browser.

## ✨ Features

### 📊 Live Dashboard
- **12-month × N-location grid** per year, colour-coded **Pending → Review → Done**
- Auto-refreshes every **10 seconds** so everyone sees the same live state
- Filter by **Section**, **Location Type** (Stations / RIU), and **Year**
- Dark mode 🌙 with persistent preference

### 📎 Document Uploads
- **Maintenance Report** upload (PDF, max 10 MB) — the primary compliance record
- **VSWR Report** upload (PDF, max 10 MB) — kept alongside the maintenance file in the same Drive folder
- **Attach VSWR independently** — no need to re-submit the full maintenance form:
  - Add a VSWR to a month whose maintenance report was uploaded long ago
  - Or drop in just the VSWR now and complete the maintenance report later
- Files are auto-organised in Google Drive as `BRC-URN Maintenance Files / <Year> / <Location> /`

### ✅ Verified Sign-off Workflow
- Records **Railway Staff present** and **OEM engineer(s) present**
- OEM staff must **verify identity** via one-time **email OTP** or an admin-issued **6-digit PIN**
- Tracks signed/unsigned pages, inspector comments, and auto-derives status:
  - All signed + no comments → **Done**
  - Otherwise → **Needs Review**

### 🛡️ Admin Control Panel
| Tab | What you manage |
|---|---|
| **Logs** | Last 100 activity entries — uploads, deletes, rejects, accepts |
| **Years** | Add / rename / remove dashboard years |
| **Months** | Choose which months are visible per year |
| **Sections** | Add / rename / remove line sections (e.g. BRC-URN, CYI-GDA) |
| **OEMs** | Add / rename / remove OEM companies (Medha, Siemens, Alstom, Kyosan…) |
| **Locations** | Add / remove Stations & RIU locations, assign them to a section |
| **OEM Staff** | Manage staff directory: name, email, OEM, section access, PIN login |

- **Accept** a report under review, or **Reject** it with a reason (auto-emails the uploader & staff)
- **Delete & reset** a report back to Pending — requires OTP/PIN re-verification from an authorised staff member
- Full **activity log** with email notifications on upload and rejection

### 🧩 Self-Healing Settings
`ensureSettings()` transparently migrates old settings shapes (legacy visible-months arrays, missing `section`/`oem`/`pin` fields, etc.) so the schema evolves without breaking existing deployments.

---

## 🏗️ Architecture

```
┌─────────────────────────────┐        ┌──────────────────────────────┐
│         Index.html           │        │            Code.gs             │
│  React 18 (via CDN, no build)│  HTTP  │  Google Apps Script backend    │
│  Tailwind CSS (CDN)          │◄──────►│  doGet() serves the app        │
│  Babel-in-browser JSX        │ google │  Reads/writes a bound          │
│  google.script.run bridge    │.script │  Google Sheet as the database  │
└─────────────────────────────┘  .run   └──────────────────────────────┘
                                                    │
                                                    ▼
                                        ┌──────────────────────────┐
                                        │   Google Drive            │
                                        │   BRC-URN Maintenance     │
                                        │   Files / <Year>/<Loc>/   │
                                        └──────────────────────────┘
```

- **`Code.gs`** — all server logic: settings management, dashboard data, file uploads (`processUploadWebApp`, `attachVswrWebApp`), report lifecycle (`acceptReportWebApp`, `rejectReportWebApp`, `removeReportWebApp`), OTP emails, and the sheet builder (`buildDashboardSheet`).
- **`Index.html`** — the entire frontend: React components, Tailwind styling, and all UI state, transpiled live in the browser via Babel-standalone (no build step, no npm install — just deploy and go).
- **Google Sheet** — each year gets its own `Dashboard_<year>` sheet acting as the data store; status lives in the cell value, and file links/report details/comments live in the cell's **note**.

---

## 🚀 Deployment

1. Open (or create) a Google Sheet — this becomes your database.
2. **Extensions → Apps Script**, then create/replace:
   - `Code.gs` with the contents of [`Code.gs`](./Code.gs)
   - An HTML file named `Index` with the contents of [`Index.html`](./Index.html)
3. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone** (or restrict to your organisation)
4. Copy the generated Web App URL — that's your live dashboard.
5. Back in the Sheet, use the **🛠️ Maintenance App** menu (added automatically via `onOpen()`) to build the dashboard sheet and launch the app.

No `npm install`, no bundler, no hosting bill — Google runs all of it.

---

## 🔐 Roles & Access

- **Everyone with the link** can view the live grid and upload reports (subject to OTP/PIN verification per OEM staff member).
- **Admins** (users whose Apps Script *active* and *effective* user match — i.e. the script owner/editors) additionally get the **Admin Settings** panel: accept/reject reports, manage staff, sections, OEMs, locations, years, and visible months.

---

## 📁 Repository Structure

```
.
├── Code.gs        # Apps Script backend (data, uploads, admin APIs, sheet builder)
├── Index.html     # Full React/Tailwind single-page frontend
└── README.md
```

---

<p align="center"><sub>Built for the BRC Division Kavach maintenance team — one Google Sheet, one script, zero infrastructure.</sub></p>
