# FollowUp AI — Team 34 (IT2134)

**Spot the task, assign it, track it. No more chasing.**

FollowUp AI is a Node.js (Express) + React + TypeScript web app for **CLA Southeast Asia** that captures follow-up tasks from Outlook emails, enforces human-in-the-loop review, ranks daily priorities objectively, and sends in-dashboard 2-day cadence reminders (no email spam).

---

## Prerequisites

- **Node.js `22.5+`** (required for built-in `node:sqlite`; developed on Node 24)
- **npm**

Check your version:
```powershell
node -v
```

---

## Quick Start (Local Development)

1. **Install dependencies:**
   ```powershell
   npm install
   ```

2. **(Optional) Configure Microsoft / Outlook OAuth:**
   Copy `.env.example` to `.env.local` and fill in your unquoted values:
   ```env
   MICROSOFT_CLIENT_ID=your-client-id
   MICROSOFT_CLIENT_SECRET=your-client-secret
   MICROSOFT_TENANT_ID=common
   ```
   Ensure `http://localhost:3000/auth/callback` is registered under **Authentication → Web** in your Azure App Registration.

   > Without `.env.local`, you can still sign in using the offline **Demo Login** (any email + MFA code `246810`).

3. **Start the server (Express API + Vite frontend):**
   ```powershell
   npm run dev
   ```

4. **Open in your browser:**
   ```
   http://localhost:3000
   ```
   *(On Windows, open `http://localhost:3000`, not `http://0.0.0.0:3000`.)*

---

## Available Scripts

| Command | Description |
| :--- | :--- |
| `npm run dev` | Start Express + Vite dev server on port `3000` |
| `npm run lint` | Run TypeScript type check (`tsc --noEmit`) |
| `npm run build` | Build production frontend bundle into `dist/` |
| `npm start` | Start server using Node's native TypeScript runner (`node server.ts`) |

---

## Key Features

- **Email-Linked Accounts & Outlook OAuth (`server/accountStore.ts`, `server.ts`):** SQLite-backed accounts (`instance/accounts.db`, gitignored), hashed sessions, per-email isolated workspaces, live Outlook Mail & Calendar sync.
- **Objective Priority Ranking (`src/shared/followUpEngine.ts`, `/api/priority/*`):** Scores open tasks by deadline worked backwards from effort (`Low` 0.5d / `Medium` 1.5d / `High` 3d), effort, urgency, and first-come-first-served queue age. Surfaced in **Dashboard** (`#1 Top Priority Today`) and **My tasks → Today**.
- **2-Day Cadence Update Prompts (`/api/reminders/*`, `/api/settings/cadence`):** In-dashboard status check pop-ups (configurable `1 / 2 / 3` days, default **2 days**, **no emails sent**), with **Mark updated**, **Open task**, **Snooze**, and **Dismiss**.
- **Authority-Scoped Human Review Queue (`/api/review/*`, `/api/extraction/run`, `/api/feedback`):** Sample/imported email extraction routed strictly to authorised `Manager` and `Director / Associate Director` roles (`Staff` and `Admin / IT` blocked with `403`). Supports **Confirm**, **Edit / override**, and **Dismiss** (reason required) with a persistent **Feedback Log** and deep-linked **Source message** quote viewer.
- **PDPA & Safety Controls:** Attachments are never read, NRIC/phone numbers are masked by default, and `Likely phishing` items cannot create tasks.

---

## Troubleshooting

- **Page won't load in browser:** Make sure `npm run dev` is running and visit `http://localhost:3000` (not `0.0.0.0:3000`).
- **`Port 3000` or `24678` already in use:** Close any older terminal running `npm run dev`, or run `$env:PORT=3001; npm run dev` in PowerShell.
- **Old Python/Flask files (`app/`, `run.py`):** These are from an earlier October prototype and are **not** used by `npm run dev`.
