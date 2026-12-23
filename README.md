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

   > Without `.env.local`, you can still sign in using the offline **Demo Login** (any email + MFA code **`246810`**).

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

## Feature & Folder Map

### Already Completed & Merged on `main`
| Feature | Location |
| :--- | :--- |
| **Email-Linked Accounts & Auth** (SQLite `instance/accounts.db`, demo login `246810`, per-email workspace) | `server/accountStore.ts`, `server.ts` (`/api/auth/*`, `/api/account/*`) |
| **Microsoft Outlook OAuth, Mail & Calendar Sync** | `server.ts` (`/api/outlook/*`), `src/components/ask/outlookOAuthClient.ts`, `src/components/ask/liveMailboxMapper.ts` |
| **Mailbox Scan & Flagged Email Safety UI** (PDPA masking, phishing blocks) | `src/App.tsx` (`MailboxFlow`), `src/index.css` |
| **Ask AI Conversational View & PDPA Modals** | `src/pages/AskAI.tsx`, `src/components/ask/*` |
| **15-Minute Meeting Prep Reminder Popup** | `src/App.tsx` (`meeting-popup`), `src/index.css` |

### Core Workflow Features (`feat/priority-notifications-review`)
| Feature | Files | Backend API Endpoints |
| :--- | :--- | :--- |
| **Priority Ranking** (`F2.1`, `F2.2`, `D4`) — Objective scoring (deadline worked backwards from effort, effort, urgency, FCFS tie-breaker) + Dashboard `#1 Top Priority Today` + `My tasks → Today` | `src/features/priority-ranking/TodayPriorityView.tsx`, `src/shared/followUpEngine.ts` | `GET /api/priority/today`, `POST /api/priority/score` |
| **Notifications & 2-Day Cadence Reminders** (`F4.3`, `F4.4`, `N10`) — Configurable `1 / 2 / 3` day cadence (default **2 days**, **no email**), in-dashboard pop-ups (**Mark updated**, **Open task**, **Snooze**, **Dismiss**) | `src/features/notifications/UpdatePromptPopup.tsx`, `src/shared/followUpEngine.ts`, `server/workflowStore.ts` | `GET/PUT /api/settings/cadence`, `GET /api/reminders`, `POST /api/reminders/check`, `POST /api/reminders/:id/respond` |
| **Review Queue & Human Intervention** (`N6`, `D1`, `D3`, `F5.3`) — Sample email extraction, authority-scoped queue (`Manager` & `Director` only; `403` for `Staff` / `Admin`), **Confirm / Edit (Override) / Dismiss**, persistent **Feedback Log**, and **Source-Message Deep Link** | `src/features/review-queue/LiveReviewQueue.tsx`, `src/features/review-queue/SourceEmailModal.tsx`, `src/features/shared/workflowApiClient.ts`, `server/workflowStore.ts` | `POST /api/extraction/run`, `GET /api/review`, `POST /api/review/:id/decision`, `GET /api/feedback`, `GET /api/emails` |

---

## Troubleshooting

- **Page won't load in browser:** Make sure `npm run dev` is running and visit `http://localhost:3000` (not `0.0.0.0:3000`).
- **`Port 3000` or `24678` already in use:** Close any older terminal running `npm run dev`, or run `$env:PORT=3001; npm run dev` in PowerShell.
- **Old Python/Flask files (`app/`, `run.py`):** These are from an earlier October prototype and are **not** used by `npm run dev`.
