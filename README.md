# FollowUp AI

**IIP Team 34** — AI-assisted task tracking and Ask AI workspace across Outlook and Teams, built with PDPA (Singapore) masking guardrails and human-in-the-loop review.

## What It Does

- **Unified Workspace:** Dashboard, Review Queue, My Tasks, Engagements, Team, Calendar, Reports, and Settings with role-based views (`Director / Associate Director`, `Manager`, `Staff`, `Admin / IT`).
- **Ask AI:** Conversational view over tasks, bottlenecks, and daily schedules with live Outlook context when connected and safe fallback sample data otherwise.
- **Mailbox Scan & Safety Checks:** Parses incoming emails for action items, skips attachments, masks NRIC/FIN and Singapore phone numbers by default, and flags suspicious/phishing or prompt-injection messages.
- **Microsoft Outlook OAuth:** Connects to Microsoft Graph (`Mail.Read`, `Calendars.Read`) via a popup OAuth 2.0 flow with persistent email-linked accounts stored in SQLite (`node:sqlite`).
- **Offline Demo Mode:** Works without Azure credentials using the built-in demo sign-in (verification code `246810`) and isolated per-email workspace state.

## Tech Stack

- **Frontend:** React 19, TypeScript, Vite 8, Tailwind CSS v4, Lucide Icons, `pdfjs-dist`
- **Backend:** Express 4 (`server.ts`), built-in `node:sqlite` (`server/accountStore.ts`), `tsx` for dev
- **Runtime:** Node.js **22.5+** (uses native `node:sqlite`)

## Getting Started

### 1. Install dependencies

```bash
npm install
```

### 2. Configure environment variables (optional for Demo Mode)

Copy `.env.example` to `.env.local` and fill in values if you want live Microsoft Outlook integration:

```env
MICROSOFT_CLIENT_ID=
MICROSOFT_CLIENT_SECRET=
MICROSOFT_TENANT_ID=common
APP_URL=http://localhost:3000
ACCOUNTS_DB_PATH=instance/accounts.db
```

For local Microsoft OAuth sign-in, register `http://localhost:3000/auth/callback` as a **Web** redirect URI in your Microsoft Entra ID app registration.

> Never commit `.env.local`, `instance/*.db`, `instance/*.db-shm`, or `instance/*.db-wal`.

### 3. Run locally

```bash
npm run dev
```

Open `http://localhost:3000`.

## Available Scripts

| Command | Description |
| :--- | :--- |
| `npm run dev` | Start the Express + Vite dev server on port `3000` |
| `npm run lint` | Run TypeScript type checking (`tsc --noEmit`) |
| `npm run build` | Build the production frontend bundle into `dist/` |
| `npm start` | Run the production server (`node server.ts`) |

## Repository Structure

```text
├── server.ts                  # Express API, Microsoft OAuth flow, and Vite/static server
├── server/accountStore.ts     # SQLite account & session store (node:sqlite)
├── src/
│   ├── App.tsx                # Main application shell, RBAC views, and MailboxFlow
│   ├── pages/AskAI.tsx        # Ask AI workspace and PDPA controls
│   ├── components/ask/        # OAuth client, live mailbox mapper, AI/Graph adapters, cards
│   ├── mockData.ts            # Fallback sample tasks, meetings, and activity logs
│   └── mockStream.ts          # Simulated streaming responses for Ask AI
├── ARCHITECTURE.md            # Target production Azure architecture & PDPA controls
├── app/                       # Earlier Python Flask prototype (separate from npm run dev)
├── eval/ & tests/             # Evaluation dataset and tests for the Flask prototype
└── .env.example               # Environment variable template
```

## Notes & Prototype Limits

- **Human-in-the-loop:** Extracted tasks and follow-ups require manual review before being treated as final; attachments are never opened or downloaded.
- **Target Architecture:** Azure OpenAI, Entra ID OBO, and Key Vault wiring are documented in [`ARCHITECTURE.md`](ARCHITECTURE.md) and stubbed in `src/components/ask/aiProvider.ts` and `src/components/ask/graphAdapter.ts`.
- **Legacy Flask Prototype:** `run.py`, `app/`, `eval/`, and `tests/` belong to an earlier Python prototype and are not used when running the React + Express app.
- **Security before production:** Demo login (`/api/auth/demo-login`) should be disabled or gated, CSRF protection added to JSON endpoints, and stored OAuth tokens encrypted before any real-data deployment.
