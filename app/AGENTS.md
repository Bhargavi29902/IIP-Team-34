# AGENTS.md — FollowUp AI

**Project Owner:** Bhargavi (`Bhargavi29902`)
Engineering guidelines and project conventions for coding agents working in this repository.

---

## 1. Tech Stack & Commands

- **Frontend:** React 19, TypeScript, Vite 8, Tailwind CSS v4 (`@import "tailwindcss";` in `src/index.css`), Lucide icons
- **Backend:** Express (`server.ts`, running with `tsx server.ts` on port `3000`, mounting `vite.middlewares` in dev). Loads `.env.local` then `.env`. Accounts and sessions live in SQLite (`instance/accounts.db`) via Node's built-in `node:sqlite` (needs Node 22.5+; developed on Node 24).
- **Scripts (`package.json`):**
  - `npm run dev` — Start Express + Vite dev server on port `3000`
  - `npm run lint` — TypeScript check (`tsc --noEmit`)
  - `npm run build` — Production frontend bundle (`vite build`)
  - `npm start` — Run production server (`node server.ts`)

---

## 2. Repository Map

| Path | Purpose |
| :--- | :--- |
| `server.ts` | Express server (`createApiRouter(accountStore)`), Microsoft OAuth 2.0 popup/callback flow that creates or signs into an email-linked account, `HttpOnly` session cookie (`followup_outlook_session`), `/api/auth/*` (`url`, `me`, `demo-login`, `logout`), `/api/account/*` (`profile`, `workspace`), and `/api/outlook/*` proxy endpoints (`status`, `messages`, `calendar`, `disconnect`, `session`) |
| `server/accountStore.ts` | `AccountStore` on `node:sqlite`: `accounts` + `auth_sessions` tables, hashed session tokens, per-account Outlook tokens and `workspace_json`, known-email role matching, `#EXT#` email normalisation |
| `src/App.tsx` | Main application shell, RBAC role switching, `localStorage` persistence (`followup-ai-demo-store-v1`), Login/MFA, Dashboard, Review Queue, My Tasks, Projects, Team, Calendar, Reports, Settings, Outlook Consent, and Mailbox Scan (`MailboxFlow`) |
| `src/index.css` | Global theme tokens, Tailwind entry, layout styles, Ask AI styles, and Mailbox scan/summary/flagged styles |
| `src/pages/AskAI.tsx` | Ask AI conversational UI, live Outlook sync, consent modal, PDPA `"Show full"` toggle, activity log, and privacy panel |
| `src/components/ask/liveMailboxMapper.ts` | Converts live `/api/outlook/messages` and `/api/outlook/calendar` payloads into `MailboxEmail`, `AskTask`, and `TodayMeeting` objects with SGT formatting, NRIC/phone masking, and phishing/prompt-injection checks |
| `src/components/ask/outlookOAuthClient.ts` | Browser client helpers for OAuth popup, in-memory token sync, cookie hydration, account session (`/api/auth/me`, demo login, logout), profile and workspace sync, and fetching `/api/outlook/messages` & `/api/outlook/calendar` |
| `src/components/ask/aiProvider.ts` | `AiProvider` interface and `MockProvider` response logic (supports both live Outlook context and fallback sample data) |
| `src/mockStream.ts` | Simulated streaming phases and live message counts for Ask AI |
| `src/mockData.ts` | Fallback Ask AI tasks, today's meetings, suggestion chips, mock Entra profiles, and activity logs |
| `ARCHITECTURE.md` | Target production Azure architecture (Azure App Service, Key Vault, Entra ID OBO, Azure OpenAI Singapore) |

---

## 3. Core Product Rules (Preserve Across Edits)

1. **Primary User & Mailbox Ownership:**
   - The active Manager persona and mailbox owner is **Priya Nair** (`priya.n.cla@outlook.com`), **not** Karen Lim.
   - Keep `PRIYA_DEFAULT_MAILBOX_USER`, seeded notifications, tasks, engagements, fallback sample emails, and `localStorage` migration (`normalizePersonName`) aligned to Priya Nair.
2. **Authentication & Post-Login Flow:**
   - The primary login is Microsoft/Outlook OAuth, which maps the signed-in email to a persistent account in `instance/accounts.db`. Known directory emails auto-match a role (see `KNOWN_DIRECTORY_ACCOUNTS` in `server/accountStore.ts`); any other email defaults to `Manager`.
   - Offline Demo Login is secondary: it takes any email plus MFA code `246810` and is served by `POST /api/auth/demo-login`. Do not ship it enabled to production.
   - Workspace state is isolated per email (server `workspace_json` plus `localStorage` key `followup-ai-demo-store-v1:<email>`). Do not reintroduce the old global `followup-ai-demo-store-v1` key.
   - Signing in goes directly to the Dashboard (do not re-enable `permissions` or `onboarding` redirect screens after MFA).
   - Never display `"Outlook connected"` status banners on Dashboard or Ask AI; keep Outlook connection persistence across reloads/re-logins.
3. **Live Outlook Data First:**
   - When `outlookConnected === true`, both **Check mailbox** (`MailboxFlow`) and **Ask AI** (`AskAI.tsx`) must fetch real `/api/outlook/messages` and `/api/outlook/calendar` data rather than displaying static demo emails.
   - Handle expired sessions (`401`) and empty inboxes gracefully with explicit UI states.
4. **OAuth & Security Hygiene:**
   - Never expose `MICROSOFT_CLIENT_SECRET`, Azure OpenAI keys, or Microsoft OAuth access tokens to frontend code, `VITE_*` vars, or `localStorage`.
   - Never commit `instance/*.db`, `instance/*.db-shm` or `instance/*.db-wal` (they hold live Outlook tokens; they are gitignored). Never commit `.env.local`.
   - Register `http://localhost:3000/auth/callback` as a **Web** redirect URI in the Azure app for local sign-in; a missing URI shows `invalid_request: redirect_uri is not valid`.
   - Outlook tokens are currently stored unencrypted in SQLite and the JSON API has no CSRF protection; fix both before any real deployment.
   - Keep Microsoft OAuth authority compatible with both `/common` and `?authority=consumers` for personal `@outlook.com` accounts, and do not send redundant `scope` params on the `/token` code exchange.
5. **PDPA & Email Safety Guardrails:**
   - Attachments must never be read or downloaded (`Attachments are never opened or downloaded`).
   - Mask NRIC/FIN numbers and Singapore phone numbers by default.
   - Disable task creation on `Likely phishing` emails and enforce a minimum 5-character reason before marking a flagged email safe.

---

## 4. Known Open QA Findings (Pending Fix)

- **Token leak in Git history:** `instance/accounts.db*` was pushed to `origin/main` in commit `893b2a7` and holds a live Outlook token. It is untracked on `login-feature` but still in history; revoke the token, consider rotating the client secret, and optionally purge history.
- **Unconfirmed login decisions:** starter data for brand-new emails (currently the seeded tasks/engagements remapped to the new name) and persisting the top-bar role switcher to the account were implemented as assumptions.
- **Legacy Flask prototype:** `run.py`, `app/*.py`, `app/blueprints`, `app/templates` are an older Python app with its own `priya@demo.local` login. It is not used by `npm run dev` and is separate from the account system above.

- **Header Overflow:** Top navigation overflows horizontally at `<= 1440px` (`1024px–1440px`) and `375px` mobile, clipping the profile menu button (`PN`) off-screen to the right.
- **Ask AI RBAC Alignment:** Switching the top-bar role to `Admin / IT` does not block `Ask AI` (unlike other task views), and `AskAI.tsx` maintains its own `Manager | Staff` toggle decoupled from the top-bar `Viewing as` selector.
- **Console Errors:**
  - `Reports` nests a `<Button kind="ghost" icon="download">` inside an outer `<button>` (`<button>` cannot be a descendant of `<button>`).
  - Missing unique `key` props appear in rendered lists inside `Review`, `Engagements` (`Projects`), `Team`, and `EdgeCaseLab`.
- **Accessibility:** The `Sign in with Microsoft` button and onboarding tour dot buttons render without accessible names in the accessibility tree.
