# SESSION.md — Collaboration & Change Log

**Owner / Collaborator:** Bhargavi (`Bhargavi29902`)
Record of what was accomplished during this working session, separating Bhargavi's own actions from assistant-implemented changes.

---

## 1. What Bhargavi Did (User-Owned Work)

- **Microsoft Entra / Azure App Configuration:** Created and configured the OAuth app credentials (`MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET`, `MICROSOFT_TENANT_ID`, redirect URI `/auth/callback`) in AI Studio Secrets, and updated the secret directly when diagnosing `invalid client secret` errors.
- **Live Testing & Bug Discovery:** Tested the real Outlook sign-in flow end-to-end, shared screenshots of OAuth failures (`Screenshot 2026-12-06 at 21.13.58.png`) and broken mailbox scan layout (`Screenshot 2026-12-06 at 21.39.33.png`), caught the disconnect-on-relogin regression, and defined the core product requirements:
  - Keep Outlook connected once authorized even after signing in again.
  - Improve the UI of `"Checking your mailbox"` and `"Mailbox scan complete"`.
  - Use actual live mail from the signed-in Outlook inbox, and ensure all account/mailbox ownership belongs to **Priya Nair** rather than **Karen Lim**.
- **GitHub Sync Setup:** Connected/synced the workspace with `https://github.com/Bhargavi29902/IIP-Team-34.git` through the AI Studio interface.

---

## 2. What I Helped Build & Fix

### A. Microsoft Outlook OAuth & Persistent Session
- Updated `server.ts` and `src/components/ask/outlookOAuthClient.ts` to support `/common` and `?authority=consumers` for personal `@outlook.com` accounts, fix token exchange handling, and store OAuth sessions in server-side memory backed by an `HttpOnly` cookie (`followup_outlook_session`).
- Kept `outlookConnected` and `outlookUser` synced across sign-ins and reloads without showing `"Outlook connected"` banners on Dashboard or Ask AI, and skipped post-MFA `Permissions` / `Onboarding` screens.

### B. Mailbox Scan & Flagged Review UI Redesign
- Added missing styles in `src/index.css` for `.mailbox-scan`, `.scan-steps`, `.scan-complete`, `.scan-counts`, `.scan-stat`, `.mailbox-summary-list`, `.flagged-layout`, `.flag-checks`, `.troubleshooting-help`, `.tabular-nums`, and mobile breakpoints.
- Updated `MailboxFlow` (`src/App.tsx`):
  - Removed the duplicate top info banner.
  - Built a 6-step scan progress tracker showing Priya's mailbox context and live-vs-sample status.
  - Styled `"Mailbox scan complete"` with clickable `Safe` / `Suspicious` / `Likely phishing` tiles, triage counts (`actionable tasks`, `FYI`, `unclear`, `skipped attachments`), and empty-inbox fallback actions.
  - Replaced hardcoded static security checks (such as `payments.example.net`) in `Review suspicious emails` with dynamic per-email checks (`origin`, `replyTo`, authentication headers, shortened/lookalike URLs, prompt injections, attachments) plus an empty-state guard.

### C. Live Outlook Email & Calendar Hydration
- Created `src/components/ask/liveMailboxMapper.ts` to transform live `/api/outlook/messages` and `/api/outlook/calendar` payloads into `MailboxEmail`, `AskTask`, and `TodayMeeting` models with `Asia/Singapore` (SGT) timestamps, NRIC/phone masking, attachment skipping, and risk detection.
- Wired live Outlook fetching into `MailboxFlow` (`src/App.tsx`), `src/pages/AskAI.tsx`, `src/components/ask/aiProvider.ts`, and `src/mockStream.ts` so both **Check mailbox** and **Ask AI** read live messages when connected and show live header/footer badges.

### D. Account & Mailbox Migration to Priya Nair
- Switched all mailbox recipients, salutations, sample emails, Review Queue source records, Shared mailbox options, `mockData.ts` (`ENTRA_MOCK_USERS`, `TODAY_MEETINGS`, `INITIAL_ACTIVITY_LOG`, `SUGGESTION_CHIPS`), and the signed-in Manager account (`PEOPLE`, top-bar profile `PN`, Dashboard `"Good morning, Priya"`, notifications, tasks, engagements, team views, and audit logs) from **Karen Lim** to **Priya Nair** (`priya.n.cla@outlook.com`).
- Added automatic `localStorage` migration (`normalizePersonName`) so previously saved `Karen Lim` demo state updates cleanly to `Priya Nair`.

### E. Verification & Strict QA Pass
- Verified TypeScript (`tsc --noEmit`) and production build (`vite build`) pass with zero errors.
- Verified rendered screens and mocked live Outlook responses via Playwright on desktop (`1680px`, `1440px`, `1280px`, `1024px`) and mobile (`375px`).
- Documented remaining QA findings in `AGENTS.md` (header overflow at `<= 1440px` / `375px`, Ask AI `Admin / IT` & `Staff` RBAC sync, nested `<button>` on `Reports`, missing list `key` warnings, and unlabeled sign-in/onboarding dot buttons).

### F. Local Setup & Dependency Fix (Lucio, 16 Dec 2026)
- `npm install` failed with `ERESOLVE` because `package.json` pinned `esbuild@^0.25.0` while `vite@8.4.4` needs `^0.27 || ^0.28`. Bumped `esbuild` to `^0.28.0`; `npm install`, `npm run lint` and `npm run build` pass.
- Ran the app locally with `npm run dev` on `http://localhost:3000`.

### G. Email-Linked Account Login (branch `login-feature`)
- **Request:** bridge the existing Outlook OAuth connection to a real account linked to the user's email.
- **Decisions made with Lucio:** real Microsoft/Outlook OAuth sign-in lands on the Dashboard, with an offline Demo Login (`246810`) kept as a secondary option; accounts stored in a dedicated SQLite DB via Node's built-in `node:sqlite`; known directory emails auto-match a role and new Outlook emails default to `Manager`; workspace data is isolated per email.
- **Backend:**
  - New `server/accountStore.ts` (`AccountStore`): `accounts` and `auth_sessions` tables in `instance/accounts.db`; session tokens stored as SHA-256 hashes; per-account Outlook access/refresh tokens; per-account `workspace_json`; `#EXT#` guest UPN email normalisation.
  - `server.ts` rewritten around `createApiRouter(accountStore)`: loads `.env.local` then `.env`; `/auth/callback` now creates or signs into the email-linked account; added `GET /api/auth/me`, `POST /api/auth/demo-login`, `POST /api/auth/logout`, `PATCH /api/account/profile`, `GET/PUT /api/account/workspace`. Existing `/api/outlook/*` routes kept and now resolve through the account session.
- **Frontend:**
  - `src/components/ask/outlookOAuthClient.ts`: added account session, demo login, logout, profile and workspace helpers.
  - `src/App.tsx`: new `Login` screen (Sign in with Microsoft, Personal Outlook `/consumers`, offline Demo Workspace with email field); session restored on reload; workspace stored per email (`followup-ai-demo-store-v1:<email>` plus server copy); top-bar profile, dashboard greeting and Ask AI use the signed-in account; role switcher saves the role to the account; sign out calls `/api/auth/logout`.
  - `AskAI.tsx`, `liveMailboxMapper.ts`, `TaskListCard.tsx`, `mockData.ts`: task `owner` widened from a fixed name union to `string` so live accounts other than Priya work.
- **Verification:** `npm run lint` and `npm run build` pass. A scratch integration script passed for account creation, role matching, `#EXT#` normalisation, per-email workspace isolation, logout/re-login persistence and demo login. A live Outlook sign-in was completed by Lucio (an `outlook` account row with tokens exists in `accounts.db`); I did not drive that popup myself.
- **Assumptions I made without confirmation:** Lucio did not answer the Phase 4 questions (starter data for brand-new emails; whether the top-bar role switcher should persist). I implemented: new emails get the starter engagements/tasks remapped to their name, and the role switcher persists to the account. Revisit if that is not wanted.

### H. Azure App Registration Notes
- `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET`, `MICROSOFT_TENANT_ID=common` go in `.env.local` unquoted (`.env*` is gitignored).
- Redirect URI `http://localhost:3000/auth/callback` must be added under **Authentication → Web** in the Azure app, alongside the existing AI Studio and `https://iip-team-34.onrender.com/auth/callback` entries. Missing it gave `invalid_request: redirect_uri is not valid`.

### I. Git History Incident (needs follow-up)
- PR #3 (`login-feature`) was merged into `main`, then reverted by PR #4. After `git branch -u origin/main` was run while on `login-feature`, a sync pulled the revert into `login-feature` and commit `893b2a7` ("add SQLite database instance files") was pushed to `origin/main`.
- **`instance/accounts.db*` on `origin/main` contains a live Outlook access/refresh token** (for `marcus.t.cla@outlook.com`). It remains in Git history even after being untracked.
- Fixed on `login-feature` (commit `b6d4205`): reverted the revert (login feature restored), `git rm --cached` the three `instance/accounts.db*` files, `.gitignore` entry `instance/*.db` / `instance/*.db-*` restored, tracking reset to `origin/login-feature`, local `main` reset to `origin/main`. Not yet pushed or merged at the time of writing.

---

## 3. Recommended Next Steps

1. `git push origin login-feature`, then open a PR `login-feature → main`. Merging removes the `.db` files from the tip of `main`.
2. **Revoke the exposed token:** disconnect Outlook / remove app access for `marcus.t.cla@outlook.com` at `https://account.live.com/consent/Manage`, and consider rotating `MICROSOFT_CLIENT_SECRET`. Optionally purge the DB files from Git history (e.g. `git filter-repo`) since removing them from the tip does not erase them.
3. Fix the open QA issues listed in Section 4 of `app/AGENTS.md` (especially the `<= 1440px` top-bar profile clipping and Ask AI RBAC role sync).
4. Production hardening not done yet: refresh/access tokens are stored unencrypted in SQLite, there is no CSRF protection on the JSON endpoints, and `/api/auth/demo-login` is always enabled. Gate or remove demo login and encrypt tokens before any real deployment.
5. Unconfirmed decisions in section G (starter data for new emails, role switcher persistence) need a team call.
