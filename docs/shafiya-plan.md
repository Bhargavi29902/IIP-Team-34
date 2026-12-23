# Shafiya Feature Plan — Priority Ranking, 2-Day Reminders, & Human-in-the-Loop Review

**Branch:** `feat/shafiya`  
**Owner:** Shafiya  
**Stack:** Node.js (Express + `tsx` in `server.ts`) & React 19 + TypeScript (`src/`)

---

## Scope (Features 4, 5, and 6)

### 4. Objective Priority Ranking with Daily Top Priority (`F2.1`, `F2.2`, `D4`)
- **Backend / Shared Scoring Engine (`src/shared/followUpEngine.ts` + `/api/priority/today`):**
  - Computes an objective score for every open task using four transparent components:
    1. **Deadline worked backwards** (`due`, `effort`): subtracts estimated effort buffer (`Low` = 0.5d, `Medium` = 1.5d, `High` = 3d) from the deadline to calculate a `workBackwardsStartAt` date and scores overdue / due-today / start-window urgency.
    2. **Effort** (`Low` | `Medium` | `High`): balances quick-win clearance vs high-effort lead-time pressure.
    3. **Urgency** (`priority`, `status`, `overdue`, `reassignmentCount`): weights high urgency, `Pending clarification`, and repeatedly reassigned items.
    4. **First come, first served (FCFS)** (`createdAt`): deterministic tie-breaker favoring older waiting tasks.
  - Produces structured `scoreBreakdown` and plain-English `explanation` text for why each task sits at its rank.
- **Frontend:**
  - Add a **"Today"** view tab in `Tasks` (`My tasks`) showing ranked tasks, `#1 Top Priority Today` callout with score breakdown & why-first explanation, and effort badges.
  - Add a live **"Top Priority Today"** card on `Dashboard` backed by the scoring engine and scoped by role/authority.

### 5. Update Prompts & In-Dashboard Reminders (`F4.3`, `F4.4`, `N10`)
- **Backend Scheduler & Notification Service (`server.ts` `/api/reminders`, `/api/settings/cadence`):**
  - Persists configurable cadence settings (`cadenceDays`: `1 | 2 | 3`, default **2 days**, `dueSoonEnabled`, `overdueEnabled`, `emailEnabled: false` enforced—**no email**).
  - Runs a lightweight scheduler tick + on-demand `/api/reminders/check` comparing `lastUpdatedAt` / `lastPromptedAt` against `cadenceDays` and deadlines.
  - Emits in-dashboard update prompts (`active`, `snoozed`, `updated`, `dismissed`) without sending any emails.
- **Frontend:**
  - Persist cadence preferences in `Settings` (backed by `/api/settings/cadence`).
  - Show **in-dashboard update prompt pop-ups** (separate from the 15-min meeting prep alert) with **Mark updated**, **Open task**, **Snooze**, and **Dismiss** actions, plus entries in `NotificationPanel`.

### 6. Human Confirms or Overrides AI Output with Source Deep Link (`N6`, `D1`, `D3`, `F5.3`)
- **Backend Extraction, Authority Filter & Feedback Log (`server.ts` `/api/extraction/run`, `/api/review`, `/api/review/:id/decision`, `/api/feedback`):**
  - Runs deterministic/sample email extraction from mock or live Outlook emails into pending AI review suggestions carrying `sourceEmailId`, `sourceQuote`, `matchedPhrases`, `effort`, `urgency`, `confidence`, and target `engagement`.
  - **Authority enforcement:** Only `Manager` and `Director / Associate Director` roles can view and decide review queue items, scoped to engagements they are authorised on (`restricted` engagements hidden from outsiders). `Staff` and `Admin / IT` remain blocked.
  - Stores every **confirm**, **edit (override)**, and **dismiss (reject)** decision in a persistent `feedbackLog` (recording original AI fields vs human overrides and rejection reasons) and promotes confirmed/edited items into live tasks.
- **Frontend:**
  - Wire `Review` to live `/api/review` + `"Extract from sample emails"` action, fix **Reject / Dismiss** to actually remove from queue and log feedback, show the **Feedback Log**, and make **Source message** links deep-link directly to the exact source email record with the matched quote highlighted.
