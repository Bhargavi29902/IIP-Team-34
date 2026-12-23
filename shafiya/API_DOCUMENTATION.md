# FollowUp AI — REST API Documentation (Shafiya's Scope)

**Prepared for:** Technical Review — Shafiya (`shafiya0109`)  
**Server:** Node.js + Express (`server.ts`) + `server/workflowStore.ts`  
**Client Wrapper:** `src/features/shared/workflowApiClient.ts`  
**Scope:** Strictly the **13 REST endpoints** for **Priority Ranking**, **Notifications & 2-Day Cadence Reminders**, and **Review Queue & Human Intervention**. (Account/auth/OAuth endpoints are intentionally excluded as they belong to a different teammate's scope.)

> **Branch Note:** None of these 13 endpoints are in the current imported `main` snapshot—they live on Shafiya's feature branch. Confirm exact request/response JSON shapes from `server.ts` and `src/features/shared/workflowApiClient.ts` on your branch before final submission.

---

## Endpoint Summary

| Area | Feature IDs | Method | Path | Purpose |
| :--- | :--- | :--- | :--- | :--- |
| **Priority Ranking** | `F2.1`, `F2.2`, `D4` | `GET` | `/api/priority/today` | Fetch ranked tasks for Dashboard `#1 Top Priority Today` and `My tasks → Today` |
| **Priority Ranking** | `F2.1`, `F2.2`, `D4` | `POST` | `/api/priority/score` | Score task(s) via `scoreTaskPriority` |
| **Cadence & Reminders** | `F4.3`, `N10` | `GET` | `/api/settings/cadence` | Retrieve reminder cadence settings |
| **Cadence & Reminders** | `F4.3`, `N10` | `PUT` | `/api/settings/cadence` | Update reminder cadence settings (default 2-day cadence) |
| **Cadence & Reminders** | `F4.3`, `F4.4`, `N10` | `GET` | `/api/reminders` | Retrieve active workspace-only reminder prompts (**no email sent**) |
| **Cadence & Reminders** | `F4.3`, `F4.4`, `N10` | `POST` | `/api/reminders/check` | Run `evaluateUpdatePrompts` to check for due update prompts |
| **Cadence & Reminders** | `F4.3`, `F4.4`, `N10` | `POST` | `/api/reminders/:id/respond` | Record user response to an update prompt pop-up |
| **Review Queue** | `N6`, `D1` | `POST` | `/api/extraction/run` | Run extraction to populate the review queue |
| **Review Queue** | `N6`, `D1` | `GET` | `/api/review` | List items currently awaiting human review |
| **Review Queue** | `N6`, `D3`, `F5.3` | `POST` | `/api/review/:id/decision` | Submit **Confirm**, **Edit/Override** diff, or **Dismiss** (reason ≥ 5 chars); returns **`403`** for `Staff` / `Admin` |
| **Review Queue** | `F5.3` | `GET` | `/api/feedback` | Fetch Feedback Log of overrides and dismissal reasons |
| **Review Queue** | `D1` | `GET` | `/api/emails` | Fetch source emails for quote highlighting in `SourceEmailModal.tsx` |
| **Workflow Utility** | Demo / QA | `POST` | `/api/workflow/reset` | Reset workflow store data |

---

## 1. Priority Ranking (`F2.1`, `F2.2`, `D4`)
- **Engine:** `src/shared/followUpEngine.ts` (`scoreTaskPriority`, `rankTasksForToday`)
- **UI:** `src/features/priority-ranking/TodayPriorityView.tsx`

### `GET /api/priority/today`
Returns today's ranked tasks for the Dashboard **`#1 Top Priority Today`** card and **`My tasks → Today`**.

### `POST /api/priority/score`
Evaluates priority score(s) using `scoreTaskPriority`.

---

## 2. Notifications & 2-Day Cadence Reminders (`F4.3`, `F4.4`, `N10`)
- **Logic:** `src/shared/followUpEngine.ts` (`evaluateUpdatePrompts`) + `server/workflowStore.ts`
- **UI:** `src/features/notifications/UpdatePromptPopup.tsx` (floating workspace-only pop-up; **no email sent**) + **Settings → Reminder preferences**

### `GET /api/settings/cadence` & `PUT /api/settings/cadence`
Reads and updates reminder cadence configuration (2-day default).

### `GET /api/reminders`
Lists active workspace-only update prompts to render in `UpdatePromptPopup.tsx`.

### `POST /api/reminders/check`
Runs `evaluateUpdatePrompts` against tasks in `server/workflowStore.ts` and surfaces any newly due reminders.

### `POST /api/reminders/:id/respond`
Submits the user's response for reminder `:id`.

---

## 3. Review Queue & Human Intervention (`N6`, `D1`, `D3`, `F5.3`)
- **UI:** `src/features/review-queue/LiveReviewQueue.tsx`, `src/features/review-queue/SourceEmailModal.tsx`
- **Client:** `src/features/shared/workflowApiClient.ts`

### `POST /api/extraction/run`
Triggers extraction from source emails to generate candidate items for human review.

### `GET /api/emails`
Returns source emails so `SourceEmailModal.tsx` can open the original message and highlight the extracted quote.

### `GET /api/review`
Returns pending items in the Review Queue.

### `POST /api/review/:id/decision`
Applies a human decision to review item `:id`:
- **Confirm** as-is
- **Edit / Override** (logs field diff)
- **Dismiss** (requires reason **≥ 5 characters**)
- **Authority Check:** Returns **`403 Forbidden`** when called by **`Staff`** or **`Admin`**.

### `GET /api/feedback`
Returns the **Feedback Log** recording reviewer override diffs and dismissal reasons.

### `POST /api/workflow/reset`
Resets workflow store state for demo/testing runs.
