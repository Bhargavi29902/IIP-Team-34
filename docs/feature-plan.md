# Feature Plan — Priority Ranking, Notifications, Review Queue & Human Intervention

**Branch:** `feat/priority-notifications-review`  
**Stack:** Node.js (Express + `tsx` in `server.ts`, `node:sqlite`) & React 19 + TypeScript (`src/`)

---

## Feature Map & File Locations

### 1. Priority Ranking (`F2.1`, `F2.2`, `D4`)
- **Engine:** `src/shared/followUpEngine.ts` (`scoreTaskPriority`, `rankTasksForToday`)
  - Deadline worked backwards (subtracts `Low` 0.5d / `Medium` 1.5d / `High` 3d effort buffer)
  - Effort weight, urgency/clarification/churn weight, and first-come-first-served (`createdAt`) tie-breaker
  - Plain-English explanation text & factor breakdown
- **Backend API:** `server.ts` (`GET /api/priority/today`, `POST /api/priority/score`) + `server/workflowStore.ts`
- **Frontend UI:** `src/features/priority-ranking/TodayPriorityView.tsx`
  - **Dashboard:** `#1 Top Priority Today` highlight card
  - **My tasks → Today:** Full objectively ranked list with breakdown chips & source links

### 2. Notifications & 2-Day Cadence Reminders (`F4.3`, `F4.4`, `N10`)
- **Engine:** `src/shared/followUpEngine.ts` (`evaluateUpdatePrompts`)
- **Backend Scheduler & API:** `server.ts` (`GET/PUT /api/settings/cadence`, `GET /api/reminders`, `POST /api/reminders/check`, `POST /api/reminders/:id/respond`) + `server/workflowStore.ts`
  - Configurable cadence (`1 | 2 | 3` days, default **2 days**)
  - Strictly in-dashboard (`emailEnabled: false` — no emails sent)
- **Frontend UI:** `src/features/notifications/UpdatePromptPopup.tsx` + **Settings → Reminder preferences**
  - Floating pop-up inside the workspace (hidden on login screen) with **Mark updated**, **Open task**, **Snooze**, and **Dismiss**

### 3. Review Queue & Human Intervention (`N6`, `D1`, `D3`, `F5.3`)
- **Extraction & Authority Rules:** `src/shared/followUpEngine.ts` (`extractSuggestionFromEmail`, `canRoleReview`, `canAuthorityViewSuggestion`)
- **Backend API:** `server.ts` (`POST /api/extraction/run`, `GET /api/review`, `POST /api/review/:id/decision`, `GET /api/feedback`, `GET /api/emails`) + `server/workflowStore.ts`
  - **Authority scoping:** Only `Manager` and `Director / Associate Director` roles can view/decide (`Staff` and `Admin / IT` receive `403`).
  - **Human Intervention:** Every AI-extracted task supports **Confirm**, **Edit / Override** (logs AI vs human diff), and **Dismiss / Reject** (min 5-char reason), persisted to `feedbackLog`.
- **Frontend UI:**
  - `src/features/review-queue/LiveReviewQueue.tsx` (Review Queue + Human Intervention controls + Feedback Log tab)
  - `src/features/review-queue/SourceEmailModal.tsx` (Source-message deep link with highlighted quote)
- **Shared API Client:** `src/features/shared/workflowApiClient.ts`
