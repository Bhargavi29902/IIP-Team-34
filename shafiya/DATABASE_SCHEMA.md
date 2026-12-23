# FollowUp AI — Database Schema (Shafiya's Scope)

**Prepared for:** Technical Review — Shafiya (`shafiya0109`)  
**Backend Store:** `server/workflowStore.ts` (Node.js + REST workflow persistence)  
**Scope:** Strictly Shafiya's three feature areas (**Priority Ranking**, **Notifications & 2-Day Cadence Reminders**, and **Review Queue & Human Intervention**). Account/auth storage (`server/accountStore.ts`) is out of scope for this document.

> **Verification Note:** `server/workflowStore.ts` is **not present in this imported `main` snapshot** (it lives on Shafiya's feature branch). Rather than inventing table or column names, below is the exact **logical entity map** tied to each verified module and endpoint—fill in the physical SQL/table column types directly from `server/workflowStore.ts` on your branch before final submission.

---

## Logical Entity Relationship Map

```mermaid
erDiagram
    SOURCE_EMAILS ||--o{ REVIEW_ITEMS : "produces via extraction"
    REVIEW_ITEMS ||--o{ FEEDBACK_LOG : "records decision / diff"
    CADENCE_SETTINGS ||--o{ REMINDER_PROMPTS : "governs 2-day rule"
```

---

## Domain Entities (`server/workflowStore.ts`)

### 1. Source Emails (`N6`, `D1`)
- **Used by:** `GET /api/emails`, `POST /api/extraction/run`, `src/features/review-queue/SourceEmailModal.tsx`
- **Logical Data:** Source email content and metadata referenced by deep links so `SourceEmailModal.tsx` can highlight the exact extracted quote.

### 2. Review Queue Items (`N6`, `D1`, `D3`)
- **Used by:** `GET /api/review`, `POST /api/extraction/run`, `POST /api/review/:id/decision`, `src/features/review-queue/LiveReviewQueue.tsx`
- **Logical Data:** Candidate extracted tasks linked to a source email quote, status/decision state (**Confirm**, **Edit / Override**, **Dismiss**), and enforced reviewer role checks (**`403`** for `Staff` / `Admin`).

### 3. Feedback Log (`F5.3`)
- **Used by:** `GET /api/feedback`, `POST /api/review/:id/decision`
- **Logical Data:** Audit/feedback records capturing reviewer **override diffs** (original vs edited values) and **dismissal reasons (≥ 5 characters)**.

### 4. Cadence Settings (`F4.3`, `N10`)
- **Used by:** `GET /api/settings/cadence`, `PUT /api/settings/cadence`, **Settings → Reminder preferences**
- **Logical Data:** Reminder cadence configuration (default **2-day** interval) used by `evaluateUpdatePrompts`.

### 5. Update-Prompt Reminders (`F4.3`, `F4.4`, `N10`)
- **Used by:** `GET /api/reminders`, `POST /api/reminders/check`, `POST /api/reminders/:id/respond`, `src/features/notifications/UpdatePromptPopup.tsx`
- **Logical Data:** Workspace-only reminder prompts (**no email sent**) created/evaluated by `evaluateUpdatePrompts` (`src/shared/followUpEngine.ts`) and updated when the user responds.

### 6. Priority Scores (`F2.1`, `F2.2`, `D4`)
- **Used by:** `GET /api/priority/today`, `POST /api/priority/score`, `src/shared/followUpEngine.ts` (`scoreTaskPriority`, `rankTasksForToday`), `src/features/priority-ranking/TodayPriorityView.tsx`
- **Logical Data:** Computed priority score and ordering for Dashboard **`#1 Top Priority Today`** and **`My tasks → Today`**.

### 7. Workflow Reset (QA / Demo)
- **Used by:** `POST /api/workflow/reset`
- **Purpose:** Restores `server/workflowStore.ts` back to its clean baseline state for testing and reviews.

---

## To Complete From Your Feature Branch
Open `server/workflowStore.ts` locally and replace each **Logical Data** section above with the exact `CREATE TABLE` columns / TypeScript interfaces (types, PKs, FKs, defaults, and constraints).
