# FollowUp AI — Use Cases (Shafiya's Scope)

**Prepared for:** Technical Review — Shafiya (`shafiya0109`)  
**Stack:** Node.js + Express REST (`server.ts`) + React 19 / TypeScript (`src/`)  
**Scope:** Strictly Shafiya's three feature areas (**Priority Ranking**, **Notifications & 2-Day Cadence Reminders**, and **Review Queue & Human Intervention**).

---

## Actors

| Actor | Role / Description |
| :--- | :--- |
| **Director / Associate Director** | Senior reviewer; authorised to confirm, edit/override, or dismiss items in the Review Queue. |
| **Manager** | Primary reviewer; manages reminder cadence, reviews/overrides AI suggestions, views Feedback Log, and monitors `#1 Top Priority Today`. |
| **Staff** | Executes assigned tasks and responds to workspace update-prompt reminders. Receives **`403 Forbidden`** on restricted Review Queue decisions. |
| **Admin / IT** | System/governance role. Receives **`403 Forbidden`** on restricted Review Queue decisions. |

---

## UC-01: Priority Ranking — `#1 Top Priority Today` (`F2.1`, `F2.2`, `D4`)

- **Actors:** Manager, Staff, Director / Associate Director
- **Implementation Locations (feature branch — not yet in this `main` import):**
  - Scoring engine: `src/shared/followUpEngine.ts` (`scoreTaskPriority`, `rankTasksForToday`)
  - UI: `src/features/priority-ranking/TodayPriorityView.tsx` (Dashboard `#1 Top Priority Today` + `My tasks → Today`)
  - API: `GET /api/priority/today`, `POST /api/priority/score`
- **Preconditions:** One or more tracked tasks exist.
- **Main Flow:**
  1. Dashboard (`#1 Top Priority Today`) or `My tasks → Today` requests `GET /api/priority/today`.
  2. When tasks change or re-scoring is triggered, `POST /api/priority/score` runs `scoreTaskPriority` and `rankTasksForToday`.
  3. Tasks are ordered by computed urgency so the team immediately sees the single highest-priority item for today.
- **Postconditions:** Today's ranked queue is displayed consistently on both Dashboard and `My tasks → Today`.

---

## UC-02: Notifications & 2-Day Cadence Reminders (`F4.3`, `F4.4`, `N10`)

- **Actors:** Manager, Staff
- **Implementation Locations (feature branch — not yet in this `main` import):**
  - Rule / scheduler logic: `src/shared/followUpEngine.ts` (`evaluateUpdatePrompts`) + `server/workflowStore.ts`
  - UI: `src/features/notifications/UpdatePromptPopup.tsx` (floating workspace-only pop-up; **no email sent**) + **Settings → Reminder preferences**
  - API: `GET /api/settings/cadence`, `PUT /api/settings/cadence`, `GET /api/reminders`, `POST /api/reminders/check`, `POST /api/reminders/:id/respond`
- **Preconditions:** Cadence settings exist (default **2-day** cadence).
- **Main Flow:**
  1. User opens **Settings → Reminder preferences** to inspect or update the reminder cadence (`GET / PUT /api/settings/cadence`).
  2. Calling `POST /api/reminders/check` runs `evaluateUpdatePrompts` against tasks in `server/workflowStore.ts` to find items due for a status update prompt.
  3. Active reminders load via `GET /api/reminders` and appear inside the floating **`UpdatePromptPopup`** inside the workspace (**no email is sent**).
  4. User responds to the prompt, submitting `POST /api/reminders/:id/respond` to record their update/dismissal.
- **Alternate Flow:** If no tasks meet the cadence threshold, no pop-up is shown.
- **Postconditions:** Reminders stay strictly workspace-only (zero automated email spam) and follow the configured cadence.

---

## UC-03: Run Extraction & Review Queue (`N6`, `D1`)

- **Actors:** Manager, Director / Associate Director
- **Implementation Locations (feature branch — not yet in this `main` import):**
  - UI: `src/features/review-queue/LiveReviewQueue.tsx`
  - Shared client: `src/features/shared/workflowApiClient.ts`
  - API: `POST /api/extraction/run`, `GET /api/emails`, `GET /api/review`
- **Main Flow:**
  1. Reviewer triggers `POST /api/extraction/run` to extract candidate tasks from source emails (`GET /api/emails`).
  2. Extracted suggestions appear in **`LiveReviewQueue`** (`GET /api/review`) awaiting human review.
- **Postconditions:** Candidates remain unconfirmed until an authorised reviewer intervenes.

---

## UC-04: Source-Message Deep Link (`D1`)

- **Actors:** Manager, Director / Associate Director
- **Implementation Locations (feature branch — not yet in this `main` import):**
  - UI: `src/features/review-queue/SourceEmailModal.tsx`
  - API: `GET /api/emails`
- **Main Flow:**
  1. From a review item in **`LiveReviewQueue`**, the reviewer opens the source-message link.
  2. **`SourceEmailModal`** displays the original email with the **exact extracted quote highlighted** so the reviewer can verify the AI suggestion against source evidence.
- **Postconditions:** Reviewer can make an informed Confirm, Edit/Override, or Dismiss decision.

---

## UC-05: Human Intervention, Feedback Log & Authority Check (`N6`, `D3`, `F5.3`)

- **Actors:** Manager / Director (authorised); Staff / Admin (`403 Forbidden`)
- **Implementation Locations (feature branch — not yet in this `main` import):**
  - UI: `src/features/review-queue/LiveReviewQueue.tsx`
  - API: `POST /api/review/:id/decision`, `GET /api/feedback`, `POST /api/workflow/reset`
- **Main Flow:**
  1. Reviewer opens a pending item in **`LiveReviewQueue`** and chooses one action:
     - **Confirm** the suggested task as-is.
     - **Edit / Override** extracted fields (system records the before/after **diff**).
     - **Dismiss** the suggestion with a mandatory reason (**≥ 5 characters**).
  2. Client submits the decision to `POST /api/review/:id/decision`.
  3. Server records the decision, override diff, and/or dismissal reason in the **Feedback Log** (`GET /api/feedback`).
  4. For testing/demos, workflow data can be reset via `POST /api/workflow/reset`.
- **Exception Flows:**
  - **Authority Check:** Requests from **`Staff`** or **`Admin / IT`** return **`403 Forbidden`**.
  - **Validation:** Dismissing with a reason shorter than **5 characters** is rejected.
- **Postconditions:** Every AI suggestion passes through an authorised human decision, and every override/dismissal leaves an auditable feedback entry.
