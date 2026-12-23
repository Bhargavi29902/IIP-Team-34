# AGENTS.md — Shafiya's Scope (`shafiya0109`)

**Owner:** Shafiya (`shafiya0109`)  
**Stack:** Node.js + Express REST (`server.ts`) + React 19 / TypeScript (`src/`)  
**Scope:** Strictly **Priority Ranking (`F2.1`, `F2.2`, `D4`)**, **Notifications & 2-Day Cadence Reminders (`F4.3`, `F4.4`, `N10`)**, and **Review Queue & Human Intervention (`N6`, `D1`, `D3`, `F5.3`)**.  
*(Account/auth/OAuth code in `server/accountStore.ts` belongs to another teammate and is out of scope here.)*

---

## 1. Documentation Pack (`shafiya/`)

| File | Purpose |
| :--- | :--- |
| `shafiya/USE_CASES.md` | Use cases strictly covering Priority Ranking, 2-Day Cadence Reminders, and Review Queue & Human Intervention. |
| `shafiya/DATABASE_SCHEMA.md` | Logical entity map for `server/workflowStore.ts` (to be filled with exact SQL columns from the feature branch). |
| `shafiya/API_DOCUMENTATION.md` | Reference for all 13 REST endpoints owned by Shafiya's modules. |
| `shafiya/SESSION.md` | Summary of Shafiya's authored files, `main` snapshot check, and next steps. |
| `shafiya/AGENTS.md` | Working rules for future agents editing this scope. |

---

## 2. Canonical File Map (Feature Branch — Not Yet in This `main` Import)

- **Priority Ranking (`F2.1`, `F2.2`, `D4`):**
  - `src/shared/followUpEngine.ts` (`scoreTaskPriority`, `rankTasksForToday`)
  - `src/features/priority-ranking/TodayPriorityView.tsx`
  - API: `GET /api/priority/today`, `POST /api/priority/score`
- **Notifications & 2-Day Cadence Reminders (`F4.3`, `F4.4`, `N10`):**
  - `src/shared/followUpEngine.ts` (`evaluateUpdatePrompts`) + `server/workflowStore.ts`
  - `src/features/notifications/UpdatePromptPopup.tsx` + Settings → Reminder preferences
  - API: `GET/PUT /api/settings/cadence`, `GET /api/reminders`, `POST /api/reminders/check`, `POST /api/reminders/:id/respond`
- **Review Queue & Human Intervention (`N6`, `D1`, `D3`, `F5.3`):**
  - `src/features/review-queue/LiveReviewQueue.tsx`
  - `src/features/review-queue/SourceEmailModal.tsx`
  - `src/features/shared/workflowApiClient.ts`
  - API: `POST /api/extraction/run`, `GET /api/review`, `POST /api/review/:id/decision`, `GET /api/feedback`, `GET /api/emails`, `POST /api/workflow/reset`
- **Docs:** `README.md`, `docs/feature-plan.md`

---

## 3. Rules to Preserve

1. **Node.js + REST Only:** Keep all work and docs strictly in Node.js (`server.ts`, `server/workflowStore.ts`) and React (`src/`).
2. **Workspace-Only Reminders:** `UpdatePromptPopup.tsx` and `/api/reminders/*` must never send automated emails.
3. **Human Intervention Guardrails:**
   - Support **Confirm**, **Edit/Override** (recording a diff), and **Dismiss** (reason **≥ 5 characters**).
   - Enforce **`403 Forbidden`** for **`Staff`** and **`Admin`** on restricted review decisions.
   - Preserve source-quote highlighting in `SourceEmailModal.tsx`.
4. **Stay Honest to Source:** Never invent table columns or request/response JSON payloads for files missing from the current workspace—update `DATABASE_SCHEMA.md` and `API_DOCUMENTATION.md` directly from the merged feature branch.
5. **Do Not Move Live Source Files:** Keep documentation in `shafiya/` and leave executable code in its canonical paths.
