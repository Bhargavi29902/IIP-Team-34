export type DueNotificationKind = "due-2d" | "due-1d" | "status" | "system";

export interface DueTaskLike {
  id: number;
  title: string;
  owner: string;
  due: string;
  status: string;
}

export interface DueNotificationLike {
  id: number;
  person: string;
  title: string;
  taskId?: number;
  unread: boolean;
  createdAt: string;
  kind?: DueNotificationKind;
  dueDaysLeft?: number;
  dedupeKey?: string;
  dueDateKey?: string;
}

export interface DueCountdownMeta {
  daysLeft: number | null;
  dueDateKey: string | null;
  tone: "normal" | "warning" | "urgent" | "overdue" | "done" | "none";
  shortLabel: string;
  label: string;
  detail: string;
  showHourglass: boolean;
  step: 0 | 1 | 2 | 3; // 0 = >2d/none, 1 = 2d left, 2 = 1d left, 3 = today/overdue
}

const SG_TIME_ZONE = "Asia/Singapore";
const MS_PER_DAY = 86_400_000;

/**
 * Formats a Date into YYYY-MM-DD in Asia/Singapore time.
 */
export function getSingaporeDateKey(date: Date): string {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone: SG_TIME_ZONE,
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(date);
}

/**
 * Converts a YYYY-MM-DD key into UTC epoch ms at midnight for exact integer day diffs.
 */
function dateKeyToUtcMidnight(dateKey: string): number {
  const [y, m, d] = dateKey.split("-").map(Number);
  return Date.UTC(y, m - 1, d);
}

/**
 * Parses ISO dates (YYYY-MM-DD / full ISO), friendly dates ("24 Dec 2026"),
 * or relative labels ("Today", "Tomorrow") into a valid Date object.
 */
export function parseTaskDueDate(due: string, now: Date = new Date()): Date | null {
  const trimmed = (due || "").trim();
  if (!trimmed) return null;

  const lower = trimmed.toLowerCase();
  const todayKey = getSingaporeDateKey(now);
  if (lower === "today" || lower.includes("eod") || lower.includes("end of day")) {
    return new Date(`${todayKey}T09:00:00+08:00`);
  }
  if (lower === "tomorrow") {
    const tomorrow = new Date(dateKeyToUtcMidnight(todayKey) + MS_PER_DAY);
    return new Date(`${tomorrow.toISOString().slice(0, 10)}T09:00:00+08:00`);
  }

  // Exact YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
    return new Date(`${trimmed}T09:00:00+08:00`);
  }

  const cleaned = trimmed
    .replace(/\bSGT\b/gi, "+08:00")
    .replace(/^[A-Za-z]+,\s*/, "");
  const hasExplicitYear = /\b\d{4}\b/.test(cleaned);
  const currentYear = todayKey.slice(0, 4);
  const withYear = hasExplicitYear ? cleaned : `${cleaned} ${currentYear}`;
  const parsed = new Date(withYear);
  if (!Number.isNaN(parsed.getTime()) && parsed.getUTCFullYear() >= 2020) {
    return parsed;
  }

  const fallback = new Date(trimmed);
  if (!Number.isNaN(fallback.getTime()) && fallback.getUTCFullYear() >= 2020) {
    return fallback;
  }
  return null;
}

/**
 * Returns whole calendar days remaining until the task's due date in Asia/Singapore.
 * 2 = due in 2 days, 1 = due tomorrow, 0 = due today, negative = overdue.
 */
export function getDaysUntilDue(due: string, now: Date = new Date()): number | null {
  const parsed = parseTaskDueDate(due, now);
  if (!parsed) return null;
  const dueKey = getSingaporeDateKey(parsed);
  const todayKey = getSingaporeDateKey(now);
  return Math.round(
    (dateKeyToUtcMidnight(dueKey) - dateKeyToUtcMidnight(todayKey)) / MS_PER_DAY,
  );
}

/**
 * Returns display metadata for the hourglass countdown banner & notification pills.
 */
export function getDueCountdownMeta(
  task: Pick<DueTaskLike, "due" | "status">,
  now: Date = new Date(),
): DueCountdownMeta {
  const parsed = parseTaskDueDate(task.due, now);
  const dueDateKey = parsed ? getSingaporeDateKey(parsed) : null;
  const daysLeft = getDaysUntilDue(task.due, now);

  if (task.status === "Completed") {
    return {
      daysLeft,
      dueDateKey,
      tone: "done",
      shortLabel: "Done",
      label: "Completed — reminders stopped",
      detail: "No further 2-day or 1-day due-date notifications will be sent.",
      showHourglass: false,
      step: 0,
    };
  }

  if (daysLeft === null) {
    return {
      daysLeft: null,
      dueDateKey: null,
      tone: "none",
      shortLabel: "No date",
      label: "No confirmed due date",
      detail: "Add a due date to enable 2-day and 1-day hourglass reminders.",
      showHourglass: false,
      step: 0,
    };
  }

  if (daysLeft < 0) {
    const overdueDays = Math.abs(daysLeft);
    return {
      daysLeft,
      dueDateKey,
      tone: "overdue",
      shortLabel: `${overdueDays}d overdue`,
      label: `Overdue by ${overdueDays} day${overdueDays === 1 ? "" : "s"}`,
      detail: `Current status: ${task.status}`,
      showHourglass: true,
      step: 3,
    };
  }

  if (daysLeft === 0) {
    return {
      daysLeft,
      dueDateKey,
      tone: "urgent",
      shortLabel: "Due today",
      label: "Due today",
      detail: `Current status: ${task.status}`,
      showHourglass: true,
      step: 3,
    };
  }

  if (daysLeft === 1) {
    return {
      daysLeft,
      dueDateKey,
      tone: "urgent",
      shortLabel: "1d left",
      label: "1 day left until due date",
      detail:
        task.status === "To do" || task.status === "In progress"
          ? `Follow-up reminder sent — still ${task.status}`
          : `Current status: ${task.status}`,
      showHourglass: true,
      step: 2,
    };
  }

  if (daysLeft === 2) {
    return {
      daysLeft,
      dueDateKey,
      tone: "warning",
      shortLabel: "2d left",
      label: "2 days left until due date",
      detail: "First reminder active · 1-day follow-up fires if still To do or In progress.",
      showHourglass: true,
      step: 1,
    };
  }

  return {
    daysLeft,
    dueDateKey,
    tone: "normal",
    shortLabel: `${daysLeft}d left`,
    label: `${daysLeft} days left until due date`,
    detail: "Hourglass reminder will trigger automatically 2 days before due.",
    showHourglass: true,
    step: 0,
  };
}

/**
 * Enforces the 2-day and 1-day due-date notification rules:
 * - Completed tasks: NEVER notify, and remove any existing due-date reminders.
 * - 2 days before due date: send a due-2d notification if task is not Completed.
 * - 1 day before due date: send a due-1d notification ONLY if still "To do" or "In progress".
 * Returns the original array reference when no changes are needed to avoid render loops.
 */
export function syncDueDateNotifications<T extends DueNotificationLike>(
  tasks: DueTaskLike[],
  existing: T[],
  now: Date = new Date(),
): { next: T[]; changed: boolean } {
  let changed = false;
  const taskById = new Map(tasks.map((t) => [t.id, t]));
  const existingKeys = new Set<string>();

  // 1. Remove invalid/orphaned notifications (missing or deleted task) and stale 2d/1d reminders
  const kept = existing.filter((item) => {
    if (!item.taskId) {
      changed = true;
      return false;
    }
    const task = taskById.get(item.taskId);
    if (!task) {
      changed = true;
      return false;
    }
    if (item.kind !== "due-2d" && item.kind !== "due-1d") return true;
    if (task.status === "Completed") {
      changed = true;
      return false;
    }
    const meta = getDueCountdownMeta(task, now);
    if (item.dueDateKey && meta.dueDateKey && item.dueDateKey !== meta.dueDateKey) {
      changed = true;
      return false;
    }
    if (
      item.kind === "due-1d" &&
      task.status !== "To do" &&
      task.status !== "In progress"
    ) {
      changed = true;
      return false;
    }
    if (item.dedupeKey) existingKeys.add(item.dedupeKey);
    return true;
  });

  // 2. Add missing 2-day and 1-day reminders
  const additions: T[] = [];
  let seq = 1;
  const nowIso = now.toISOString();

  for (const task of tasks) {
    if (task.status === "Completed") continue;
    const meta = getDueCountdownMeta(task, now);
    if (!meta.dueDateKey || meta.daysLeft === null) continue;

    if (meta.daysLeft === 2) {
      const dedupeKey = `due-2d:${task.id}:${meta.dueDateKey}`;
      if (!existingKeys.has(dedupeKey)) {
        existingKeys.add(dedupeKey);
        additions.push({
          id: Date.now() + seq++,
          person: task.owner,
          title: `Due in 2 days: ${task.title}`,
          taskId: task.id,
          unread: true,
          createdAt: nowIso,
          kind: "due-2d",
          dueDaysLeft: 2,
          dedupeKey,
          dueDateKey: meta.dueDateKey,
        } as T);
        changed = true;
      }
    } else if (
      meta.daysLeft === 1 &&
      (task.status === "To do" || task.status === "In progress")
    ) {
      const dedupeKey = `due-1d:${task.id}:${meta.dueDateKey}`;
      if (!existingKeys.has(dedupeKey)) {
        existingKeys.add(dedupeKey);
        additions.push({
          id: Date.now() + seq++,
          person: task.owner,
          title: `1 day left (still ${task.status}): ${task.title}`,
          taskId: task.id,
          unread: true,
          createdAt: nowIso,
          kind: "due-1d",
          dueDaysLeft: 1,
          dedupeKey,
          dueDateKey: meta.dueDateKey,
        } as T);
        changed = true;
      }
    }
  }

  if (!changed) return { next: existing, changed: false };
  return { next: [...additions, ...kept], changed: true };
}

/**
 * Formats a YYYY-MM-DD key N days from today in Asia/Singapore for sample testing.
 */
export function sgDateKeyOffset(daysFromToday: number, now: Date = new Date()): string {
  const todayKey = getSingaporeDateKey(now);
  const shifted = new Date(dateKeyToUtcMidnight(todayKey) + daysFromToday * MS_PER_DAY);
  return shifted.toISOString().slice(0, 10);
}
