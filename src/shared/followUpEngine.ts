export type AuthorityRole =
  | "Director / Associate Director"
  | "Manager"
  | "Staff"
  | "Admin / IT";

export type EffortLevel = "Low" | "Medium" | "High";

export interface CadenceConfig {
  cadenceDays: 1 | 2 | 3;
  dueSoonEnabled: boolean;
  overdueEnabled: boolean;
  emailEnabled: false;
  updatedAt: string;
}

export interface PriorityTaskShape {
  id: number;
  title: string;
  engagement: string;
  owner: string;
  manager: string;
  due: string;
  status: string;
  priority: string;
  holder: string;
  type: string;
  overdue?: boolean;
  reassignmentCount?: number;
  effort?: EffortLevel;
  createdAt?: string;
  lastUpdatedAt?: string;
  sourceEmailId?: string;
  sourceQuote?: string;
}

export interface PriorityBreakdown {
  totalScore: number;
  deadlinePoints: number;
  effortPoints: number;
  urgencyPoints: number;
  fcfsPoints: number;
  workBackwardsStartAt: string | null;
  daysUntilDeadline: number | null;
  daysUntilStart: number | null;
  effort: EffortLevel;
  explanation: string;
  factors: string[];
}

export interface RankedTask<T extends PriorityTaskShape = PriorityTaskShape> {
  task: T;
  rank: number;
  breakdown: PriorityBreakdown;
}

export interface ReviewSuggestionRecord {
  id: string;
  sourceEmailId: string;
  sourceSender: string;
  sourceAddress: string;
  sourceSubject: string;
  sourceDate: string;
  sourceBody: string;
  sourceQuote: string;
  matchedPhrases: {
    task: string | null;
    owner: string | null;
    deadline: string | null;
  };
  label: "Task" | "FYI" | "Unclear";
  risk: "Safe" | "Suspicious" | "Likely phishing";
  confidence: number;
  title: string;
  owner: string;
  deadline: string;
  priority: string;
  effort: EffortLevel;
  engagement: string;
  targetManager: string;
  authorizedRoles: AuthorityRole[];
  restricted?: boolean;
  allowedPeople?: string[];
  status: "pending" | "confirmed" | "edited" | "dismissed";
  createdAt: string;
  decidedAt?: string;
  decidedBy?: string;
  decisionReason?: string;
  createdTaskId?: number;
}

export interface FeedbackLogEntry {
  id: string;
  suggestionId: string;
  decision: "confirm" | "edit" | "dismiss";
  actor: string;
  role: AuthorityRole;
  at: string;
  sourceEmailId: string;
  sourceSubject: string;
  sourceQuote: string;
  aiSuggested: {
    title: string;
    owner: string;
    deadline: string;
    priority: string;
    effort: EffortLevel;
    engagement: string;
  };
  humanFinal?: {
    title: string;
    owner: string;
    deadline: string;
    priority: string;
    effort: EffortLevel;
    engagement: string;
  };
  reason?: string;
  createdTaskId?: number;
}

export interface UpdateReminderPrompt {
  id: string;
  taskId: number;
  taskTitle: string;
  engagement: string;
  owner: string;
  manager: string;
  reason: string;
  triggerType: "cadence" | "due_soon" | "overdue";
  cadenceDays: number;
  daysSinceUpdate: number;
  channel: "in-dashboard";
  emailSent: false;
  status: "active" | "snoozed" | "updated" | "dismissed";
  createdAt: string;
  snoozedUntil?: string;
  respondedAt?: string;
  respondedBy?: string;
}

export const DEFAULT_DEMO_NOW_ISO = "2026-11-16T10:00:00+08:00";

const EFFORT_BUFFER_DAYS: Record<EffortLevel, number> = {
  Low: 0.5,
  Medium: 1.5,
  High: 3,
};

const KNOWN_TEAM_NAMES = [
  "Priya Nair",
  "David Ong",
  "Jamie Tan",
  "Mei Chen",
  "Arjun Rao",
  "Sofia Lee",
  "Ryan Koh",
];

const FIRST_NAME_TO_FULL: Record<string, string> = {
  priya: "Priya Nair",
  david: "David Ong",
  jamie: "Jamie Tan",
  mei: "Mei Chen",
  arjun: "Arjun Rao",
  sofia: "Sofia Lee",
  ryan: "Ryan Koh",
};

export function formatSgTimestamp(date: Date = new Date()): string {
  return (
    new Intl.DateTimeFormat("en-SG", {
      weekday: "short",
      day: "numeric",
      month: "short",
      year: "numeric",
      hour: "numeric",
      minute: "2-digit",
      hour12: true,
      timeZone: "Asia/Singapore",
    }).format(date) + " SGT"
  );
}

export function parseTaskDeadline(rawDue: string): Date | null {
  if (!rawDue) return null;
  const trimmed = rawDue.trim();
  if (
    !trimmed ||
    /no deadline|not stated|not available|unclear|tbd/i.test(trimmed)
  ) {
    return null;
  }

  // ISO format directly
  if (/^\d{4}-\d{2}-\d{2}/.test(trimmed)) {
    const parsed = new Date(trimmed);
    return Number.isNaN(parsed.getTime()) ? null : parsed;
  }

  // Normalize formats like "18 Nov, 5:00 PM" or "20 Nov 2026, 5:00 PM SGT" or "8 Jan 2027"
  const match = trimmed.match(
    /^(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*(?:\s+(\d{4}))?(?:,?\s*(\d{1,2})(?::(\d{2}))?\s*(AM|PM))?/i,
  );
  if (match) {
    const day = Number(match[1]);
    const monthNames = [
      "jan",
      "feb",
      "mar",
      "apr",
      "may",
      "jun",
      "jul",
      "aug",
      "sep",
      "oct",
      "nov",
      "dec",
    ];
    const month = monthNames.indexOf(match[2].slice(0, 3).toLowerCase());
    const year = Number(match[3] || (month === 0 ? 2027 : 2026));
    let hour = match[4] ? Number(match[4]) : 17;
    const minute = match[5] ? Number(match[5]) : 0;
    const meridiem = match[6]?.toUpperCase();
    if (meridiem === "PM" && hour < 12) hour += 12;
    if (meridiem === "AM" && hour === 12) hour = 0;
    // Construct in SGT (+08:00)
    return new Date(Date.UTC(year, month, day, hour - 8, minute, 0, 0));
  }

  const fallback = Date.parse(trimmed.replace(/\bSGT\b/gi, "+08:00"));
  return Number.isNaN(fallback) ? null : new Date(fallback);
}

export function inferEffortLevel(task: {
  effort?: EffortLevel;
  title?: string;
  type?: string;
}): EffortLevel {
  if (task.effort) return task.effort;
  const title = (task.title || "").toLowerCase();
  if (
    /\b(reconcil|audit report|audit adjustments|tax provision|controls review)\b/.test(
      title,
    )
  ) {
    return "High";
  }
  if (/\b(confirm|send|sign|call|follow up|respond|reply)\b/.test(title)) {
    return "Low";
  }
  return "Medium";
}

/**
 * Objective scoring engine:
 * 1. Deadline worked backwards against effort buffer
 * 2. Effort weight (quick-win unblock vs heavy-lift start pressure)
 * 3. Urgency (explicit priority, clarification/blocking state, churn)
 * 4. First come, first served (older createdAt wins ties)
 */
export function scoreTaskPriority(
  task: PriorityTaskShape,
  referenceNow: Date = new Date(DEFAULT_DEMO_NOW_ISO),
): PriorityBreakdown {
  const effort = inferEffortLevel(task);
  const bufferDays = EFFORT_BUFFER_DAYS[effort];
  const dueDate = parseTaskDeadline(task.due);
  const nowMs = referenceNow.getTime();
  const createdMs = task.createdAt
    ? new Date(task.createdAt).getTime()
    : nowMs - (10 - Math.min(9, task.id)) * 86_400_000;
  const ageDays = Math.max(0, (nowMs - createdMs) / 86_400_000);

  const factors: string[] = [];

  // 1. Deadline worked backwards (0 - 55 pts)
  let deadlinePoints = 18;
  let workBackwardsStartAt: string | null = null;
  let daysUntilDeadline: number | null = null;
  let daysUntilStart: number | null = null;

  if (dueDate) {
    const dueMs = dueDate.getTime();
    daysUntilDeadline = Number(((dueMs - nowMs) / 86_400_000).toFixed(1));
    const startMs = dueMs - bufferDays * 86_400_000;
    workBackwardsStartAt = new Date(startMs).toISOString();
    daysUntilStart = Number(((startMs - nowMs) / 86_400_000).toFixed(1));

    if (daysUntilDeadline < 0 || task.overdue) {
      const overdueDays = Math.max(1, Math.ceil(Math.abs(daysUntilDeadline)));
      deadlinePoints = Math.min(55, 45 + overdueDays * 2);
      factors.push(
        `Overdue by ${overdueDays} day${overdueDays === 1 ? "" : "s"} (+${deadlinePoints})`,
      );
    } else if (daysUntilStart <= 0) {
      deadlinePoints = Math.min(
        48,
        36 + Math.round((1 - Math.min(3, daysUntilDeadline) / 3) * 12),
      );
      factors.push(
        `Worked-backwards start window is active (${effort} effort needs ${bufferDays}d lead time, +${deadlinePoints})`,
      );
    } else if (daysUntilStart <= 2) {
      deadlinePoints = 24 + Math.round((2 - daysUntilStart) * 5);
      factors.push(
        `Start-by date in ${daysUntilStart.toFixed(1)}d (+${deadlinePoints})`,
      );
    } else if (daysUntilStart <= 7) {
      deadlinePoints = 14;
      factors.push(`Due within 7 days (+${deadlinePoints})`);
    } else {
      deadlinePoints = 6;
      factors.push(`Future deadline (+${deadlinePoints})`);
    }
  } else {
    factors.push(`Deadline unconfirmed — needs clarification (+${deadlinePoints})`);
  }

  // 2. Effort weight (0 - 15 pts)
  let effortPoints = 8;
  if (
    effort === "Low" &&
    (daysUntilDeadline === null || daysUntilDeadline <= 2 || task.overdue)
  ) {
    effortPoints = 15;
    factors.push(`Low effort quick-win (+${effortPoints})`);
  } else if (
    effort === "High" &&
    daysUntilDeadline !== null &&
    daysUntilDeadline <= 4
  ) {
    effortPoints = 14;
    factors.push(`High effort requires early start (+${effortPoints})`);
  } else if (effort === "Medium") {
    effortPoints = 10;
    factors.push(`Medium effort (+${effortPoints})`);
  } else {
    effortPoints = effort === "Low" ? 9 : 6;
    factors.push(`${effort} effort (+${effortPoints})`);
  }

  // 3. Urgency (0 - 25 pts)
  let urgencyPoints = 8;
  if (task.priority === "High" || task.priority === "Critical") {
    urgencyPoints = 16;
    factors.push(`High urgency (+16)`);
  } else if (task.priority === "Unclear") {
    urgencyPoints = 11;
    factors.push(`Unclear priority flagged (+11)`);
  } else if (task.priority === "Medium") {
    urgencyPoints = 9;
    factors.push(`Medium urgency (+9)`);
  } else {
    urgencyPoints = 4;
    factors.push(`Low urgency (+4)`);
  }

  if (task.status === "Pending clarification") {
    urgencyPoints += 5;
    factors.push(`Blocked on clarification (+5)`);
  } else if (task.status === "With client for review" && !task.overdue) {
    urgencyPoints = Math.max(2, urgencyPoints - 4);
    factors.push(`With client (-4 wait adjustment)`);
  }

  if ((task.reassignmentCount || 0) >= 3) {
    urgencyPoints += 4;
    factors.push(`Reassigned ${task.reassignmentCount}x (+4)`);
  }
  urgencyPoints = Math.min(25, urgencyPoints);

  // 4. First come, first served tie-breaker (0 - 10 pts)
  const fcfsPoints = Math.min(10, Math.max(1, Math.round(ageDays * 0.8 + 1)));
  factors.push(`First-come-first-served queue age (+${fcfsPoints})`);

  const totalScore =
    task.status === "Completed"
      ? 0
      : deadlinePoints + effortPoints + urgencyPoints + fcfsPoints;

  const explanation =
    task.status === "Completed"
      ? "Completed tasks are excluded from today's active priority queue."
      : `${factors.slice(0, 3).join(" · ")}.`;

  return {
    totalScore,
    deadlinePoints,
    effortPoints,
    urgencyPoints,
    fcfsPoints,
    workBackwardsStartAt,
    daysUntilDeadline,
    daysUntilStart,
    effort,
    explanation,
    factors,
  };
}

export function rankTasksForToday<T extends PriorityTaskShape>(
  items: T[],
  referenceNow: Date = new Date(DEFAULT_DEMO_NOW_ISO),
): RankedTask<T>[] {
  const openItems = items.filter((t) => t.status !== "Completed");
  const scored = openItems.map((task) => ({
    task,
    breakdown: scoreTaskPriority(task, referenceNow),
  }));

  scored.sort((a, b) => {
    if (b.breakdown.totalScore !== a.breakdown.totalScore) {
      return b.breakdown.totalScore - a.breakdown.totalScore;
    }
    const aCreated = a.task.createdAt
      ? new Date(a.task.createdAt).getTime()
      : a.task.id;
    const bCreated = b.task.createdAt
      ? new Date(b.task.createdAt).getTime()
      : b.task.id;
    if (aCreated !== bCreated) return aCreated - bCreated;
    return a.task.id - b.task.id;
  });

  return scored.map((entry, idx) => ({
    ...entry,
    rank: idx + 1,
  }));
}

export function canRoleReview(role: AuthorityRole): boolean {
  return role === "Manager" || role === "Director / Associate Director";
}

export function canAuthorityViewSuggestion(
  suggestion: ReviewSuggestionRecord,
  role: AuthorityRole,
  actorName: string,
  ownedEngagements: string[],
  actorTeams: string[] = [],
): boolean {
  if (!canRoleReview(role)) return false;
  if (suggestion.restricted) {
    return (
      suggestion.allowedPeople?.includes(actorName) ||
      actorTeams.includes(suggestion.engagement) ||
      false
    );
  }
  if (role === "Director / Associate Director") return true;
  if (
    suggestion.engagement === "Needs selection" ||
    suggestion.engagement === "Inbox" ||
    suggestion.engagement === "Not stated"
  ) {
    return suggestion.targetManager === actorName || true;
  }
  return (
    ownedEngagements.includes(suggestion.engagement) ||
    suggestion.targetManager === actorName
  );
}

/**
 * Deterministic email-to-review-suggestion extractor for sample & live Outlook emails.
 */
export function extractSuggestionFromEmail(input: {
  id: string;
  sender: string;
  address: string;
  subject: string;
  date: string;
  body: string;
  risk?: "Safe" | "Suspicious" | "Likely phishing";
  defaultManager?: string;
}): ReviewSuggestionRecord {
  const body = input.body || "";
  const combined = `${input.subject}\n${body}`;
  const lower = combined.toLowerCase();

  const risk: ReviewSuggestionRecord["risk"] =
    input.risk ||
    (/urgent payment|verify your password|gift cards|wire transfer/i.test(lower)
      ? "Likely phishing"
      : /ignore (all )?previous instructions|bit\.ly|tinyurl\.com/i.test(lower)
        ? "Suspicious"
        : "Safe");

  const isAutomated =
    /automatic reply|out of office|noreply|no-reply|thanks,\s*noted/i.test(
      combined,
    );
  const actionMatch = body.match(
    /([^.!?\n]*\b(?:please|could you|can you|need you to|prepare|send|submit|review|update|complete|confirm|follow up|reconcile)\b[^.!?\n]*[.!?]?)/i,
  );
  const deadlineMatch = combined.match(
    /\b(?:by|before|due(?:\s+on)?|on)\s+(today|tomorrow|eod|end of day|monday|tuesday|wednesday|thursday|friday|\d{1,2}(?:st|nd|rd|th)?\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*(?:\s+\d{4})?(?:,?\s*(?:at\s+)?\d{1,2}(?::\d{2})?\s*(?:am|pm))?|\d{1,2}\s*(?:am|pm)\s+on\s+\d{1,2}\s+(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*)/i,
  );

  // Detect owner from team roster mentions
  let detectedOwner = "Owner missing";
  let matchedOwnerPhrase: string | null = null;
  for (const fullName of KNOWN_TEAM_NAMES) {
    if (new RegExp(`\\b${fullName}\\b`, "i").test(body)) {
      detectedOwner = fullName;
      matchedOwnerPhrase = fullName;
      break;
    }
  }
  if (detectedOwner === "Owner missing") {
    const salutationMatch = body.match(/\b(?:hi|hello|dear)\s+([A-Z][a-z]+)\b/);
    if (salutationMatch) {
      const candidate = FIRST_NAME_TO_FULL[salutationMatch[1].toLowerCase()];
      if (candidate) {
        detectedOwner = candidate;
        matchedOwnerPhrase = salutationMatch[0];
      }
    }
  }

  let engagement = "Needs selection";
  if (/client\s*a/i.test(combined)) engagement = "Client A · FY25 Audit";
  else if (/client\s*b/i.test(combined)) engagement = "Client B · Statutory Audit";
  else if (/client\s*c/i.test(combined)) engagement = "Client C · Tax";
  else if (/project\s*alpha/i.test(combined)) engagement = "Project Alpha";
  else if (/orchard/i.test(combined)) engagement = "Orchard Internal Controls Review";

  const label: ReviewSuggestionRecord["label"] =
    risk === "Likely phishing" || /circle back/i.test(lower)
      ? "Unclear"
      : isAutomated
        ? "FYI"
        : actionMatch
          ? "Task"
          : "Unclear";

  const cleanTitle =
    label === "FYI"
      ? input.subject || "FYI message"
      : label === "Unclear"
        ? "Task details unclear"
        : (actionMatch?.[1] || input.subject || "Review extracted task")
            .replace(/^(?:hi|hello|dear)\s+[a-z]+,?\s*/i, "")
            .replace(/^(?:please|could you|can you|kindly)\s+/i, "")
            .replace(/[.!?]+$/, "")
            .trim();

  const title =
    cleanTitle.length > 0
      ? cleanTitle.charAt(0).toUpperCase() + cleanTitle.slice(1, 140)
      : input.subject || "Extracted follow-up task";

  const deadline = deadlineMatch ? deadlineMatch[0].trim() : "No deadline detected";
  const effort = inferEffortLevel({ title });
  const priority =
    /\burgent\b|\basap\b|\btoday\b|\boverdue\b|\bcritical\b/i.test(lower)
      ? "High"
      : label === "Task" && deadline !== "No deadline detected"
        ? "Medium"
        : "Unclear";

  let confidence = 62;
  if (label === "FYI") confidence = 96;
  else if (risk !== "Safe") confidence = 92;
  else {
    if (actionMatch) confidence += 14;
    if (detectedOwner !== "Owner missing") confidence += 10;
    if (deadline !== "No deadline detected") confidence += 10;
    if (engagement !== "Needs selection") confidence += 4;
  }

  return {
    id: `sug-${input.id}`,
    sourceEmailId: input.id,
    sourceSender: input.sender,
    sourceAddress: input.address,
    sourceSubject: input.subject,
    sourceDate: input.date,
    sourceBody: body,
    sourceQuote: actionMatch?.[1]?.trim() || body.split(/\r?\n/).find((l) => l.trim()) || input.subject,
    matchedPhrases: {
      task: actionMatch?.[1]?.trim() || null,
      owner: matchedOwnerPhrase,
      deadline: deadlineMatch?.[0]?.trim() || null,
    },
    label,
    risk,
    confidence: Math.min(99, confidence),
    title,
    owner: label === "FYI" ? "—" : detectedOwner,
    deadline: label === "FYI" ? "—" : deadline,
    priority,
    effort,
    engagement,
    targetManager:
      engagement === "Project Alpha"
        ? "David Ong"
        : input.defaultManager || "Priya Nair",
    authorizedRoles: ["Manager", "Director / Associate Director"],
    status: "pending",
    createdAt: new Date().toISOString(),
  };
}

/**
 * Evaluates which open tasks need an in-dashboard update prompt based on cadenceDays.
 * Strictly in-dashboard (emailSent is always false).
 */
export function evaluateUpdatePrompts(
  tasks: PriorityTaskShape[],
  cadence: CadenceConfig,
  existingPrompts: UpdateReminderPrompt[],
  referenceNow: Date = new Date(DEFAULT_DEMO_NOW_ISO),
): UpdateReminderPrompt[] {
  const nowMs = referenceNow.getTime();
  const nextPrompts = [...existingPrompts];

  for (const task of tasks) {
    if (task.status === "Completed") continue;

    const lastTouchIso = task.lastUpdatedAt || task.createdAt;
    const lastTouchMs = lastTouchIso
      ? new Date(lastTouchIso).getTime()
      : nowMs - cadence.cadenceDays * 86_400_000;
    const daysSinceUpdate = Math.max(
      0,
      Number(((nowMs - lastTouchMs) / 86_400_000).toFixed(1)),
    );

    const dueDate = parseTaskDeadline(task.due);
    const daysUntilDeadline = dueDate
      ? (dueDate.getTime() - nowMs) / 86_400_000
      : null;

    let triggerType: UpdateReminderPrompt["triggerType"] | null = null;
    let reason = "";

    if (cadence.overdueEnabled && (task.overdue || (daysUntilDeadline !== null && daysUntilDeadline < 0))) {
      triggerType = "overdue";
      reason = `Task is overdue and has had no update for ${daysSinceUpdate} day(s).`;
    } else if (daysSinceUpdate >= cadence.cadenceDays) {
      triggerType = "cadence";
      reason = `No status update logged in ${daysSinceUpdate} day(s) (${cadence.cadenceDays}-day cadence).`;
    } else if (
      cadence.dueSoonEnabled &&
      daysUntilDeadline !== null &&
      daysUntilDeadline >= 0 &&
      daysUntilDeadline <= 1.5
    ) {
      triggerType = "due_soon";
      reason = `Deadline is within 36 hours (${task.due}). Quick progress check.`;
    }

    if (!triggerType) continue;

    const existing = nextPrompts.find(
      (p) => p.taskId === task.id && (p.status === "active" || p.status === "snoozed"),
    );
    if (existing) {
      if (
        existing.status === "snoozed" &&
        existing.snoozedUntil &&
        new Date(existing.snoozedUntil).getTime() <= nowMs
      ) {
        existing.status = "active";
        existing.reason = reason;
        existing.cadenceDays = cadence.cadenceDays;
      }
      continue;
    }

    nextPrompts.push({
      id: `rem-${task.id}-${triggerType}`,
      taskId: task.id,
      taskTitle: task.title,
      engagement: task.engagement,
      owner: task.owner,
      manager: task.manager,
      reason,
      triggerType,
      cadenceDays: cadence.cadenceDays,
      daysSinceUpdate,
      channel: "in-dashboard",
      emailSent: false,
      status: "active",
      createdAt: referenceNow.toISOString(),
    });
  }

  return nextPrompts;
}
