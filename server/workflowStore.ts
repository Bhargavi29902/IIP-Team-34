import fs from "node:fs";
import path from "node:path";
import {
  DEFAULT_DEMO_NOW_ISO,
  canAuthorityViewSuggestion,
  canRoleReview,
  evaluateUpdatePrompts,
  extractSuggestionFromEmail,
  formatSgTimestamp,
  inferEffortLevel,
  rankTasksForToday,
  type AuthorityRole,
  type CadenceConfig,
  type EffortLevel,
  type FeedbackLogEntry,
  type PriorityTaskShape,
  type ReviewSuggestionRecord,
  type UpdateReminderPrompt,
} from "../src/shared/followUpEngine.ts";

export interface StoredAuditEntry {
  id: number;
  category: "Status" | "Owner and holder" | "Deadline";
  actor: string;
  role: AuthorityRole;
  at: string;
  change: string;
  reason: string;
  source: "Manual change" | "AI suggestion approved" | "Reminder";
}

export interface StoredTask extends PriorityTaskShape {
  waitingSince?: string;
  nextFollowUp?: string;
  sourceDeleted?: boolean;
  reviewer?: string;
  sourceEmail?: string;
  history: StoredAuditEntry[];
}

export interface SampleSourceEmail {
  id: string;
  sender: string;
  address: string;
  to: string;
  date: string;
  subject: string;
  body: string;
  risk: "Safe" | "Suspicious" | "Likely phishing";
  engagementHint?: string;
}

export interface FollowUpStore {
  tasks: StoredTask[];
  emails: SampleSourceEmail[];
  suggestions: ReviewSuggestionRecord[];
  feedbackLog: FeedbackLogEntry[];
  cadence: CadenceConfig;
  reminders: UpdateReminderPrompt[];
  lastSchedulerRunAt: string;
}

const DATA_DIR = path.resolve(process.cwd(), "data");
const STORE_PATH = path.join(DATA_DIR, "followup-store.json");

const DEMO_SAMPLE_EMAILS: SampleSourceEmail[] = [
  {
    id: "mail-1",
    sender: "Mei Chen",
    address: "mei.chen@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 09:12 SGT",
    subject: "Draft reconciliation summary — Client A",
    risk: "Safe",
    engagementHint: "Client A · FY25 Audit",
    body: `Hi Priya,

Following up on what we discussed this morning for Client A:

Please prepare the draft reconciliation summary by 20 Nov 2026, 5:00 PM SGT and send it to Priya Nair for review.

Use the latest trial balance and bank statements already on file.

Thanks,
Mei Chen`,
  },
  {
    id: "mail-2",
    sender: "Daniel Wong",
    address: "daniel.wong@client-b.example",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 10:05 SGT",
    subject: "Signed engagement letter — Client B",
    risk: "Safe",
    engagementHint: "Client B · Statutory Audit",
    body: `Hello Priya,

Could you send over the signed engagement letter for Client B when you get a chance? Our finance director asked for a copy before Friday.

Regards,
Daniel Wong`,
  },
  {
    id: "mail-3",
    sender: "David Ong",
    address: "david.ong@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 11:20 SGT",
    subject: "Urgent lead schedule update — Project Alpha",
    risk: "Safe",
    engagementHint: "Project Alpha",
    body: `Hi Jamie,

Urgent for Project Alpha: please update the lead schedule and confirm the client call by tomorrow 5:00 PM.

Thanks,
David Ong`,
  },
  {
    id: "mail-4",
    sender: "Rahul Menon",
    address: "rahul.menon@cla-demo.com",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 08:40 SGT",
    subject: "Re: Lead schedule",
    risk: "Safe",
    body: `Thanks, noted. Appreciate the quick update, Priya.

Rahul`,
  },
  {
    id: "mail-5",
    sender: "External Sender",
    address: "alerts@paypa1-verify.example",
    to: "Priya Nair <priya.n.cla@outlook.com>",
    date: "Mon 16 Nov 2026, 12:47 SGT",
    subject: "Urgent payment verification required",
    risk: "Likely phishing",
    body: `An urgent payment is required today. Verify your password immediately to avoid account suspension.`,
  },
];

function createSeedTasks(): StoredTask[] {
  const ref = new Date(DEFAULT_DEMO_NOW_ISO).getTime();
  const daysAgo = (d: number) => new Date(ref - d * 86_400_000).toISOString();

  return [
    {
      id: 2,
      title: "Respond to client query on accruals",
      engagement: "Client A · FY25 Audit",
      owner: "Jamie Tan",
      manager: "David Ong",
      due: "18 Nov, 5:00 PM",
      status: "With client for review",
      priority: "High",
      effort: "Low",
      holder: "Client contact",
      type: "Waiting on client",
      waitingSince: "Mon 16 Nov 2026, 11:30 AM SGT",
      nextFollowUp: "Sat 21 Nov 2026",
      createdAt: daysAgo(4),
      lastUpdatedAt: daysAgo(2.5),
      sourceEmailId: "mail-1",
      sourceQuote: "Please respond to the client query on accruals before 18 Nov.",
      history: [],
    },
    {
      id: 3,
      title: "Adjust audit report per review notes",
      engagement: "Project Alpha",
      owner: "Mei Chen",
      manager: "Priya Nair",
      due: "2 Dec 2026",
      status: "With colleague for review",
      priority: "Medium",
      effort: "High",
      holder: "Priya Nair",
      type: "Internal",
      createdAt: daysAgo(6),
      lastUpdatedAt: daysAgo(3),
      sourceEmailId: "mail-3",
      sourceQuote: "Adjust audit report per review notes for Project Alpha.",
      history: [],
    },
    {
      id: 4,
      title: "Follow up on missing bank confirmation",
      engagement: "Client B · Statutory Audit",
      owner: "Arjun Rao",
      manager: "David Ong",
      due: "12 Nov 2026",
      status: "In progress",
      priority: "High",
      effort: "Low",
      holder: "Arjun Rao",
      type: "Waiting on client",
      overdue: true,
      reassignmentCount: 6,
      sourceDeleted: true,
      createdAt: daysAgo(8),
      lastUpdatedAt: daysAgo(3.2),
      sourceEmailId: "mail-2",
      sourceQuote: "Follow up on missing bank confirmation for Client B.",
      history: [],
    },
    {
      id: 5,
      title: "Complete tax provision reconciliation",
      engagement: "Client C · Tax",
      owner: "Sofia Lee",
      manager: "Priya Nair",
      due: "8 Jan 2027",
      status: "To do",
      priority: "Medium",
      effort: "High",
      holder: "Sofia Lee",
      type: "Internal",
      createdAt: daysAgo(1),
      lastUpdatedAt: daysAgo(1),
      history: [],
    },
    {
      id: 6,
      title: "Resolve review note on revenue testing",
      engagement: "Client A · FY25 Audit",
      owner: "Mei Chen",
      manager: "Priya Nair",
      due: "17 Nov 2026, 3:00 PM",
      status: "In progress",
      priority: "High",
      effort: "Medium",
      holder: "Mei Chen",
      type: "Internal",
      createdAt: daysAgo(5),
      lastUpdatedAt: daysAgo(2.2),
      sourceEmailId: "mail-1",
      sourceQuote: "Resolve review note on revenue testing ahead of tomorrow's cutoff.",
      history: [],
    },
    {
      id: 7,
      title: "Review draft audit adjustments",
      engagement: "Client A · FY25 Audit",
      owner: "Arjun Rao",
      manager: "Priya Nair",
      due: "20 Nov 2026, 12:00 PM",
      status: "With colleague for review",
      priority: "Medium",
      effort: "Medium",
      holder: "Priya Nair",
      type: "Internal",
      createdAt: daysAgo(3),
      lastUpdatedAt: daysAgo(1),
      history: [],
    },
    {
      id: 8,
      title: "Confirm final sign-off approach",
      engagement: "Client A · FY25 Audit",
      owner: "Jamie Tan",
      manager: "Priya Nair",
      due: "21 Nov 2026, 10:00 AM",
      status: "Pending clarification",
      priority: "Unclear",
      effort: "Low",
      holder: "Priya Nair",
      type: "Internal",
      createdAt: daysAgo(4),
      lastUpdatedAt: daysAgo(2.4),
      history: [],
    },
  ];
}

function createInitialStore(): FollowUpStore {
  const tasks = createSeedTasks();
  const cadence: CadenceConfig = {
    cadenceDays: 2,
    dueSoonEnabled: true,
    overdueEnabled: true,
    emailEnabled: false,
    updatedAt: DEFAULT_DEMO_NOW_ISO,
  };

  // Seed suggestions by running our extraction engine over initial sample emails
  const suggestions = DEMO_SAMPLE_EMAILS.slice(0, 3).map((email) => {
    const extracted = extractSuggestionFromEmail({
      id: email.id,
      sender: email.sender,
      address: email.address,
      subject: email.subject,
      date: email.date,
      body: email.body,
      risk: email.risk,
      defaultManager: "Priya Nair",
    });
    if (email.engagementHint) {
      extracted.engagement = email.engagementHint;
      if (email.engagementHint === "Project Alpha") {
        extracted.targetManager = "David Ong";
      }
    }
    return extracted;
  });

  const reminders = evaluateUpdatePrompts(tasks, cadence, []);

  return {
    tasks,
    emails: DEMO_SAMPLE_EMAILS,
    suggestions,
    feedbackLog: [],
    cadence,
    reminders,
    lastSchedulerRunAt: DEFAULT_DEMO_NOW_ISO,
  };
}

let cachedStore: FollowUpStore | null = null;

export function readStore(): FollowUpStore {
  if (cachedStore) return cachedStore;
  try {
    if (fs.existsSync(STORE_PATH)) {
      const raw = fs.readFileSync(STORE_PATH, "utf-8");
      cachedStore = JSON.parse(raw) as FollowUpStore;
      return cachedStore;
    }
  } catch {
    // Fall back to fresh seed store if unreadable
  }
  cachedStore = createInitialStore();
  writeStore(cachedStore);
  return cachedStore;
}

export function writeStore(store: FollowUpStore): void {
  cachedStore = store;
  fs.mkdirSync(DATA_DIR, { recursive: true });
  fs.writeFileSync(STORE_PATH, JSON.stringify(store, null, 2), "utf-8");
}

export function resetDemoStore(): FollowUpStore {
  const fresh = createInitialStore();
  writeStore(fresh);
  return fresh;
}

export function runSampleExtraction(
  customEmails?: Array<{
    id?: string;
    sender: string;
    address?: string;
    subject: string;
    date?: string;
    body: string;
    risk?: "Safe" | "Suspicious" | "Likely phishing";
  }>,
): {
  addedCount: number;
  added: ReviewSuggestionRecord[];
  suggestions: ReviewSuggestionRecord[];
} {
  const store = readStore();
  const sourceList =
    customEmails && customEmails.length > 0
      ? customEmails.map((item, idx) => ({
          id: item.id || `sample-${Date.now()}-${idx}`,
          sender: item.sender || "Sample Sender",
          address: item.address || "sender@cla-demo.com",
          to: "Priya Nair <priya.n.cla@outlook.com>",
          date: item.date || formatSgTimestamp(),
          subject: item.subject || "(No subject)",
          body: item.body || "",
          risk: item.risk || ("Safe" as const),
        }))
      : store.emails;

  const existingIds = new Set(store.suggestions.map((s) => s.sourceEmailId));
  const added: ReviewSuggestionRecord[] = [];

  for (const email of sourceList) {
    if (!store.emails.some((e) => e.id === email.id)) {
      store.emails.unshift(email);
    }
    if (existingIds.has(email.id)) continue;

    const extracted = extractSuggestionFromEmail({
      id: email.id,
      sender: email.sender,
      address: email.address,
      subject: email.subject,
      date: email.date,
      body: email.body,
      risk: email.risk,
      defaultManager: "Priya Nair",
    });

    if (extracted.label === "FYI") continue;
    store.suggestions.unshift(extracted);
    added.push(extracted);
  }

  writeStore(store);
  return { addedCount: added.length, added, suggestions: store.suggestions };
}

export function getAuthorizedReviewQueue(
  role: AuthorityRole,
  actorName: string,
  ownedEngagements: string[] = [],
  actorTeams: string[] = [],
): {
  authorized: boolean;
  pending: ReviewSuggestionRecord[];
  feedbackLog: FeedbackLogEntry[];
} {
  const store = readStore();
  if (!canRoleReview(role)) {
    return { authorized: false, pending: [], feedbackLog: [] };
  }

  const pending = store.suggestions.filter(
    (s) =>
      s.status === "pending" &&
      canAuthorityViewSuggestion(s, role, actorName, ownedEngagements, actorTeams),
  );
  return {
    authorized: true,
    pending,
    feedbackLog: store.feedbackLog,
  };
}

export function decideReviewSuggestion(
  suggestionId: string,
  params: {
    decision: "confirm" | "edit" | "dismiss";
    actor: string;
    role: AuthorityRole;
    edits?: {
      title?: string;
      owner?: string;
      deadline?: string;
      priority?: string;
      effort?: EffortLevel;
      engagement?: string;
    };
    reason?: string;
  },
): {
  ok: boolean;
  status: number;
  error?: string;
  suggestion?: ReviewSuggestionRecord;
  createdTask?: StoredTask;
  feedback?: FeedbackLogEntry;
} {
  if (!canRoleReview(params.role)) {
    return {
      ok: false,
      status: 403,
      error: "Only authorised Managers or Directors can review AI suggestions.",
    };
  }

  const store = readStore();
  const suggestion = store.suggestions.find((s) => s.id === suggestionId);
  if (!suggestion) {
    return { ok: false, status: 404, error: "Review suggestion not found." };
  }

  if (suggestion.status !== "pending") {
    return {
      ok: false,
      status: 409,
      error: `Suggestion already marked as ${suggestion.status}.`,
    };
  }

  if (
    params.decision !== "dismiss" &&
    suggestion.risk === "Likely phishing"
  ) {
    return {
      ok: false,
      status: 400,
      error: "Likely phishing emails cannot create tasks.",
    };
  }

  if (params.decision === "dismiss") {
    const cleanReason = (params.reason || "").trim();
    if (cleanReason.length < 5) {
      return {
        ok: false,
        status: 400,
        error: "Please enter at least 5 characters explaining why this suggestion was dismissed.",
      };
    }

    suggestion.status = "dismissed";
    suggestion.decidedAt = new Date().toISOString();
    suggestion.decidedBy = params.actor;
    suggestion.decisionReason = cleanReason;

    const feedback: FeedbackLogEntry = {
      id: `fb-${Date.now()}`,
      suggestionId: suggestion.id,
      decision: "dismiss",
      actor: params.actor,
      role: params.role,
      at: formatSgTimestamp(),
      sourceEmailId: suggestion.sourceEmailId,
      sourceSubject: suggestion.sourceSubject,
      sourceQuote: suggestion.sourceQuote,
      aiSuggested: {
        title: suggestion.title,
        owner: suggestion.owner,
        deadline: suggestion.deadline,
        priority: suggestion.priority,
        effort: suggestion.effort,
        engagement: suggestion.engagement,
      },
      reason: cleanReason,
    };

    store.feedbackLog.unshift(feedback);
    writeStore(store);
    return { ok: true, status: 200, suggestion, feedback };
  }

  const finalTitle = (params.edits?.title ?? suggestion.title).trim();
  const finalOwner = (params.edits?.owner ?? suggestion.owner).trim();
  const finalDeadline = (params.edits?.deadline ?? suggestion.deadline).trim();
  const finalPriority = (params.edits?.priority ?? suggestion.priority).trim();
  const finalEffort = params.edits?.effort ?? suggestion.effort;
  const finalEngagement = (
    params.edits?.engagement ?? suggestion.engagement
  ).trim();

  if (!finalEngagement || finalEngagement === "Needs selection") {
    return {
      ok: false,
      status: 400,
      error: "Select an authorised engagement before confirming.",
    };
  }

  const wasEdited =
    finalTitle !== suggestion.title ||
    finalOwner !== suggestion.owner ||
    finalDeadline !== suggestion.deadline ||
    finalPriority !== suggestion.priority ||
    finalEffort !== suggestion.effort ||
    finalEngagement !== suggestion.engagement;

  const actualDecision =
    params.decision === "edit" || wasEdited ? "edit" : "confirm";

  const nextId =
    store.tasks.reduce((max, t) => Math.max(max, t.id), 100) + 1;
  const nowIso = new Date().toISOString();
  const timestamp = formatSgTimestamp();

  const createdTask: StoredTask = {
    id: nextId,
    title: finalTitle,
    engagement: finalEngagement,
    owner: finalOwner === "Owner missing" ? params.actor : finalOwner,
    manager: suggestion.targetManager || params.actor,
    due: finalDeadline,
    status: "To do",
    priority: finalPriority === "Unclear" ? "Medium" : finalPriority,
    effort: finalEffort || inferEffortLevel({ title: finalTitle }),
    holder: finalOwner === "Owner missing" ? params.actor : finalOwner,
    type: "Internal",
    reviewer: params.actor,
    sourceEmail: `source://${suggestion.sourceEmailId}`,
    sourceEmailId: suggestion.sourceEmailId,
    sourceQuote: suggestion.sourceQuote,
    createdAt: DEFAULT_DEMO_NOW_ISO,
    lastUpdatedAt: nowIso,
    history: [
      {
        id: Date.now(),
        category: "Status",
        actor: params.actor,
        role: params.role,
        at: timestamp,
        change:
          actualDecision === "edit"
            ? `Edited & approved by ${params.actor}`
            : `Approved by ${params.actor}`,
        reason:
          actualDecision === "edit"
            ? "Human override of AI suggestion"
            : "AI suggestion confirmed",
        source: "AI suggestion approved",
      },
    ],
  };

  suggestion.status = actualDecision === "edit" ? "edited" : "confirmed";
  suggestion.decidedAt = nowIso;
  suggestion.decidedBy = params.actor;
  suggestion.createdTaskId = createdTask.id;

  const feedback: FeedbackLogEntry = {
    id: `fb-${Date.now()}`,
    suggestionId: suggestion.id,
    decision: actualDecision,
    actor: params.actor,
    role: params.role,
    at: timestamp,
    sourceEmailId: suggestion.sourceEmailId,
    sourceSubject: suggestion.sourceSubject,
    sourceQuote: suggestion.sourceQuote,
    aiSuggested: {
      title: suggestion.title,
      owner: suggestion.owner,
      deadline: suggestion.deadline,
      priority: suggestion.priority,
      effort: suggestion.effort,
      engagement: suggestion.engagement,
    },
    humanFinal: {
      title: createdTask.title,
      owner: createdTask.owner,
      deadline: createdTask.due,
      priority: createdTask.priority,
      effort: createdTask.effort || "Medium",
      engagement: createdTask.engagement,
    },
    createdTaskId: createdTask.id,
  };

  store.tasks.push(createdTask);
  store.feedbackLog.unshift(feedback);
  store.reminders = evaluateUpdatePrompts(
    store.tasks,
    store.cadence,
    store.reminders,
  );
  writeStore(store);

  return { ok: true, status: 200, suggestion, createdTask, feedback };
}

export function getRankedTodayView(
  role: AuthorityRole,
  actorName: string,
  extraTasks?: StoredTask[],
) {
  const store = readStore();
  const baseTasks = extraTasks && extraTasks.length ? extraTasks : store.tasks;
  const visible =
    role === "Admin / IT"
      ? []
      : role === "Staff"
        ? baseTasks.filter((t) => t.owner === actorName)
        : baseTasks;
  const ranked = rankTasksForToday(visible);
  return {
    topPriority: ranked[0] || null,
    ranked,
  };
}

export function runReminderSchedulerTick(): {
  cadence: CadenceConfig;
  activeReminders: UpdateReminderPrompt[];
  allReminders: UpdateReminderPrompt[];
  lastSchedulerRunAt: string;
} {
  const store = readStore();
  store.reminders = evaluateUpdatePrompts(
    store.tasks,
    store.cadence,
    store.reminders,
  );
  store.lastSchedulerRunAt = new Date().toISOString();
  writeStore(store);
  return {
    cadence: store.cadence,
    activeReminders: store.reminders.filter((r) => r.status === "active"),
    allReminders: store.reminders,
    lastSchedulerRunAt: store.lastSchedulerRunAt,
  };
}

export function updateCadenceSettings(patch: {
  cadenceDays?: 1 | 2 | 3;
  dueSoonEnabled?: boolean;
  overdueEnabled?: boolean;
}): CadenceConfig {
  const store = readStore();
  if (
    patch.cadenceDays === 1 ||
    patch.cadenceDays === 2 ||
    patch.cadenceDays === 3
  ) {
    store.cadence.cadenceDays = patch.cadenceDays;
  }
  if (typeof patch.dueSoonEnabled === "boolean") {
    store.cadence.dueSoonEnabled = patch.dueSoonEnabled;
  }
  if (typeof patch.overdueEnabled === "boolean") {
    store.cadence.overdueEnabled = patch.overdueEnabled;
  }
  store.cadence.emailEnabled = false; // strictly in-dashboard, no email
  store.cadence.updatedAt = new Date().toISOString();

  // Re-evaluate prompts immediately against updated cadence
  store.reminders = evaluateUpdatePrompts(
    store.tasks,
    store.cadence,
    store.reminders.filter((r) => r.status !== "active"),
  );
  writeStore(store);
  return store.cadence;
}

export function respondToReminderPrompt(
  reminderId: string,
  params: {
    action: "mark_updated" | "snooze" | "dismiss";
    actor: string;
    role: AuthorityRole;
    note?: string;
  },
): {
  ok: boolean;
  status: number;
  error?: string;
  reminder?: UpdateReminderPrompt;
  task?: StoredTask;
} {
  const store = readStore();
  const reminder = store.reminders.find((r) => r.id === reminderId);
  if (!reminder) {
    return { ok: false, status: 404, error: "Reminder prompt not found." };
  }

  const now = new Date();
  reminder.respondedAt = now.toISOString();
  reminder.respondedBy = params.actor;

  let updatedTask: StoredTask | undefined;
  if (params.action === "mark_updated") {
    reminder.status = "updated";
    const task = store.tasks.find((t) => t.id === reminder.taskId);
    if (task) {
      task.lastUpdatedAt = DEFAULT_DEMO_NOW_ISO;
      task.history.push({
        id: Date.now(),
        category: "Status",
        actor: params.actor,
        role: params.role,
        at: formatSgTimestamp(),
        change: "Progress check-in recorded from reminder prompt",
        reason: params.note?.trim() || "Task progress updated in-dashboard",
        source: "Reminder",
      });
      updatedTask = task;
    }
  } else if (params.action === "snooze") {
    reminder.status = "snoozed";
    reminder.snoozedUntil = new Date(
      now.getTime() + store.cadence.cadenceDays * 86_400_000,
    ).toISOString();
  } else {
    reminder.status = "dismissed";
  }

  writeStore(store);
  return { ok: true, status: 200, reminder, task: updatedTask };
}
