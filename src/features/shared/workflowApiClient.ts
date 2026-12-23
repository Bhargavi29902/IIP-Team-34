import type {
  AuthorityRole,
  CadenceConfig,
  EffortLevel,
  FeedbackLogEntry,
  PriorityTaskShape,
  RankedTask,
  ReviewSuggestionRecord,
  UpdateReminderPrompt,
} from "../../shared/followUpEngine";
import { rankTasksForToday } from "../../shared/followUpEngine";

export interface SourceEmailItem {
  id: string;
  sender: string;
  address: string;
  to: string;
  date: string;
  subject: string;
  body: string;
  risk: "Safe" | "Suspicious" | "Likely phishing";
}

export async function fetchScoredTodayTasks<T extends PriorityTaskShape>(
  tasks: T[],
  role: AuthorityRole,
  actor: string,
): Promise<{ topPriority: RankedTask<T> | null; ranked: RankedTask<T>[] }> {
  try {
    const res = await fetch("/api/priority/score", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ tasks, role, actor }),
    });
    if (res.ok) {
      return (await res.json()) as {
        topPriority: RankedTask<T> | null;
        ranked: RankedTask<T>[];
      };
    }
  } catch {
    // Fallback to deterministic shared engine offline
  }
  const visible =
    role === "Admin / IT"
      ? []
      : role === "Staff"
        ? tasks.filter((t) => t.owner === actor)
        : tasks;
  const ranked = rankTasksForToday(visible);
  return { topPriority: ranked[0] || null, ranked };
}

export async function syncTasksToBackend(tasks: PriorityTaskShape[]): Promise<{
  activeReminders: UpdateReminderPrompt[];
  cadence: CadenceConfig;
} | null> {
  try {
    const res = await fetch("/api/tasks/sync", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ tasks }),
    });
    if (!res.ok) return null;
    return (await res.json()) as {
      activeReminders: UpdateReminderPrompt[];
      cadence: CadenceConfig;
    };
  } catch {
    return null;
  }
}

export async function fetchCadenceConfig(): Promise<CadenceConfig | null> {
  try {
    const res = await fetch("/api/settings/cadence");
    if (!res.ok) return null;
    return (await res.json()) as CadenceConfig;
  } catch {
    return null;
  }
}

export async function saveCadenceConfig(patch: {
  cadenceDays: 1 | 2 | 3;
  dueSoonEnabled: boolean;
  overdueEnabled: boolean;
}): Promise<{
  cadence: CadenceConfig;
  activeReminders: UpdateReminderPrompt[];
} | null> {
  try {
    const res = await fetch("/api/settings/cadence", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(patch),
    });
    if (!res.ok) return null;
    return (await res.json()) as {
      cadence: CadenceConfig;
      activeReminders: UpdateReminderPrompt[];
    };
  } catch {
    return null;
  }
}

export async function fetchActiveReminders(): Promise<{
  cadence: CadenceConfig;
  activeReminders: UpdateReminderPrompt[];
  allReminders: UpdateReminderPrompt[];
} | null> {
  try {
    const res = await fetch("/api/reminders");
    if (!res.ok) return null;
    return (await res.json()) as {
      cadence: CadenceConfig;
      activeReminders: UpdateReminderPrompt[];
      allReminders: UpdateReminderPrompt[];
    };
  } catch {
    return null;
  }
}

export async function respondReminderOnServer(
  reminderId: string,
  payload: {
    action: "mark_updated" | "snooze" | "dismiss";
    actor: string;
    role: AuthorityRole;
    note?: string;
  },
): Promise<boolean> {
  try {
    const res = await fetch(`/api/reminders/${encodeURIComponent(reminderId)}/respond`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    return res.ok;
  } catch {
    return false;
  }
}

export async function fetchAuthorizedReviewQueue(params: {
  role: AuthorityRole;
  actor: string;
  ownedEngagements: string[];
  actorTeams: string[];
}): Promise<{
  authorized: boolean;
  pending: ReviewSuggestionRecord[];
  feedbackLog: FeedbackLogEntry[];
}> {
  const qs = new URLSearchParams({
    role: params.role,
    actor: params.actor,
    ownedEngagements: params.ownedEngagements.join("|"),
    actorTeams: params.actorTeams.join("|"),
  });
  const res = await fetch(`/api/review?${qs.toString()}`);
  if (res.status === 403) {
    return { authorized: false, pending: [], feedbackLog: [] };
  }
  if (!res.ok) {
    throw new Error("Failed to load review queue");
  }
  return (await res.json()) as {
    authorized: boolean;
    pending: ReviewSuggestionRecord[];
    feedbackLog: FeedbackLogEntry[];
  };
}

export async function runSampleExtractionOnServer(
  emails?: Array<{
    id?: string;
    sender: string;
    address?: string;
    subject: string;
    date?: string;
    body: string;
    risk?: "Safe" | "Suspicious" | "Likely phishing";
  }>,
): Promise<{ addedCount: number; added: ReviewSuggestionRecord[] } | null> {
  try {
    const res = await fetch("/api/extraction/run", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ emails }),
    });
    if (!res.ok) return null;
    return (await res.json()) as {
      addedCount: number;
      added: ReviewSuggestionRecord[];
    };
  } catch {
    return null;
  }
}

export async function submitReviewDecision(
  suggestionId: string,
  payload: {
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
): Promise<{
  ok: boolean;
  error?: string;
  createdTask?: PriorityTaskShape & Record<string, unknown>;
  feedback?: FeedbackLogEntry;
}> {
  const res = await fetch(
    `/api/review/${encodeURIComponent(suggestionId)}/decision`,
    {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    },
  );
  const data = (await res.json()) as {
    error?: string;
    createdTask?: PriorityTaskShape & Record<string, unknown>;
    feedback?: FeedbackLogEntry;
  };
  if (!res.ok) {
    return { ok: false, error: data.error || "Decision failed." };
  }
  return { ok: true, createdTask: data.createdTask, feedback: data.feedback };
}

export async function fetchSourceEmails(): Promise<SourceEmailItem[]> {
  try {
    const res = await fetch("/api/emails");
    if (!res.ok) return [];
    const data = (await res.json()) as { emails?: SourceEmailItem[] };
    return data.emails ?? [];
  } catch {
    return [];
  }
}
