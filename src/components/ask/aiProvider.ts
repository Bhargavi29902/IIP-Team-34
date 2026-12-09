import type {
  AskRole,
  AskTask,
  HandoffChainData,
  TodayMeeting,
} from "../../mockData";
import {
  REPORT_HANDOFF,
  TODAY_MEETINGS,
  filterTasksByRole,
} from "../../mockData";

export type AskAnswerType = "taskList" | "handoff" | "timeline" | "text";

export interface AskAnswer {
  type: AskAnswerType;
  summary: string;
  tasks?: AskTask[];
  handoff?: HandoffChainData;
  meetings?: TodayMeeting[];
  topPriorityTask?: AskTask;
  whyFirst?: string;
  suggestions?: string[];
  quickReplies?: string[];
}

export interface AiQueryContext {
  role: AskRole;
  staffUserName: string;
  tasks: AskTask[];
  meetings?: TodayMeeting[];
  liveMailbox?: {
    isLive: boolean;
    outlookCount: number;
    userEmail?: string;
    userName?: string;
  };
}

/**
 * Adapter interface for all Ask AI inference calls.
 * MockProvider is active in this demo; AzureOpenAiProvider is stubbed for backend wiring.
 */
export interface AiProvider {
  readonly name: string;
  answer(question: string, context: AiQueryContext): Promise<AskAnswer>;
}

export class MockProvider implements AiProvider {
  readonly name = "MockProvider (Live Outlook + Local Fallback)";

  async answer(question: string, context: AiQueryContext): Promise<AskAnswer> {
    const q = question.trim().toLowerCase();
    const visibleTasks = filterTasksByRole(context.tasks, context.role, context.staffUserName);
    const activeTasks = visibleTasks.filter((t) => !t.dismissed);
    const activeMeetings =
      context.meetings && context.meetings.length > 0 ? context.meetings : TODAY_MEETINGS;
    const isLive = Boolean(context.liveMailbox?.isLive);
    const mailOwnerLabel = context.liveMailbox?.userEmail || "priya.n.cla@outlook.com";

    if (
      q.includes("holding up") ||
      q.includes("report") ||
      q.includes("bottleneck") ||
      q.includes("handoff")
    ) {
      const holderName =
        REPORT_HANDOFF.nodes.find((n) => n.isCurrentHolder)?.name ?? "Meera";
      const summary =
        context.role === "Staff"
          ? `${holderName} has the Acme Audit Summary Report after your handoff — waiting 3 days for review.`
          : `${holderName} is currently holding the Acme Audit Summary Report, waiting 3 days since Rahul handed it off.`;

      return {
        type: "handoff",
        summary,
        handoff: REPORT_HANDOFF,
        quickReplies: ["Remind Meera", "Show my calendar"],
      };
    }

    if (
      q.includes("day look like") ||
      q.includes("my day") ||
      q.includes("calendar") ||
      q.includes("schedule") ||
      q.includes("today")
    ) {
      const sorted = [...activeTasks].sort((a, b) => {
        const score = { red: 0, amber: 1, green: 2 };
        return score[a.dueTone] - score[b.dueTone];
      });
      const topTask = sorted[0];
      const calendarOrigin =
        context.meetings && context.meetings.length > 0 ? "from Outlook Calendar" : "on the schedule";
      const summary =
        context.role === "Staff"
          ? `You have ${activeMeetings.length} meetings today ${calendarOrigin} and ${sorted.length} tasks slotted between them.`
          : `Today has ${activeMeetings.length} meetings ${calendarOrigin} and ${sorted.length} tasks slotted between them.`;

      return {
        type: "timeline",
        summary,
        meetings: activeMeetings,
        tasks: sorted,
        topPriorityTask: topTask,
        whyFirst: topTask
          ? `${topTask.dueDate === "3d late" ? "3 days overdue" : topTask.dueDate} and prioritized from ${isLive ? mailOwnerLabel : "Acme audit"}.`
          : "All assigned tasks are cleared.",
        quickReplies: ["Remind Priya", "What's in Priya's Outlook inbox?"],
      };
    }

    if (
      q.includes("inbox") ||
      q.includes("email") ||
      q.includes("mail") ||
      q.includes("outlook") ||
      q.includes("priya") ||
      q.includes("overdue") ||
      q.includes("acme") ||
      q.includes("audit") ||
      q.includes("task") ||
      q.includes("priority") ||
      q.includes("slow")
    ) {
      const overdueCount = activeTasks.filter((t) => t.dueTone === "red").length;
      const summary = isLive
        ? `Checked ${context.liveMailbox?.outlookCount ?? activeTasks.length} live emails in ${mailOwnerLabel} and extracted ${activeTasks.length} items (${overdueCount} urgent/overdue).`
        : context.role === "Staff"
          ? `You have ${activeTasks.length} tasks in Priya's queue (${overdueCount} overdue) — please verify before confirming.`
          : `Found ${activeTasks.length} tasks from Priya's mailbox (${overdueCount} overdue) ranked by urgency.`;

      return {
        type: "taskList",
        summary,
        tasks: activeTasks,
        quickReplies: ["Remind Priya", "Mark done", "Show my calendar"],
      };
    }

    return {
      type: "text",
      summary: isLive
        ? `Connected to live Outlook (${mailOwnerLabel}, ${context.liveMailbox?.outlookCount ?? 0} messages loaded). Try asking about Priya's Outlook inbox, overdue tasks, or today's schedule.`
        : context.role === "Staff"
          ? `Showing ${context.staffUserName}'s personal view. Try one of the quick questions below to inspect Priya's mailbox tasks, handoffs, or schedule.`
          : "I can check Priya's Outlook inbox, overdue tasks, report handoffs, or today's schedule.",
      suggestions: [
        "What's in Priya's Outlook inbox?",
        "What's overdue on the Acme audit?",
        "Who is holding up the report?",
        "What does my day look like?",
      ],
    };
  }
}

/**
 * Server-side Azure OpenAI stub (Southeast Asia / Singapore region).
 * Never stores or exposes API keys in browser code; reads from server environment only.
 */
export class AzureOpenAiProvider implements AiProvider {
  readonly name = "AzureOpenAiProvider (Southeast Asia Stub)";

  private getServerConfig() {
    const env =
      typeof process !== "undefined" && process.env
        ? process.env
        : ({} as Record<string, string | undefined>);

    return {
      endpoint: env.AZURE_OPENAI_ENDPOINT,
      apiKey: env.AZURE_OPENAI_API_KEY,
      deployment: env.AZURE_OPENAI_DEPLOYMENT,
    };
  }

  async answer(_question: string, _context: AiQueryContext): Promise<AskAnswer> {
    this.getServerConfig();
    throw new Error(
      "AzureOpenAiProvider is not enabled in this prototype (server-side proxy required).",
    );
  }
}

export const activeAiProvider: AiProvider = new MockProvider();
