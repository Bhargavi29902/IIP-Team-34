import type {
  AskRole,
  AskTask,
  HandoffChainData,
  TodayMeeting,
} from "../../mockData";
import { filterTasksByRole } from "../../mockData";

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
    const activeMeetings = context.meetings ?? [];
    const isLive = Boolean(context.liveMailbox?.isLive);
    const mailOwnerLabel = context.liveMailbox?.userEmail || "your mailbox";

    if (
      q.includes("holding up") ||
      q.includes("report") ||
      q.includes("bottleneck") ||
      q.includes("handoff")
    ) {
      return {
        type: "text",
        summary: activeTasks.length
          ? `I found ${activeTasks.length} current task${activeTasks.length === 1 ? "" : "s"}, but the available live data does not identify task handoffs.`
          : "No live task data is available to identify a report handoff.",
        quickReplies: ["Show my calendar", "What's overdue?"],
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
      const calendarOrigin = isLive ? "in Outlook Calendar" : "in the current data";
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
          ? `${topTask.dueDate} and prioritized from ${isLive ? mailOwnerLabel : "the available task data"}.`
          : "All assigned tasks are cleared.",
        quickReplies: ["Remind Priya", "What's in Priya's Outlook inbox?"],
      };
    }

    if (
      q.includes("inbox") ||
      q.includes("email") ||
      q.includes("mail") ||
      q.includes("outlook") ||
      q.includes("overdue") ||
      q.includes("task") ||
      q.includes("priority") ||
      q.includes("slow")
    ) {
      const overdueCount = activeTasks.filter((t) => t.dueTone === "red").length;
      const summary = isLive
        ? `Checked ${context.liveMailbox?.outlookCount ?? activeTasks.length} live emails in ${mailOwnerLabel} and extracted ${activeTasks.length} items (${overdueCount} urgent/overdue).`
        : `Found ${activeTasks.length} task${activeTasks.length === 1 ? "" : "s"} in the available data (${overdueCount} overdue).`;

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
        : `No live Outlook data is connected. There are ${activeTasks.length} tasks in the current context.`,
      suggestions: [
        "Summarize my inbox",
        "What's overdue?",
        "Who needs a follow-up?",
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
