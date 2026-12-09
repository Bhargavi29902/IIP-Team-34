import type { AiProvider, AiQueryContext, AskAnswer, AskAnswerType } from "./components/ask/aiProvider";
import { activeAiProvider } from "./components/ask/aiProvider";

export const TYPING_DOTS_MS = 500;

export const STEP_TIMINGS_MS = {
  understand: 550,
  scan: 1350,
  mask: 700,
  rank: 750,
  write: 650,
} as const;

export const SLOW_THRESHOLD_MS = 8000;
export const OUTLOOK_TOTAL_MESSAGES = 9;
export const TEAMS_TOTAL_MESSAGES = 5;
export const TOTAL_TASKS_FOUND = 6;

export type WaitingStepId = "understand" | "scan" | "mask" | "rank" | "write";
export type StepStatus = "pending" | "active" | "done";

export interface WaitingStepState {
  id: WaitingStepId;
  label: string;
  detail?: string;
  status: StepStatus;
}

export interface StreamProgressSnapshot {
  statusLine: string;
  progressPercent: number;
  steps: WaitingStepState[];
  outlookCount: number;
  teamsCount: number;
  outlookDone: boolean;
  teamsDone: boolean;
  tasksFound: number;
  maxTasksForPreview: number;
  expectedAnswerType: AskAnswerType;
  isSlow: boolean;
  slowMessage: string | null;
}

export interface AskStreamCallbacks {
  onTypingStart: () => void;
  onWaitingStart: (initial: StreamProgressSnapshot) => void;
  onProgress: (snapshot: StreamProgressSnapshot) => void;
  onComplete: (answer: AskAnswer) => void;
  onError: (message: string) => void;
  onStopped: () => void;
}

export interface AskStreamSubscription {
  stop: () => void;
}

/**
 * Clean interface separating streaming UX from underlying AI inference.
 * MockAskStreamClient can be swapped for an SSE/WebSocket client backed by AzureOpenAiProvider.
 */
export interface AskStreamClient {
  streamAnswer(
    question: string,
    context: AiQueryContext,
    callbacks: AskStreamCallbacks,
  ): AskStreamSubscription;
}

const STEP_LABELS: Record<WaitingStepId, string> = {
  understand: "Understood your question",
  scan: "Checked Outlook and Teams",
  mask: "Masked personal details",
  rank: "Ranked tasks by priority",
  write: "Writing your answer",
};

const STATUS_LINES: Record<WaitingStepId, string> = {
  understand: "Understanding your question...",
  scan: "Scanning Outlook and Teams...",
  mask: "Masking personal details...",
  rank: "Ranking by priority...",
  write: "Writing your answer...",
};

function inferExpectedAnswerType(question: string): AskAnswerType {
  const q = question.trim().toLowerCase();
  if (q.includes("holding up") || q.includes("report") || q.includes("bottleneck") || q.includes("handoff")) {
    return "handoff";
  }
  if (q.includes("day look like") || q.includes("my day") || q.includes("calendar") || q.includes("schedule") || q.includes("today")) {
    return "timeline";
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
    return "taskList";
  }
  return "text";
}

function buildSteps(
  activeIndex: number,
  allDone: boolean,
  totalMessages: number,
  rankedTaskCount: number,
): WaitingStepState[] {
  const order: WaitingStepId[] = ["understand", "scan", "mask", "rank", "write"];
  return order.map((id, idx) => {
    let status: StepStatus = "pending";
    if (allDone || idx < activeIndex) {
      status = "done";
    } else if (idx === activeIndex) {
      status = "active";
    }

    let detail: string | undefined;
    if (id === "scan" && status === "done") {
      detail = `${totalMessages} messages`;
    } else if (id === "rank" && status === "done") {
      detail = `${rankedTaskCount} ${rankedTaskCount === 1 ? "task" : "tasks"}`;
    }

    return {
      id,
      label: STEP_LABELS[id],
      detail,
      status,
    };
  });
}

export class MockAskStreamClient implements AskStreamClient {
  private readonly provider: AiProvider;

  constructor(provider: AiProvider = activeAiProvider) {
    this.provider = provider;
  }

  streamAnswer(
    question: string,
    context: AiQueryContext,
    callbacks: AskStreamCallbacks,
  ): AskStreamSubscription {
    let cancelled = false;
    const timers: number[] = [];

    const registerTimer = (fn: () => void, ms: number) => {
      const id = window.setTimeout(() => {
        if (!cancelled) fn();
      }, ms);
      timers.push(id);
      return id;
    };

    const registerInterval = (fn: () => void, ms: number) => {
      const id = window.setInterval(() => {
        if (!cancelled) fn();
      }, ms);
      timers.push(id);
      return id;
    };

    const clearAll = () => {
      timers.forEach((id) => {
        window.clearTimeout(id);
        window.clearInterval(id);
      });
      timers.length = 0;
    };

    const normalized = question.trim().toLowerCase();
    const isErrorTrigger = normalized.includes("test error");
    const isSlowTrigger = normalized.includes("test slow");
    const expectedAnswerType = inferExpectedAnswerType(question);
    const outlookTargetCount = context.liveMailbox?.isLive
      ? context.liveMailbox.outlookCount
      : OUTLOOK_TOTAL_MESSAGES;
    const totalVisibleTasks =
      context.role === "Manager"
        ? Math.min(TOTAL_TASKS_FOUND, context.tasks.filter((t) => !t.dismissed).length || TOTAL_TASKS_FOUND)
        : Math.max(
            1,
            context.tasks.filter((t) => t.owner === context.staffUserName && !t.dismissed).length,
          );
    const totalMessages = outlookTargetCount + TEAMS_TOTAL_MESSAGES;

    const state: StreamProgressSnapshot = {
      statusLine: STATUS_LINES.understand,
      progressPercent: 8,
      steps: buildSteps(0, false, totalMessages, totalVisibleTasks),
      outlookCount: 0,
      teamsCount: 0,
      outlookDone: false,
      teamsDone: false,
      tasksFound: 0,
      maxTasksForPreview: totalVisibleTasks,
      expectedAnswerType,
      isSlow: false,
      slowMessage: null,
    };

    const emitProgress = () => {
      if (cancelled) return;
      callbacks.onProgress({
        ...state,
        steps: state.steps.map((s) => ({ ...s })),
      });
    };

    callbacks.onTypingStart();

    registerTimer(() => {
      if (cancelled) return;
      callbacks.onWaitingStart({
        ...state,
        steps: state.steps.map((s) => ({ ...s })),
      });

      const scale = isSlowTrigger ? 2.45 : 1;
      const tUnderstand = Math.round(STEP_TIMINGS_MS.understand * scale);
      const tScan = Math.round(STEP_TIMINGS_MS.scan * scale);
      const tMask = Math.round(STEP_TIMINGS_MS.mask * scale);
      const tRank = Math.round(STEP_TIMINGS_MS.rank * scale);
      const tWrite = Math.round(STEP_TIMINGS_MS.write * scale);

      // Slow notice after 8 seconds of waiting
      registerTimer(() => {
        state.isSlow = true;
        state.slowMessage = "Outlook is being slow, still trying...";
        emitProgress();

        // Gently creep progress forward without ever reversing
        registerInterval(() => {
          if (state.progressPercent < 96) {
            state.progressPercent = Math.min(96, state.progressPercent + 1);
            emitProgress();
          }
        }, 450);
      }, SLOW_THRESHOLD_MS);

      // Step 1 -> Step 2: Scan Outlook & Teams
      registerTimer(() => {
        state.statusLine = STATUS_LINES.scan;
        state.progressPercent = Math.max(state.progressPercent, 24);
        state.steps = buildSteps(1, false, totalMessages, totalVisibleTasks);
        emitProgress();

        if (isErrorTrigger) {
          registerTimer(() => {
            clearAll();
            callbacks.onError("Couldn't reach Outlook. Try again.");
          }, 950);
          return;
        }

        // Tick Outlook 0 -> outlookTargetCount and Teams 0 -> 5 + Tasks found 0 -> totalVisibleTasks
        const tickCount = Math.max(4, Math.min(9, outlookTargetCount || 5));
        const tickStepMs = Math.max(85, Math.floor((tScan - 120) / tickCount));
        for (let i = 1; i <= tickCount; i += 1) {
          registerTimer(() => {
            state.outlookCount = Math.min(
              outlookTargetCount,
              Math.round((i / tickCount) * outlookTargetCount),
            );
            state.teamsCount = Math.min(
              TEAMS_TOTAL_MESSAGES,
              Math.round((i / tickCount) * TEAMS_TOTAL_MESSAGES),
            );
            state.tasksFound = Math.min(
              totalVisibleTasks,
              Math.ceil((i / tickCount) * totalVisibleTasks),
            );
            state.progressPercent = Math.max(
              state.progressPercent,
              24 + Math.round((i / tickCount) * 30),
            );
            if (state.outlookCount >= outlookTargetCount) {
              state.outlookDone = true;
            }
            if (state.teamsCount >= TEAMS_TOTAL_MESSAGES) {
              state.teamsDone = true;
            }
            emitProgress();
          }, i * tickStepMs);
        }

        // Step 2 -> Step 3: Mask personal details
        registerTimer(() => {
          state.outlookCount = outlookTargetCount;
          state.teamsCount = TEAMS_TOTAL_MESSAGES;
          state.outlookDone = true;
          state.teamsDone = true;
          state.tasksFound = totalVisibleTasks;
          state.statusLine = STATUS_LINES.mask;
          state.progressPercent = Math.max(state.progressPercent, 62);
          state.steps = buildSteps(2, false, totalMessages, totalVisibleTasks);
          emitProgress();

          // Step 3 -> Step 4: Rank tasks by priority
          registerTimer(() => {
            state.statusLine = STATUS_LINES.rank;
            state.progressPercent = Math.max(state.progressPercent, 78);
            state.steps = buildSteps(3, false, totalMessages, totalVisibleTasks);
            emitProgress();

            // Step 4 -> Step 5: Writing your answer
            registerTimer(() => {
              state.statusLine = STATUS_LINES.write;
              state.progressPercent = Math.max(state.progressPercent, 90);
              state.steps = buildSteps(4, false, totalMessages, totalVisibleTasks);
              emitProgress();

              // Finish and deliver answer
              registerTimer(async () => {
                try {
                  const answer = await this.provider.answer(question, context);
                  if (cancelled) return;
                  state.progressPercent = 100;
                  state.steps = buildSteps(4, true, totalMessages, totalVisibleTasks);
                  emitProgress();
                  clearAll();
                  callbacks.onComplete(answer);
                } catch {
                  if (cancelled) return;
                  clearAll();
                  callbacks.onError("Couldn't reach Outlook. Try again.");
                }
              }, tWrite);
            }, tRank);
          }, tMask);
        }, tScan);
      }, tUnderstand);
    }, TYPING_DOTS_MS);

    return {
      stop: () => {
        if (cancelled) return;
        cancelled = true;
        clearAll();
        callbacks.onStopped();
      },
    };
  }
}

export const activeAskStreamClient: AskStreamClient = new MockAskStreamClient();
