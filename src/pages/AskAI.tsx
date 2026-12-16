import { type FormEvent, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertCircle,
  ClipboardList,
  Lock,
  RefreshCw,
  Send,
  Shield,
} from "lucide-react";
import type { AskAnswer } from "../components/ask/aiProvider";
import { HandoffChainCard } from "../components/ask/HandoffChainCard";
import {
  ActivityLogDrawer,
  ConsentDialog,
  PrivacyPanel,
} from "../components/ask/PdpaModals";
import { TaskListCard } from "../components/ask/TaskListCard";
import { TimelineCard } from "../components/ask/TimelineCard";
import { WaitingState } from "../components/ask/WaitingState";
import {
  type AskTask,
  type ActivityLogEntry,
  type AskRole,
  type EntraMockUser,
  type TodayMeeting,
  ENTRA_MOCK_USERS,
  INITIAL_ACTIVITY_LOG,
  INITIAL_ASK_TASKS,
  SUGGESTION_CHIPS,
  filterTasksByRole,
} from "../mockData";
import {
  type AskStreamSubscription,
  type StreamProgressSnapshot,
  activeAskStreamClient,
} from "../mockStream";
import {
  fetchLiveOutlookCalendar,
  fetchLiveOutlookMessagesWithStatus,
  startOutlookOAuthPopup,
  type OutlookAuthorizedUser,
} from "../components/ask/outlookOAuthClient";
import {
  PRIYA_DEFAULT_MAILBOX_USER,
  mapLiveOutlookEventsToMeetings,
  mapLiveOutlookMessagesToAskTasks,
} from "../components/ask/liveMailboxMapper";

interface AskAIProps {
  outlookConnected: boolean;
  outlookUser?: OutlookAuthorizedUser | null;
  accountUser?: OutlookAuthorizedUser | null;
  appRole?: string;
  oauthError?: string | null;
  onClearOAuthError?: () => void;
  onDisconnectOutlook: () => void;
  toast?: (message: string) => void;
}

type ChatMessage =
  | { id: string; kind: "user"; text: string }
  | { id: string; kind: "typing" }
  | { id: string; kind: "stopped" }
  | { id: string; kind: "error"; message: string; retryQuestion: string }
  | { id: string; kind: "answer"; answer: AskAnswer; createdAt: number };

type ConsentState = "pending" | "accepted" | "declined";

function formatNowShort(): string {
  return new Intl.DateTimeFormat("en-SG", {
    hour: "2-digit",
    minute: "2-digit",
    timeZone: "Asia/Singapore",
  }).format(new Date());
}

export function AskAI({
  outlookConnected,
  outlookUser = null,
  accountUser = null,
  appRole,
  oauthError = null,
  onClearOAuthError,
  onDisconnectOutlook,
  toast,
}: AskAIProps) {
  const [role, setRole] = useState<AskRole>(
    appRole === "Staff" ? "Staff" : "Manager",
  );
  const [entraUser, setEntraUser] = useState<EntraMockUser | null>(null);
  const [oauthNotice, setOauthNotice] = useState<{
    kind: "info" | "warning" | "error";
    text: string;
    redirectUri?: string;
  } | null>(null);
  const [consentState, setConsentState] = useState<ConsentState>("pending");
  const [showFullPii, setShowFullPii] = useState(false);

  const [tasks, setTasks] = useState<AskTask[]>(INITIAL_ASK_TASKS);
  const [liveMeetings, setLiveMeetings] = useState<TodayMeeting[] | undefined>(undefined);
  const [liveMailCount, setLiveMailCount] = useState<number>(0);
  const [isLiveMailboxLoaded, setIsLiveMailboxLoaded] = useState(false);
  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [input, setInput] = useState("");
  const [waitingSnapshot, setWaitingSnapshot] =
    useState<StreamProgressSnapshot | null>(null);
  const [isStreaming, setIsStreaming] = useState(false);

  const [privacyOpen, setPrivacyOpen] = useState(false);
  const [activityOpen, setActivityOpen] = useState(false);
  const [activityLog, setActivityLog] = useState<ActivityLogEntry[]>(
    INITIAL_ACTIVITY_LOG,
  );

  const activeStreamRef = useRef<AskStreamSubscription | null>(null);
  const bottomRef = useRef<HTMLDivElement | null>(null);
  const inputRef = useRef<HTMLInputElement | null>(null);

  const effectiveUser =
    outlookUser || accountUser || PRIYA_DEFAULT_MAILBOX_USER;
  const effectiveFirstName =
    effectiveUser.name.trim().split(/\s+/)[0] || "Priya";

  useEffect(() => {
    if (appRole === "Staff") {
      setRole("Staff");
      setShowFullPii(false);
    } else if (appRole) {
      setRole("Manager");
    }
  }, [appRole]);

  const activeUserLabel = useMemo(() => {
    if (outlookConnected && outlookUser) {
      return `${outlookUser.name} (${role})`;
    }
    if (accountUser) {
      return `${accountUser.name} (${role})`;
    }
    if (entraUser) {
      return `${entraUser.name} (${entraUser.role})`;
    }
    return `${PRIYA_DEFAULT_MAILBOX_USER.name} (${role})`;
  }, [accountUser, entraUser, outlookConnected, outlookUser, role]);

  const staffOwnerKey = isLiveMailboxLoaded ? effectiveFirstName : "Priya";

  const roleTasks = useMemo(
    () => filterTasksByRole(tasks, role, staffOwnerKey),
    [tasks, role, staffOwnerKey],
  );

  const ghostTaskTitles = useMemo(
    () => roleTasks.filter((t) => !t.dismissed).map((t) => t.title),
    [roleTasks],
  );

  useEffect(() => {
    return () => {
      activeStreamRef.current?.stop();
    };
  }, []);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth", block: "end" });
  }, [messages.length, waitingSnapshot?.statusLine]);

  useEffect(() => {
    let cancelled = false;
    if (!outlookConnected) {
      setIsLiveMailboxLoaded(false);
      setLiveMailCount(0);
      setLiveMeetings(undefined);
      setTasks(INITIAL_ASK_TASKS);
      return;
    }

    setOauthNotice(null);
    void Promise.all([
      fetchLiveOutlookMessagesWithStatus(),
      fetchLiveOutlookCalendar(),
    ]).then(([msgResult, calEvents]) => {
      if (cancelled) return;
      if (!msgResult.unauthorized && msgResult.messages.length > 0) {
        const mappedTasks = mapLiveOutlookMessagesToAskTasks(
          msgResult.messages,
          outlookUser,
        );
        if (mappedTasks.length > 0) {
          setTasks(mappedTasks);
        }
        setLiveMailCount(msgResult.messages.length);
        setIsLiveMailboxLoaded(true);
      } else {
        setIsLiveMailboxLoaded(false);
        setLiveMailCount(0);
      }
      if (calEvents.length > 0) {
        setLiveMeetings(mapLiveOutlookEventsToMeetings(calEvents));
      } else {
        setLiveMeetings(undefined);
      }
    });

    return () => {
      cancelled = true;
    };
  }, [outlookConnected, outlookUser]);

  useEffect(() => {
    if (oauthError) {
      setOauthNotice({
        kind: "error",
        text:
          oauthError === "server_error"
            ? "Microsoft returned server_error on /common. Try retrying with Personal Outlook (/consumers) below."
            : oauthError,
      });
    }
  }, [oauthError]);

  const appendLog = (action: string, userOverride?: string) => {
    setActivityLog((prev) => [
      {
        id: `act-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        time: formatNowShort(),
        user: userOverride ?? activeUserLabel,
        action,
      },
      ...prev,
    ]);
  };

  const handleRoleSwitch = (nextRole: AskRole) => {
    setRole(nextRole);
    if (nextRole === "Staff") {
      setShowFullPii(false);
    }
    if (entraUser) {
      setEntraUser(ENTRA_MOCK_USERS[nextRole]);
    }
    appendLog(`Switched role view to ${nextRole}`);
  };

  const handleEntraSignIn = async (authority?: "common" | "consumers") => {
    onClearOAuthError?.();
    setOauthNotice({
      kind: "info",
      text: "Opening Microsoft Outlook authorization...",
    });
    const result = await startOutlookOAuthPopup(authority);
    if (result.status === "opened") {
      setOauthNotice({
        kind: "info",
        text: "Finish signing in and authorizing Outlook in the Microsoft popup window.",
      });
      appendLog(
        authority === "consumers"
          ? "Opened Personal Microsoft Outlook OAuth popup (/consumers)"
          : "Opened Microsoft Outlook OAuth authorization popup",
      );
      return;
    }
    if (result.status === "not_configured") {
      setOauthNotice({
        kind: "warning",
        text: "Set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in AI Studio Secrets, and add this Redirect URI in Microsoft Entra ID:",
        redirectUri: result.redirectUri || `${window.location.origin}/auth/callback`,
      });
      return;
    }
    setOauthNotice({
      kind: "error",
      text: result.message || "Unable to open Outlook authorization.",
    });
  };

  const handleToggleShowFull = () => {
    if (role !== "Manager") return;
    setShowFullPii((prev) => {
      const next = !prev;
      appendLog(
        next
          ? "Viewed full personal identifiers"
          : "Restored PDPA default masking",
      );
      return next;
    });
  };

  const handleSendQuestion = (rawQuestion: string) => {
    const question = rawQuestion.trim();
    if (!question || consentState !== "accepted" || isStreaming) return;

    const shortLabel =
      question.length > 48 ? `${question.slice(0, 48)}...` : question;
    appendLog(`Asked: ${shortLabel}`);

    setInput("");
    setIsStreaming(true);
    setWaitingSnapshot(null);

    const userMsgId = `u-${Date.now()}`;
    const typingId = `t-${Date.now()}`;

    setMessages((prev) => [
      ...prev,
      { id: userMsgId, kind: "user", text: question },
      { id: typingId, kind: "typing" },
    ]);

    const subscription = activeAskStreamClient.streamAnswer(
      question,
      {
        role,
        staffUserName: staffOwnerKey,
        tasks,
        meetings: liveMeetings,
        liveMailbox: isLiveMailboxLoaded
          ? {
              isLive: true,
              outlookCount: liveMailCount,
              userEmail: effectiveUser.email,
              userName: effectiveUser.name,
            }
          : undefined,
      },
      {
        onTypingStart: () => {
          // Typing bubble is already inserted
        },
        onWaitingStart: (initial) => {
          setMessages((prev) => prev.filter((m) => m.id !== typingId));
          setWaitingSnapshot(initial);
        },
        onProgress: (snapshot) => {
          setWaitingSnapshot(snapshot);
        },
        onComplete: (answer) => {
          activeStreamRef.current = null;
          setIsStreaming(false);
          setWaitingSnapshot(null);
          setMessages((prev) => [
            ...prev.filter((m) => m.id !== typingId),
            {
              id: `a-${Date.now()}`,
              kind: "answer",
              answer,
              createdAt: Date.now(),
            },
          ]);
        },
        onError: (errMsg) => {
          activeStreamRef.current = null;
          setIsStreaming(false);
          setWaitingSnapshot(null);
          setMessages((prev) => [
            ...prev.filter((m) => m.id !== typingId),
            {
              id: `e-${Date.now()}`,
              kind: "error",
              message: errMsg,
              retryQuestion: question,
            },
          ]);
        },
        onStopped: () => {
          activeStreamRef.current = null;
          setIsStreaming(false);
          setWaitingSnapshot(null);
          setMessages((prev) => [
            ...prev.filter((m) => m.id !== typingId),
            { id: `s-${Date.now()}`, kind: "stopped" },
          ]);
        },
      },
    );

    activeStreamRef.current = subscription;
  };

  const handleStop = () => {
    activeStreamRef.current?.stop();
  };

  const handleSubmit = (e: FormEvent) => {
    e.preventDefault();
    handleSendQuestion(input);
  };

  const handleConfirmTask = (taskId: string) => {
    const target = tasks.find((t) => t.id === taskId);
    setTasks((prev) =>
      prev.map((t) =>
        t.id === taskId ? { ...t, confirmed: true, status: "Confirmed" } : t,
      ),
    );
    if (target) {
      appendLog(`Confirmed task (${target.owner})`);
      toast?.("Task confirmed");
    }
  };

  const handleEditTask = (
    taskId: string,
    updates: { title: string; owner: AskTask["owner"]; dueDate: string },
  ) => {
    setTasks((prev) =>
      prev.map((t) =>
        t.id === taskId
          ? {
              ...t,
              title: updates.title,
              owner: updates.owner,
              dueDate: updates.dueDate,
              edited: true,
            }
          : t,
      ),
    );
    appendLog(`Edited task details (${updates.owner})`);
    toast?.("Task updated");
  };

  const handleDismissTask = (taskId: string) => {
    const target = tasks.find((t) => t.id === taskId);
    setTasks((prev) =>
      prev.map((t) =>
        t.id === taskId ? { ...t, dismissed: true, status: "Dismissed" } : t,
      ),
    );
    if (target) {
      appendLog(`Dismissed AI suggestion (${target.owner})`);
      toast?.("Suggestion dismissed");
    }
  };

  const handleQuickReply = (chip: string) => {
    if (
      chip === "Show my calendar" ||
      chip === "What's overdue on the Acme audit?" ||
      chip === "What's in Priya's Outlook inbox?"
    ) {
      handleSendQuestion(chip);
      return;
    }

    if (chip === "Mark done") {
      const target = roleTasks.find((t) => !t.dismissed && t.status !== "Done");
      if (target) {
        setTasks((prev) =>
          prev.map((t) =>
            t.id === target.id ? { ...t, confirmed: true, status: "Done" } : t,
          ),
        );
        appendLog(`Marked task done (${target.owner})`);
        toast?.(`Marked "${target.title}" done`);
      }
      return;
    }

    appendLog(`Action: ${chip}`);
    toast?.(`${chip} queued (sample demo)`);
  };

  const handleInspectEvidence = (task: AskTask) => {
    appendLog(`Viewed source message evidence (${task.source})`);
  };

  const handleDisconnectAndDelete = () => {
    activeStreamRef.current?.stop();
    setMessages([]);
    setWaitingSnapshot(null);
    setShowFullPii(false);
    setPrivacyOpen(false);
    onDisconnectOutlook();
    appendLog("Disconnected Outlook and cleared Ask AI chat data");
    toast?.("Outlook disconnected and chat data cleared");
  };

  // Sync rendered task cards with latest confirmed/edited/dismissed task state
  const resolveLiveTasks = (answerTasks?: AskTask[]): AskTask[] => {
    if (!answerTasks) return [];
    const byId = new Map(tasks.map((t) => [t.id, t]));
    return answerTasks
      .map((item) => byId.get(item.id) ?? item)
      .filter(
        (t) => !t.dismissed && (role === "Manager" || t.owner === staffOwnerKey),
      );
  };

  const chatDisabled = consentState !== "accepted";

  return (
    <div className="ask-page">
      {/* Page header + role/Entra/PDPA bar */}
      <div className="page-head ask-page-head">
        <div>
          <div className="title-line">
            <h1>Ask AI</h1>
            <span className="badge">
              {isLiveMailboxLoaded
                ? `Live Outlook · ${effectiveUser.email}`
                : `${effectiveFirstName}'s mailbox · ${effectiveUser.email}`}
            </span>
          </div>
          <p>
            {isLiveMailboxLoaded
              ? `Reading live Outlook messages for ${effectiveUser.name}. Results appear as verifiable cards.`
              : `Ask about ${effectiveFirstName}'s Outlook inbox, overdue tasks, report bottlenecks, or schedule. Results appear as verifiable cards.`}
          </p>
        </div>

        <div className="ask-toolbar">
          <div className="ask-role-switch" role="group" aria-label="Role view switch">
            <button
              type="button"
              className={role === "Manager" ? "active" : ""}
              onClick={() => handleRoleSwitch("Manager")}
            >
              Manager
            </button>
            <button
              type="button"
              className={role === "Staff" ? "active" : ""}
              onClick={() => handleRoleSwitch("Staff")}
            >
              Staff
            </button>
          </div>

          <button
            type="button"
            className="btn secondary ask-entra-btn"
            onClick={() => void handleEntraSignIn()}
          >
            <span className="ms-grid" aria-hidden="true">
              <i />
              <i />
              <i />
              <i />
            </span>
            <span>
              {outlookConnected && outlookUser
                ? `${outlookUser.name} (${outlookUser.email})`
                : entraUser
                  ? `${entraUser.name} (${entraUser.role})`
                  : "Authorize in Outlook"}
            </span>
          </button>

          <button
            type="button"
            className="btn secondary ask-util-btn"
            onClick={() => setActivityOpen(true)}
          >
            <ClipboardList size={15} aria-hidden="true" />
            <span>Activity log</span>
            <em className="ask-log-count">{activityLog.length}</em>
          </button>

          <button
            type="button"
            className="btn secondary ask-util-btn"
            onClick={() => setPrivacyOpen(true)}
          >
            <Shield size={15} aria-hidden="true" />
            <span>Privacy and data</span>
          </button>
        </div>
      </div>

      {oauthNotice && (
        <div
          className={`banner ${oauthNotice.kind === "error" ? "error-banner" : oauthNotice.kind === "warning" ? "warning" : "info"}`}
          role="status"
          style={{ marginBottom: 0 }}
        >
          <AlertCircle size={16} aria-hidden="true" />
          <div>
            <span>
              {oauthNotice.text}
              {oauthNotice.redirectUri && (
                <>
                  {" "}
                  <code>{oauthNotice.redirectUri}</code>
                </>
              )}
            </span>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            {oauthNotice.kind === "error" && (
              <button
                type="button"
                className="text-link"
                onClick={() => void handleEntraSignIn("consumers")}
              >
                Try Personal Outlook
              </button>
            )}
            <button
              type="button"
              className="text-link"
              onClick={() => {
                setOauthNotice(null);
                onClearOAuthError?.();
              }}
            >
              Dismiss
            </button>
          </div>
        </div>
      )}

      {/* Main Chat Card */}
      <section className="card ask-chat-shell" aria-label="Ask AI chat">
        <div className="ask-chat-scroll">
          {consentState === "declined" ? (
            <div className="ask-disabled-state">
              <div className="state-icon">
                <Lock size={24} />
              </div>
              <h2>Ask AI is paused</h2>
              <p>
                You chose <strong>Not now</strong> on the consent notice. FollowUp AI will not read sample Outlook or Teams messages until you review and accept the notice.
              </p>
              <button
                type="button"
                className="btn primary"
                onClick={() => setConsentState("pending")}
              >
                Review privacy notice
              </button>
            </div>
          ) : messages.length === 0 && !waitingSnapshot ? (
            <div className="ask-empty-state">
              <div className="ask-empty-badge">
                <Shield size={15} aria-hidden="true" />
                <span>
                  {role === "Manager"
                    ? "Manager view · team tasks shown · personal details masked by default"
                    : "Staff view · showing Priya's tasks only · full identifiers hidden"}
                </span>
              </div>
              <h2>
                {isLiveMailboxLoaded
                  ? `Ask about ${outlookUser?.name || "Priya"}'s live Outlook emails or schedule`
                  : "Ask about Priya's Outlook emails, tasks, or schedule"}
              </h2>
              <p>
                Pick a suggestion below or type your own question. Type <code>test error</code> to preview the Outlook connection error state, or <code>test slow</code> to preview the 8-second slow notice.
              </p>
            </div>
          ) : (
            <div className="ask-thread">
              {messages.map((msg) => {
                if (msg.kind === "user") {
                  return (
                    <div key={msg.id} className="ask-msg-row user">
                      <div className="ask-user-bubble">{msg.text}</div>
                    </div>
                  );
                }

                if (msg.kind === "typing") {
                  return (
                    <div key={msg.id} className="ask-msg-row assistant">
                      <div className="ask-typing-bubble" aria-label="Preparing response">
                        <span />
                        <span />
                        <span />
                      </div>
                    </div>
                  );
                }

                if (msg.kind === "stopped") {
                  return (
                    <div key={msg.id} className="ask-msg-row assistant">
                      <div className="ask-stopped-bubble">
                        Stopped. Ask again anytime.
                      </div>
                    </div>
                  );
                }

                if (msg.kind === "error") {
                  return (
                    <div key={msg.id} className="ask-msg-row assistant">
                      <div className="ask-error-card" role="alert">
                        <div className="ask-error-row">
                          <AlertCircle size={18} aria-hidden="true" />
                          <span>{msg.message}</span>
                        </div>
                        <button
                          type="button"
                          className="ask-chip-btn ask-retry-chip"
                          onClick={() => handleSendQuestion(msg.retryQuestion)}
                        >
                          <RefreshCw size={12} aria-hidden="true" />
                          Retry
                        </button>
                      </div>
                    </div>
                  );
                }

                const { answer } = msg;
                const liveTasks = resolveLiveTasks(answer.tasks);

                return (
                  <div key={msg.id} className="ask-msg-row assistant ask-answer-enter">
                    <p className="ask-answer-summary">{answer.summary}</p>

                    {answer.type === "taskList" && (
                      <TaskListCard
                        tasks={liveTasks}
                        role={role}
                        showFullPii={showFullPii}
                        onToggleShowFullPii={handleToggleShowFull}
                        onConfirmTask={handleConfirmTask}
                        onEditTask={handleEditTask}
                        onDismissTask={handleDismissTask}
                        onQuickReply={handleQuickReply}
                        onInspectEvidence={handleInspectEvidence}
                        quickReplies={answer.quickReplies}
                      />
                    )}

                    {answer.type === "handoff" && answer.handoff && (
                      <HandoffChainCard
                        handoff={answer.handoff}
                        role={role}
                        showFullPii={showFullPii}
                        onToggleShowFullPii={handleToggleShowFull}
                        onQuickReply={handleQuickReply}
                        onAction={(action) => {
                          appendLog(action);
                          toast?.(action);
                        }}
                        quickReplies={answer.quickReplies}
                      />
                    )}

                    {answer.type === "timeline" && answer.meetings && (
                      <TimelineCard
                        meetings={answer.meetings}
                        tasks={liveTasks}
                        topPriorityTask={liveTasks[0] ?? answer.topPriorityTask}
                        whyFirst={answer.whyFirst}
                        role={role}
                        showFullPii={showFullPii}
                        onToggleShowFullPii={handleToggleShowFull}
                        onConfirmTask={handleConfirmTask}
                        onDismissTask={handleDismissTask}
                        onQuickReply={handleQuickReply}
                        onInspectEvidence={handleInspectEvidence}
                        quickReplies={answer.quickReplies}
                      />
                    )}

                    {answer.type === "text" && answer.suggestions && (
                      <div className="ask-quick-replies">
                        {answer.suggestions.map((suggestion) => (
                          <button
                            key={suggestion}
                            type="button"
                            className="ask-chip-btn"
                            onClick={() => handleSendQuestion(suggestion)}
                          >
                            {suggestion}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>
                );
              })}

              {waitingSnapshot && (
                <div className="ask-msg-row assistant">
                  <WaitingState
                    snapshot={waitingSnapshot}
                    ghostTaskTitles={ghostTaskTitles}
                    onStop={handleStop}
                  />
                </div>
              )}

              <div ref={bottomRef} />
            </div>
          )}
        </div>

        {/* Bottom Suggestion Chips + Input Bar */}
        <div className="ask-composer-area">
          <div className="ask-suggestion-row" aria-label="Suggested questions">
            {SUGGESTION_CHIPS.map((chip) => (
              <button
                key={chip}
                type="button"
                className="ask-chip-btn"
                disabled={chatDisabled || isStreaming}
                onClick={() => handleSendQuestion(chip)}
              >
                {chip}
              </button>
            ))}
          </div>

          <form className="ask-input-bar" onSubmit={handleSubmit}>
            <input
              ref={inputRef}
              type="text"
              placeholder="Ask about your tasks"
              value={input}
              onChange={(e) => setInput(e.target.value)}
              disabled={chatDisabled || isStreaming}
              aria-label="Ask about your tasks"
            />
            <button
              type="submit"
              className="btn primary ask-send-btn"
              disabled={chatDisabled || isStreaming || !input.trim()}
              aria-label="Send question"
            >
              <Send size={16} aria-hidden="true" />
            </button>
          </form>
        </div>
      </section>

      {/* Privacy footer */}
      <footer className="ask-privacy-footer">
        <span>
          {isLiveMailboxLoaded ? "Live Outlook mailbox" : "Sample data demo"} · Planned processing: Azure, Southeast Asia region (Singapore) · Retention: 90 days
        </span>
        <button
          type="button"
          className="text-link"
          onClick={() => setPrivacyOpen(true)}
        >
          Privacy and data
        </button>
      </footer>

      {/* First-use Consent & Purpose dialog */}
      {consentState === "pending" && (
        <ConsentDialog
          onAccept={() => {
            setConsentState("accepted");
            appendLog("Accepted PDPA consent and purpose notice");
            window.setTimeout(() => inputRef.current?.focus(), 60);
          }}
          onDecline={() => {
            setConsentState("declined");
            appendLog("Deferred PDPA consent notice (Not now)");
          }}
        />
      )}

      {/* Privacy and data panel */}
      {privacyOpen && (
        <PrivacyPanel
          outlookConnected={outlookConnected}
          onClose={() => setPrivacyOpen(false)}
          onDisconnectAndDelete={handleDisconnectAndDelete}
        />
      )}

      {/* Activity log drawer */}
      {activityOpen && (
        <ActivityLogDrawer
          entries={activityLog}
          onClose={() => setActivityOpen(false)}
        />
      )}
    </div>
  );
}
