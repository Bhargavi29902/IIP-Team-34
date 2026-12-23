import { useEffect, useMemo, useState } from "react";
import type {
  AuthorityRole,
  EffortLevel,
  FeedbackLogEntry,
  ReviewSuggestionRecord,
} from "../../shared/followUpEngine";
import {
  fetchAuthorizedReviewQueue,
  runSampleExtractionOnServer,
  submitReviewDecision,
} from "../shared/workflowApiClient";

export function LiveReviewQueue({
  role,
  actorName,
  ownedEngagements,
  actorTeams,
  importedItems,
  onSyncReviewCount,
  onTaskCreated,
  onOpenSource,
  onViewTask,
  onCompletedReview,
  toast,
}: {
  role: AuthorityRole;
  actorName: string;
  ownedEngagements: string[];
  actorTeams: string[];
  importedItems: Array<{
    id: string;
    sender: string;
    subject: string;
    title: string;
    body: string;
    risk: "Safe" | "Suspicious" | "Likely phishing";
    importedAt: string;
  }>;
  onSyncReviewCount: (count: number) => void;
  onTaskCreated: (task: {
    id: number;
    title: string;
    owner: string;
    deadline: string;
    priority: string;
    effort: EffortLevel;
    project: string;
    sourceEmailId: string;
    sourceQuote: string;
  }) => void;
  onOpenSource: (sourceEmailId: string, sourceQuote?: string) => void;
  onViewTask: (taskId: number) => void;
  onCompletedReview: () => void;
  toast: (message: string, action?: () => void, actionLabel?: string) => void;
}) {
  const [loading, setLoading] = useState(true);
  const [extracting, setExtracting] = useState(false);
  const [submitting, setSubmitting] = useState(false);
  const [tab, setTab] = useState<"queue" | "feedback">("queue");
  const [filter, setFilter] = useState<"All" | "Task" | "Unclear">("All");
  const [suggestions, setSuggestions] = useState<ReviewSuggestionRecord[]>([]);
  const [feedbackLog, setFeedbackLog] = useState<FeedbackLogEntry[]>([]);
  const [selectedId, setSelectedId] = useState<string>("");

  const [editing, setEditing] = useState(false);
  const [draftTitle, setDraftTitle] = useState("");
  const [draftOwner, setDraftOwner] = useState("");
  const [draftDeadline, setDraftDeadline] = useState("");
  const [draftPriority, setDraftPriority] = useState("Medium");
  const [draftEffort, setDraftEffort] = useState<EffortLevel>("Medium");
  const [draftEngagement, setDraftEngagement] = useState("Needs selection");

  const [dismissOpen, setDismissOpen] = useState(false);
  const [dismissReason, setDismissReason] = useState("");
  const [errorMsg, setErrorMsg] = useState("");

  const loadQueue = async () => {
    setLoading(true);
    try {
      const data = await fetchAuthorizedReviewQueue({
        role,
        actor: actorName,
        ownedEngagements,
        actorTeams,
      });
      setSuggestions(data.pending);
      setFeedbackLog(data.feedbackLog);
      onSyncReviewCount(data.pending.length);
      if (data.pending.length > 0) {
        setSelectedId((prev) =>
          data.pending.some((s) => s.id === prev) ? prev : data.pending[0].id,
        );
      } else {
        setSelectedId("");
      }
    } catch {
      setErrorMsg("Unable to load review queue from backend.");
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    void loadQueue();
  }, [role, actorName, ownedEngagements.join("|")]);

  // Forward imported/mailbox items through backend extraction when present
  useEffect(() => {
    if (!importedItems.length) return;
    void runSampleExtractionOnServer(
      importedItems.map((it) => ({
        id: it.id,
        sender: it.sender,
        subject: it.subject,
        body: it.body,
        risk: it.risk,
      })),
    ).then((res) => {
      if (res && res.addedCount > 0) {
        void loadQueue();
      }
    });
  }, [importedItems.length]);

  const filtered = useMemo(() => {
    if (filter === "All") return suggestions;
    return suggestions.filter((s) => s.label === filter);
  }, [suggestions, filter]);

  const activeItem =
    filtered.find((s) => s.id === selectedId) || filtered[0] || null;
  const activeIdx = activeItem
    ? filtered.findIndex((s) => s.id === activeItem.id)
    : -1;

  useEffect(() => {
    if (!activeItem) return;
    setDraftTitle(activeItem.title);
    setDraftOwner(activeItem.owner);
    setDraftDeadline(activeItem.deadline);
    setDraftPriority(activeItem.priority);
    setDraftEffort(activeItem.effort);
    setDraftEngagement(
      ownedEngagements.includes(activeItem.engagement) ||
        role === "Director / Associate Director"
        ? activeItem.engagement
        : "Needs selection",
    );
    setEditing(false);
    setDismissOpen(false);
    setDismissReason("");
    setErrorMsg("");
  }, [activeItem?.id]);

  const handleRunSampleExtraction = async () => {
    setExtracting(true);
    setErrorMsg("");
    const sampleBatch = [
      {
        id: `sample-live-${Date.now()}`,
        sender: "Mei Chen",
        address: "mei.chen@cla-demo.com",
        subject: "Client A tax computation sign-off",
        body: "Hi Priya, please prepare the Client A tax computation review summary by 19 Nov 2026, 4:00 PM SGT and route to Jamie Tan for verification.",
        risk: "Safe" as const,
      },
    ];
    const res = await runSampleExtractionOnServer(sampleBatch);
    setExtracting(false);
    if (!res) {
      toast("Extraction service unavailable");
      return;
    }
    await loadQueue();
    toast(
      res.addedCount > 0
        ? `Extracted ${res.addedCount} new suggestion into ${role} review queue`
        : "Sample emails already extracted",
    );
  };

  const handleDecision = async (decision: "confirm" | "edit" | "dismiss") => {
    if (!activeItem || submitting) return;
    setErrorMsg("");
    setSubmitting(true);

    const isEdited =
      draftTitle.trim() !== activeItem.title ||
      draftOwner.trim() !== activeItem.owner ||
      draftDeadline.trim() !== activeItem.deadline ||
      draftPriority.trim() !== activeItem.priority ||
      draftEffort !== activeItem.effort ||
      draftEngagement !== activeItem.engagement;

    const finalDecision =
      decision === "dismiss" ? "dismiss" : isEdited ? "edit" : "confirm";

    try {
      const result = await submitReviewDecision(activeItem.id, {
        decision: finalDecision,
        actor: actorName,
        role,
        edits:
          finalDecision === "dismiss"
            ? undefined
            : {
                title: draftTitle,
                owner: draftOwner,
                deadline: draftDeadline,
                priority: draftPriority,
                effort: draftEffort,
                engagement: draftEngagement,
              },
        reason: finalDecision === "dismiss" ? dismissReason : undefined,
      });

      if (!result.ok) {
        setErrorMsg(result.error || "Unable to save decision.");
        setSubmitting(false);
        return;
      }

      if (result.createdTask) {
        const ct = result.createdTask;
        onTaskCreated({
          id: ct.id,
          title: ct.title,
          owner: ct.owner,
          deadline: ct.due,
          priority: ct.priority,
          effort: (ct.effort as EffortLevel) || draftEffort,
          project: ct.engagement,
          sourceEmailId: activeItem.sourceEmailId,
          sourceQuote: activeItem.sourceQuote,
        });
        onCompletedReview();
        toast(
          finalDecision === "edit"
            ? "Edited & approved — added to Today's priority queue"
            : "Confirmed — added to Today's priority queue",
          () => onViewTask(ct.id),
          "Open task",
        );
      } else {
        toast("Suggestion dismissed and logged in feedback log");
      }

      await loadQueue();
    } catch {
      setErrorMsg("Network error while saving review decision.");
    } finally {
      setSubmitting(false);
    }
  };

  const availableEngagements =
    role === "Director / Associate Director"
      ? Array.from(
          new Set([
            ...ownedEngagements,
            "Client A · FY25 Audit",
            "Client B · Statutory Audit",
            "Project Alpha",
            "Client C · Tax",
          ]),
        )
      : ownedEngagements;

  return (
    <div className="live-review-wrap">
      <div className="page-head">
        <div>
          <h1>Review queue</h1>
          <p>
            Authority-scoped AI review ({role} · {actorName}). Confirm, edit, or
            dismiss extracted tasks before they enter Today&apos;s priority
            dashboard.
          </p>
        </div>
        <div className="head-actions">
          <button
            type="button"
            className="btn secondary"
            disabled={extracting}
            onClick={() => void handleRunSampleExtraction()}
          >
            {extracting ? "Extracting..." : "Run sample email extraction"}
          </button>
        </div>
      </div>

      <div className="view-tabs">
        <button
          type="button"
          className={tab === "queue" ? "active" : ""}
          onClick={() => setTab("queue")}
        >
          Pending review ({suggestions.length})
        </button>
        <button
          type="button"
          className={tab === "feedback" ? "active" : ""}
          onClick={() => setTab("feedback")}
        >
          Feedback log ({feedbackLog.length})
        </button>
      </div>

      {tab === "feedback" ? (
        <section className="card feedback-log-card">
          <div className="section-head">
            <div>
              <h2>Human feedback & override log</h2>
              <p>
                Every confirm, edit override, and dismiss decision is stored with
                its source message link.
              </p>
            </div>
          </div>
          {feedbackLog.length === 0 ? (
            <p className="muted-empty">
              No decisions logged yet. Confirm, edit, or dismiss a suggestion to
              record feedback.
            </p>
          ) : (
            <div className="feedback-list">
              {feedbackLog.map((entry) => (
                <article key={entry.id} className="feedback-row">
                  <div className="feedback-row-top">
                    <span className={`decision-pill ${entry.decision}`}>
                      {entry.decision === "confirm"
                        ? "Confirmed"
                        : entry.decision === "edit"
                          ? "Edited & Approved"
                          : "Dismissed"}
                    </span>
                    <b>{entry.humanFinal?.title || entry.aiSuggested.title}</b>
                    <small>
                      {entry.actor} ({entry.role}) · {entry.at}
                    </small>
                  </div>
                  {entry.decision === "edit" && entry.humanFinal && (
                    <p className="feedback-diff">
                      AI suggested: “{entry.aiSuggested.title}” (
                      {entry.aiSuggested.owner}, {entry.aiSuggested.deadline}) →
                      Human saved: “{entry.humanFinal.title}” (
                      {entry.humanFinal.owner}, {entry.humanFinal.deadline},{" "}
                      {entry.humanFinal.engagement})
                    </p>
                  )}
                  {entry.reason && (
                    <p className="feedback-diff">
                      <b>Dismiss reason:</b> {entry.reason}
                    </p>
                  )}
                  <div className="feedback-links">
                    <button
                      type="button"
                      className="link"
                      onClick={() =>
                        onOpenSource(entry.sourceEmailId, entry.sourceQuote)
                      }
                    >
                      Source message: {entry.sourceSubject}
                    </button>
                    {entry.createdTaskId && (
                      <button
                        type="button"
                        className="link"
                        onClick={() => onViewTask(entry.createdTaskId!)}
                      >
                        Open created task #{entry.createdTaskId}
                      </button>
                    )}
                  </div>
                </article>
              ))}
            </div>
          )}
        </section>
      ) : loading ? (
        <section className="card restricted-state">
          <p>Loading authority-scoped review queue…</p>
        </section>
      ) : !activeItem ? (
        <section className="card restricted-state">
          <h2>You&apos;re all caught up</h2>
          <p>
            No pending AI suggestions for {actorName} ({role}). Run sample email
            extraction or import new emails to test the pipeline.
          </p>
          <button
            type="button"
            className="btn primary"
            onClick={() => void handleRunSampleExtraction()}
          >
            Run sample email extraction
          </button>
        </section>
      ) : (
        <section className="card simple-review-card">
          <div className="inbox-tabs simplified-filters">
            {(["All", "Task", "Unclear"] as const).map((f) => (
              <button
                key={f}
                type="button"
                className={filter === f ? "active" : ""}
                onClick={() => setFilter(f)}
              >
                {f === "Unclear" ? "Needs check" : f}
              </button>
            ))}
          </div>

          <div className="simple-review-head">
            <div>
              <span className="eyebrow navy">
                SUGGESTION {activeIdx + 1} OF {filtered.length} ·{" "}
                {activeItem.confidence}% CONFIDENCE
              </span>
              <h2>AI extracted this task. Confirm or override?</h2>
              <p>
                From {activeItem.sourceSender} · {activeItem.sourceSubject} ·{" "}
                {activeItem.sourceDate}
              </p>
            </div>
            <div className="review-stepper">
              <button
                type="button"
                className="icon-btn"
                aria-label="Previous suggestion"
                disabled={filtered.length <= 1}
                onClick={() => {
                  const prev =
                    (activeIdx - 1 + filtered.length) % filtered.length;
                  setSelectedId(filtered[prev].id);
                }}
              >
                ‹
              </button>
              <button
                type="button"
                className="icon-btn"
                aria-label="Next suggestion"
                disabled={filtered.length <= 1}
                onClick={() => {
                  const next = (activeIdx + 1) % filtered.length;
                  setSelectedId(filtered[next].id);
                }}
              >
                ›
              </button>
            </div>
          </div>

          {activeItem.risk === "Likely phishing" && (
            <div className="inline-warning danger">
              <span>
                Likely phishing detected. Task creation is blocked—dismiss this
                suggestion with a reason.
              </span>
            </div>
          )}

          <div className="review-core-fields">
            <label>
              Task
              <input
                value={draftTitle}
                readOnly={!editing}
                onChange={(e) => setDraftTitle(e.target.value)}
              />
            </label>
            <label>
              Owner
              <select
                value={draftOwner}
                disabled={!editing}
                onChange={(e) => setDraftOwner(e.target.value)}
              >
                <option value={activeItem.owner}>{activeItem.owner}</option>
                <option value="Priya Nair">Priya Nair</option>
                <option value="Jamie Tan">Jamie Tan</option>
                <option value="Mei Chen">Mei Chen</option>
                <option value="Arjun Rao">Arjun Rao</option>
                <option value="Sofia Lee">Sofia Lee</option>
              </select>
            </label>
            <label>
              Deadline
              <input
                value={draftDeadline}
                readOnly={!editing}
                onChange={(e) => setDraftDeadline(e.target.value)}
              />
            </label>
            <label>
              Effort
              <select
                value={draftEffort}
                disabled={!editing}
                onChange={(e) => setDraftEffort(e.target.value as EffortLevel)}
              >
                <option value="Low">Low (0.5d buffer)</option>
                <option value="Medium">Medium (1.5d buffer)</option>
                <option value="High">High (3d buffer)</option>
              </select>
            </label>
            <label>
              Priority
              <select
                value={draftPriority}
                disabled={!editing}
                onChange={(e) => setDraftPriority(e.target.value)}
              >
                <option value="High">High</option>
                <option value="Medium">Medium</option>
                <option value="Low">Low</option>
                <option value="Unclear">Unclear</option>
              </select>
            </label>
            <label>
              Engagement (authorised only)
              <select
                value={draftEngagement}
                onChange={(e) => setDraftEngagement(e.target.value)}
              >
                <option value="Needs selection">Select engagement…</option>
                {availableEngagements.map((eng) => (
                  <option key={eng} value={eng}>
                    {eng}
                  </option>
                ))}
              </select>
            </label>
          </div>

          <div className="source-box compact-source">
            <span>
              SOURCE QUOTE · {activeItem.sourceSender} ({activeItem.sourceDate})
            </span>
            <p className="full-email-record">
              <mark className="source-flash">“{activeItem.sourceQuote}”</mark>
            </p>
            <div className="source-links">
              <button
                type="button"
                className="link"
                onClick={() =>
                  onOpenSource(activeItem.sourceEmailId, activeItem.sourceQuote)
                }
              >
                Deep-link to full source message ({activeItem.sourceEmailId})
              </button>
            </div>
          </div>

          {errorMsg && <p className="field-error">{errorMsg}</p>}

          {dismissOpen && (
            <div className="dismiss-box card">
              <label>
                Dismissal reason (required, min 5 characters)
                <textarea
                  value={dismissReason}
                  onChange={(e) => setDismissReason(e.target.value)}
                  placeholder="Why should this AI suggestion be dismissed?"
                />
              </label>
              <div className="simple-review-actions">
                <button
                  type="button"
                  className="btn secondary"
                  onClick={() => setDismissOpen(false)}
                >
                  Cancel
                </button>
                <button
                  type="button"
                  className="btn danger"
                  disabled={submitting || dismissReason.trim().length < 5}
                  onClick={() => void handleDecision("dismiss")}
                >
                  Confirm dismiss
                </button>
              </div>
            </div>
          )}

          <div className="simple-review-actions">
            <button
              type="button"
              className="btn secondary"
              onClick={() => setEditing((v) => !v)}
            >
              {editing ? "Done editing" : "Edit / override"}
            </button>
            <button
              type="button"
              className="btn secondary"
              onClick={() => setDismissOpen((v) => !v)}
            >
              Dismiss
            </button>
            <button
              type="button"
              className="btn primary"
              disabled={
                submitting ||
                activeItem.risk === "Likely phishing" ||
                draftEngagement === "Needs selection"
              }
              onClick={() => void handleDecision(editing ? "edit" : "confirm")}
            >
              {editing ? "Save override & approve" : "Confirm & add to Today"}
            </button>
          </div>
        </section>
      )}
    </div>
  );
}
