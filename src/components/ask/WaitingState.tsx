import { Check, Clock, Mail, MessageSquare, Shield, Square } from "lucide-react";
import type { StreamProgressSnapshot } from "../../mockStream";

interface WaitingStateProps {
  snapshot: StreamProgressSnapshot;
  ghostTaskTitles: string[];
  onStop: () => void;
}

export function WaitingState({
  snapshot,
  ghostTaskTitles,
  onStop,
}: WaitingStateProps) {
  const skeletonRows = Math.max(2, Math.min(4, snapshot.maxTasksForPreview || 3));

  return (
    <div className="ask-waiting-wrap" role="region" aria-label="Ask AI working">
      {/* Thinking header */}
      <div className="ask-waiting-head">
        <div className="ask-thinking-title">
          <span className="ask-sparkles-badge" aria-hidden="true">
            <svg
              width="16"
              height="16"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.9"
              strokeLinecap="round"
              strokeLinejoin="round"
              className="ask-sparkles-icon"
            >
              <path d="m12 3 1.2 3.8L17 8l-3.8 1.2L12 13l-1.2-3.8L7 8l3.8-1.2L12 3Z" />
              <path d="m6 14 .8 2.2L9 17l-2.2.8L6 20l-.8-2.2L3 17l2.2-.8L6 14Zm12-2 .7 2.3L21 15l-2.3.7L18 18l-.7-2.3L15 15l2.3-.7L18 12Z" />
            </svg>
          </span>
          <span
            key={snapshot.statusLine}
            className="ask-status-line"
            aria-live="polite"
            aria-atomic="true"
          >
            {snapshot.statusLine}
          </span>
        </div>
        <button
          type="button"
          className="btn secondary ask-stop-btn"
          onClick={onStop}
        >
          <Square size={12} fill="currentColor" aria-hidden="true" />
          Stop
        </button>
      </div>

      {/* Thin solid magenta progress bar above steps */}
      <div
        className={`ask-progress-track ${snapshot.isSlow ? "slow" : ""}`}
        role="progressbar"
        aria-valuenow={snapshot.progressPercent}
        aria-valuemin={0}
        aria-valuemax={100}
        aria-label="Progress"
      >
        <div
          className="ask-progress-fill"
          style={{ width: `${snapshot.progressPercent}%` }}
        />
      </div>

      {/* 5-step trail + live scanning counters */}
      <div className="ask-step-panel">
        <ol className="ask-step-trail">
          {snapshot.steps.map((step) => (
            <li key={step.id} className={`ask-step-item ${step.status}`}>
              <span className={`ask-step-marker ${step.status}`} aria-hidden="true">
                {step.status === "done" ? (
                  <Check size={12} strokeWidth={2.8} className="ask-check-pop" />
                ) : step.status === "active" ? (
                  <span className="ask-spinner-ring" />
                ) : (
                  <span className="ask-pending-dot" />
                )}
              </span>

              <span className="ask-step-text">
                {step.id === "mask" && (
                  <Shield size={13} className="ask-step-inline-icon" aria-hidden="true" />
                )}
                <span>{step.label}</span>
                {step.detail && <em className="ask-step-detail">({step.detail})</em>}
              </span>
            </li>
          ))}
        </ol>

        {/* Live scanning chips + tasks found counter (never aria-live) */}
        <div className="ask-scan-metrics" aria-hidden="true">
          <div className="ask-scan-chips">
            <div className={`ask-scan-chip ${snapshot.outlookDone ? "done" : "scanning"}`}>
              <span className="ask-chip-sweep" />
              <Mail size={12} />
              <span>Outlook</span>
              <strong>{snapshot.outlookCount}</strong>
              {snapshot.outlookDone && (
                <span className="ask-chip-done-check">
                  <Check size={10} strokeWidth={3} />
                </span>
              )}
            </div>

            <div className={`ask-scan-chip ${snapshot.teamsDone ? "done" : "scanning"}`}>
              <span className="ask-chip-sweep" />
              <MessageSquare size={12} />
              <span>Teams</span>
              <strong>{snapshot.teamsCount}</strong>
              {snapshot.teamsDone && (
                <span className="ask-chip-done-check">
                  <Check size={10} strokeWidth={3} />
                </span>
              )}
            </div>
          </div>

          <div className="ask-tasks-found">
            <span>Tasks found</span>
            <strong key={snapshot.tasksFound} className="ask-counter-bump">
              {snapshot.tasksFound}
            </strong>
          </div>
        </div>

        {snapshot.isSlow && snapshot.slowMessage && (
          <div className="ask-slow-notice" role="status">
            <Clock size={14} aria-hidden="true" />
            <span>{snapshot.slowMessage}</span>
          </div>
        )}
      </div>

      {/* Matched skeleton preview */}
      <div className="ask-skeleton-card" aria-hidden="true">
        {snapshot.expectedAnswerType === "handoff" ? (
          <div className="ask-skel-handoff">
            <div className="ask-skel-handoff-head" />
            <div className="ask-skel-handoff-nodes">
              <div className="ask-skel-node">
                <span className="ask-skel-circle" />
                <span className="ask-skel-line short" />
              </div>
              <div className="ask-skel-connector">
                <span className="ask-skel-connector-fill" />
              </div>
              <div className="ask-skel-node">
                <span className="ask-skel-circle" />
                <span className="ask-skel-line short" />
              </div>
              <div className="ask-skel-connector delay">
                <span className="ask-skel-connector-fill" />
              </div>
              <div className="ask-skel-node">
                <span className="ask-skel-circle active" />
                <span className="ask-skel-line short" />
              </div>
            </div>
          </div>
        ) : snapshot.expectedAnswerType === "timeline" ? (
          <div className="ask-skel-timeline">
            <div className="ask-skel-pinned" />
            <div className="ask-skel-timeline-list">
              <span className="ask-skel-vertical-line" />
              {[0, 1, 2, 3].map((idx) => (
                <div
                  key={idx}
                  className="ask-skel-meeting-block"
                  style={{ ["--skel-idx" as string]: idx }}
                >
                  <span className="ask-skel-time" />
                  <span className="ask-skel-block-bar" />
                </div>
              ))}
            </div>
          </div>
        ) : (
          <div className="ask-skel-task-list">
            {Array.from({ length: skeletonRows }).map((_, idx) => {
              const ghostText =
                idx < snapshot.tasksFound ? ghostTaskTitles[idx] : undefined;
              return (
                <div key={idx} className="ask-skel-task-row">
                  <span className="ask-skel-avatar" />
                  <div className="ask-skel-row-body">
                    {ghostText ? (
                      <span className="ask-skel-ghost-text">{ghostText}</span>
                    ) : (
                      <span className="ask-skel-line title" />
                    )}
                    <span className="ask-skel-line sub" />
                  </div>
                  <span className="ask-skel-pill" />
                </div>
              );
            })}
          </div>
        )}
      </div>
    </div>
  );
}
