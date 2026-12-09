import { useState } from "react";
import { Calendar, Check, Eye, EyeOff, HelpCircle, Pin, ShieldAlert, X } from "lucide-react";
import type { AskRole, AskTask, TodayMeeting } from "../../mockData";
import { maskPersonalIdentifiers } from "../../mockData";

interface TimelineCardProps {
  meetings: TodayMeeting[];
  tasks: AskTask[];
  topPriorityTask?: AskTask;
  whyFirst?: string;
  role: AskRole;
  showFullPii: boolean;
  onToggleShowFullPii: () => void;
  onConfirmTask: (taskId: string) => void;
  onDismissTask: (taskId: string) => void;
  onQuickReply: (label: string) => void;
  onInspectEvidence: (task: AskTask) => void;
  quickReplies?: string[];
}

export function TimelineCard({
  meetings,
  tasks,
  topPriorityTask,
  whyFirst,
  role,
  showFullPii,
  onToggleShowFullPii,
  onConfirmTask,
  onDismissTask,
  onQuickReply,
  onInspectEvidence,
  quickReplies = ["Remind Priya", "What's overdue on the Acme audit?"],
}: TimelineCardProps) {
  const [expandedTaskId, setExpandedTaskId] = useState<string | null>(null);

  return (
    <div className="ask-answer-block">
      <div className="card ask-result-card">
        <div className="ask-card-head">
          <div className="ask-verify-pill">
            <ShieldAlert size={13} aria-hidden="true" />
            <span>AI suggestion, please verify</span>
          </div>

          {role === "Manager" && (
            <button
              type="button"
              className="ask-mask-toggle"
              onClick={onToggleShowFullPii}
            >
              {showFullPii ? <EyeOff size={13} aria-hidden="true" /> : <Eye size={13} aria-hidden="true" />}
              <span>{showFullPii ? "Hide full" : "Show full"}</span>
            </button>
          )}
        </div>

        <div className="ask-timeline-body">
          {topPriorityTask && (
            <div className="ask-top-priority-pin">
              <div className="ask-pin-badge">
                <Pin size={12} aria-hidden="true" />
                <span>Top priority pinned</span>
              </div>
              <div className="ask-pin-main">
                <div>
                  <strong>{topPriorityTask.title}</strong>
                  <p className="ask-why-first">
                    <b>Why this is first:</b> {whyFirst}
                  </p>
                </div>
                <span className={`badge ${topPriorityTask.dueTone}`}>
                  {topPriorityTask.dueDate}
                </span>
              </div>
            </div>
          )}

          <div className="ask-day-schedule">
            {meetings.map((meeting, idx) => {
              const slottedTask = tasks[idx];
              const isExpanded = slottedTask && expandedTaskId === slottedTask.id;

              return (
                <div key={meeting.id} className="ask-timeline-slot">
                  <div className="ask-meeting-row">
                    <span className="ask-meeting-time">{meeting.time}</span>
                    <span className="ask-timeline-dot meeting" aria-hidden="true" />
                    <div className="ask-meeting-detail">
                      <div className="ask-meeting-title">
                        <Calendar size={13} aria-hidden="true" />
                        <strong>{meeting.title}</strong>
                      </div>
                      <small>
                        {meeting.time} – {meeting.endTime} · {meeting.location} ·{" "}
                        {maskPersonalIdentifiers(meeting.organizer, showFullPii, role)}
                      </small>
                    </div>
                  </div>

                  {slottedTask && (
                    <div className="ask-slotted-task">
                      <span className="ask-meeting-time muted">Open slot</span>
                      <span className="ask-timeline-dot task" aria-hidden="true" />
                      <div className="ask-slotted-task-card">
                        <div className="ask-slotted-top">
                          <div>
                            <strong>{slottedTask.title}</strong>
                            <small>
                              {slottedTask.owner} · from {slottedTask.source}
                              {slottedTask.confirmed && (
                                <span className="ask-confirmed-tag"> · Confirmed</span>
                              )}
                            </small>
                          </div>
                          <span className={`badge ${slottedTask.dueTone}`}>
                            {slottedTask.dueDate}
                          </span>
                        </div>

                        <div className="ask-row-links">
                          <button
                            type="button"
                            className="text-link ask-why-link"
                            onClick={() => {
                              const next = isExpanded ? null : slottedTask.id;
                              setExpandedTaskId(next);
                              if (next) onInspectEvidence(slottedTask);
                            }}
                          >
                            <HelpCircle size={12} aria-hidden="true" />
                            Why was this suggested?
                          </button>
                        </div>

                        {isExpanded && (
                          <div className="ask-evidence-panel">
                            <div className="ask-evidence-head">
                              <span className="ask-evidence-label">Source message</span>
                              <span className="confidence-pill">
                                {slottedTask.confidence}% confident
                              </span>
                            </div>
                            <p className="ask-evidence-quote">
                              {maskPersonalIdentifiers(slottedTask.sourceQuote, showFullPii, role)}
                            </p>
                            <div className="ask-evidence-actions">
                              <button
                                type="button"
                                className="btn primary ask-btn-sm"
                                disabled={slottedTask.confirmed}
                                onClick={() => onConfirmTask(slottedTask.id)}
                              >
                                <Check size={13} aria-hidden="true" />
                                {slottedTask.confirmed ? "Confirmed" : "Confirm"}
                              </button>
                              <button
                                type="button"
                                className="btn ghost ask-btn-sm ask-dismiss-btn"
                                onClick={() => onDismissTask(slottedTask.id)}
                              >
                                <X size={13} aria-hidden="true" />
                                Dismiss
                              </button>
                            </div>
                          </div>
                        )}
                      </div>
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {quickReplies.length > 0 && (
        <div className="ask-quick-replies">
          {quickReplies.map((chip) => (
            <button
              key={chip}
              type="button"
              className="ask-chip-btn"
              onClick={() => onQuickReply(chip)}
            >
              {chip}
            </button>
          ))}
        </div>
      )}
    </div>
  );
}
