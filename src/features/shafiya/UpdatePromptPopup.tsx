import type { UpdateReminderPrompt } from "../../shared/followUpEngine";

export function UpdatePromptPopup({
  reminder,
  cadenceDays,
  onMarkUpdated,
  onOpenTask,
  onSnooze,
  onDismiss,
}: {
  reminder: UpdateReminderPrompt;
  cadenceDays: number;
  onMarkUpdated: (reminder: UpdateReminderPrompt) => void;
  onOpenTask: (taskId: number) => void;
  onSnooze: (reminder: UpdateReminderPrompt) => void;
  onDismiss: (reminder: UpdateReminderPrompt) => void;
}) {
  return (
    <aside
      className="update-prompt-popup card"
      role="dialog"
      aria-modal="false"
      aria-label="In-dashboard task update prompt"
    >
      <div className="meeting-popup-head">
        <span className="meeting-popup-pill">
          {reminder.triggerType === "overdue"
            ? "Overdue nudge · In-app only"
            : `${cadenceDays}-day cadence · No email`}
        </span>
        <button
          type="button"
          className="icon-btn"
          aria-label="Dismiss update prompt"
          onClick={() => onDismiss(reminder)}
        >
          ×
        </button>
      </div>
      <div className="meeting-popup-body">
        <h3>Quick status check: {reminder.taskTitle}</h3>
        <p className="meeting-popup-meta">
          {reminder.engagement} · Owner: {reminder.owner}
        </p>
        <p className="meeting-popup-attendees">{reminder.reason}</p>
      </div>
      <div className="meeting-popup-actions">
        <button
          type="button"
          className="btn primary"
          onClick={() => onMarkUpdated(reminder)}
        >
          Mark updated
        </button>
        <button
          type="button"
          className="btn secondary"
          onClick={() => onOpenTask(reminder.taskId)}
        >
          Open task
        </button>
        <button
          type="button"
          className="btn ghost"
          onClick={() => onSnooze(reminder)}
        >
          Snooze {cadenceDays}d
        </button>
      </div>
    </aside>
  );
}
