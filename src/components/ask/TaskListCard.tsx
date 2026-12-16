import { useState } from "react";
import { Check, Eye, EyeOff, HelpCircle, Pencil, ShieldAlert, X } from "lucide-react";
import type { AskRole, AskTask } from "../../mockData";
import { getInitials, maskPersonalIdentifiers } from "../../mockData";

interface TaskListCardProps {
  tasks: AskTask[];
  role: AskRole;
  showFullPii: boolean;
  onToggleShowFullPii: () => void;
  onConfirmTask: (taskId: string) => void;
  onEditTask: (taskId: string, updates: { title: string; owner: AskTask["owner"]; dueDate: string }) => void;
  onDismissTask: (taskId: string) => void;
  onQuickReply: (label: string) => void;
  onInspectEvidence: (task: AskTask) => void;
  quickReplies?: string[];
}

function renderHighlightedQuote(quote: string, triggerPhrase: string) {
  if (!triggerPhrase) return quote;
  const idx = quote.toLowerCase().indexOf(triggerPhrase.toLowerCase());
  if (idx === -1) return quote;
  const before = quote.slice(0, idx);
  const match = quote.slice(idx, idx + triggerPhrase.length);
  const after = quote.slice(idx + triggerPhrase.length);
  return (
    <>
      {before}
      <mark className="ask-trigger-mark">{match}</mark>
      {after}
    </>
  );
}

export function TaskListCard({
  tasks,
  role,
  showFullPii,
  onToggleShowFullPii,
  onConfirmTask,
  onEditTask,
  onDismissTask,
  onQuickReply,
  onInspectEvidence,
  quickReplies = ["Remind Priya", "Mark done", "Show my calendar"],
}: TaskListCardProps) {
  const [expandedId, setExpandedId] = useState<string | null>(tasks[0]?.id ?? null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editTitle, setEditTitle] = useState("");
  const [editOwner, setEditOwner] = useState<AskTask["owner"]>("Priya");
  const [editDueDate, setEditDueDate] = useState("");

  const startEdit = (task: AskTask) => {
    setExpandedId(task.id);
    setEditingId(task.id);
    setEditTitle(task.title);
    setEditOwner(task.owner);
    setEditDueDate(task.dueDate);
  };

  const saveEdit = (taskId: string) => {
    if (!editTitle.trim()) return;
    onEditTask(taskId, {
      title: editTitle.trim(),
      owner: editOwner,
      dueDate: editDueDate.trim() || "Today",
    });
    setEditingId(null);
  };

  const toggleExpand = (task: AskTask) => {
    const next = expandedId === task.id ? null : task.id;
    setExpandedId(next);
    if (next) {
      onInspectEvidence(task);
    }
  };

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

        <div className="ask-task-list">
          {tasks.length === 0 ? (
            <div className="ask-empty-rows">
              All visible tasks for your role have been dismissed.
            </div>
          ) : (
            tasks.map((task, idx) => {
              const isExpanded = expandedId === task.id;
              const isEditing = editingId === task.id;
              const maskedQuote = maskPersonalIdentifiers(task.sourceQuote, showFullPii, role);

              return (
                <div
                  key={task.id}
                  className={`ask-task-item ${task.confirmed ? "is-confirmed" : ""}`}
                  style={{ ["--row-idx" as string]: idx }}
                >
                  <div className="ask-task-row-main">
                    <button
                      type="button"
                      className="ask-task-row-trigger"
                      onClick={() => toggleExpand(task)}
                      aria-expanded={isExpanded}
                    >
                      <span className="avatar small ask-row-avatar" aria-hidden="true">
                        {getInitials(task.owner)}
                      </span>
                      <span className="ask-row-content">
                        <strong className="ask-row-title">{task.title}</strong>
                        <small className="ask-row-sub">
                          {task.owner} · from {task.source}
                          {task.confirmed && (
                            <span className="ask-confirmed-tag"> · Confirmed</span>
                          )}
                          {task.edited && !task.confirmed && (
                            <span className="ask-edited-tag"> · Edited</span>
                          )}
                        </small>
                      </span>
                      <span className={`badge ${task.dueTone} ask-due-pill`}>
                        {task.dueDate}
                      </span>
                    </button>

                    <div className="ask-row-links">
                      <button
                        type="button"
                        className="text-link ask-why-link"
                        onClick={() => {
                          setExpandedId(task.id);
                          onInspectEvidence(task);
                        }}
                      >
                        <HelpCircle size={12} aria-hidden="true" />
                        Why was this suggested?
                      </button>
                      <button
                        type="button"
                        className="text-link ask-inline-edit-link"
                        onClick={() => startEdit(task)}
                      >
                        <Pencil size={12} aria-hidden="true" />
                        Edit
                      </button>
                    </div>
                  </div>

                  {isExpanded && (
                    <div className="ask-evidence-panel">
                      <div className="ask-evidence-head">
                        <span className="ask-evidence-label">Source message</span>
                        <span className="confidence-pill">
                          {task.confidence}% confident
                        </span>
                      </div>

                      <p className="ask-evidence-quote">
                        {renderHighlightedQuote(maskedQuote, task.triggerPhrase)}
                      </p>

                      {isEditing ? (
                        <div className="ask-inline-editor">
                          <label>
                            <span>Task title</span>
                            <input
                              type="text"
                              value={editTitle}
                              onChange={(e) => setEditTitle(e.target.value)}
                            />
                          </label>
                          <div className="ask-editor-grid">
                            <label>
                              <span>Owner</span>
                              <select
                                value={editOwner}
                                onChange={(e) => setEditOwner(e.target.value)}
                              >
                                {!["Priya", "Rahul", "Meera", "Arun"].includes(editOwner) && (
                                  <option value={editOwner}>{editOwner}</option>
                                )}
                                <option value="Priya">Priya</option>
                                <option value="Rahul">Rahul</option>
                                <option value="Meera">Meera</option>
                                <option value="Arun">Arun</option>
                              </select>
                            </label>
                            <label>
                              <span>Due label</span>
                              <input
                                type="text"
                                value={editDueDate}
                                onChange={(e) => setEditDueDate(e.target.value)}
                              />
                            </label>
                          </div>
                          <div className="ask-evidence-actions">
                            <button
                              type="button"
                              className="btn primary ask-btn-sm"
                              onClick={() => saveEdit(task.id)}
                            >
                              Save changes
                            </button>
                            <button
                              type="button"
                              className="btn secondary ask-btn-sm"
                              onClick={() => setEditingId(null)}
                            >
                              Cancel
                            </button>
                          </div>
                        </div>
                      ) : (
                        <div className="ask-evidence-actions">
                          <button
                            type="button"
                            className="btn primary ask-btn-sm"
                            onClick={() => onConfirmTask(task.id)}
                            disabled={task.confirmed}
                          >
                            <Check size={13} aria-hidden="true" />
                            {task.confirmed ? "Confirmed" : "Confirm"}
                          </button>
                          <button
                            type="button"
                            className="btn secondary ask-btn-sm"
                            onClick={() => startEdit(task)}
                          >
                            <Pencil size={13} aria-hidden="true" />
                            Edit
                          </button>
                          <button
                            type="button"
                            className="btn ghost ask-btn-sm ask-dismiss-btn"
                            onClick={() => onDismissTask(task.id)}
                          >
                            <X size={13} aria-hidden="true" />
                            Dismiss
                          </button>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              );
            })
          )}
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
