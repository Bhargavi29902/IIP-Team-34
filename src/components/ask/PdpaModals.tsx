import { useState } from "react";
import { AlertTriangle, Check, Lock, Shield, Trash2, X } from "lucide-react";
import type { ActivityLogEntry } from "../../mockData";

interface ConsentDialogProps {
  onAccept: () => void;
  onDecline: () => void;
}

export function ConsentDialog({ onAccept, onDecline }: ConsentDialogProps) {
  return (
    <div className="modal-layer" role="dialog" aria-modal="true" aria-labelledby="pdpa-consent-title">
      <div className="modal-backdrop" />
      <div className="modal ask-consent-modal">
        <div className="modal-head">
          <div className="ask-modal-title-row">
            <Shield size={18} className="ask-magenta-icon" aria-hidden="true" />
            <h2 id="pdpa-consent-title">Consent and Purpose Notice</h2>
          </div>
        </div>
        <div className="modal-body">
          <p className="ask-consent-copy">
            FollowUp AI reads your Outlook and Teams messages to find tasks. It uses them only to suggest tasks and reminders. You can withdraw access any time.
          </p>
          <div className="ask-consent-note">
            <Lock size={14} aria-hidden="true" />
            <span>
              Demo uses hardcoded sample data only. Personal identifiers are masked by default and nothing is sent to external AI services.
            </span>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" className="btn secondary" onClick={onDecline}>
            Not now
          </button>
          <button type="button" className="btn primary" onClick={onAccept}>
            I understand
          </button>
        </div>
      </div>
    </div>
  );
}

interface PrivacyPanelProps {
  outlookConnected: boolean;
  onClose: () => void;
  onDisconnectAndDelete: () => void;
}

export function PrivacyPanel({
  outlookConnected,
  onClose,
  onDisconnectAndDelete,
}: PrivacyPanelProps) {
  const [confirmDisconnect, setConfirmDisconnect] = useState(false);

  return (
    <div className="modal-layer" role="dialog" aria-modal="true" aria-labelledby="privacy-panel-title">
      <div className="modal-backdrop" onClick={onClose} />
      <div className="modal wide ask-privacy-modal">
        <div className="modal-head">
          <div className="ask-modal-title-row">
            <Shield size={18} className="ask-magenta-icon" aria-hidden="true" />
            <h2 id="privacy-panel-title">Privacy and Data (PDPA Notice)</h2>
          </div>
          <button
            type="button"
            className="icon-btn"
            aria-label="Close privacy panel"
            onClick={onClose}
          >
            <X size={18} />
          </button>
        </div>

        <div className="modal-body ask-privacy-body">
          <div className="ask-privacy-grid">
            <section className="ask-privacy-section">
              <h3>What data is used</h3>
              <ul>
                <li>Message subject</li>
                <li>Sender name and work handle</li>
                <li>Message date</li>
                <li>Task text extracted for your verification</li>
              </ul>
            </section>

            <section className="ask-privacy-section">
              <h3>What is NOT used</h3>
              <ul>
                <li>Email or Teams file attachments</li>
                <li>Personal or private non-work messages</li>
                <li>Unrelated inbox folders</li>
              </ul>
            </section>
          </div>

          <div className="ask-privacy-meta">
            <div>
              <span className="ask-meta-label">Where it is processed</span>
              <strong>
                Azure, Southeast Asia region (Singapore){" "}
                <span className="badge amber">PLANNED setting</span>
              </strong>
              <small>Demo uses sample data locally in your browser — no live Azure calls.</small>
            </div>

            <div>
              <span className="ask-meta-label">Retention period</span>
              <strong>Sample retention: 90 days, then deleted</strong>
              <small>Prototype state lives only in memory for this session.</small>
            </div>

            <div>
              <span className="ask-meta-label">Who to contact</span>
              <strong>Data Protection Officer: [dpo-placeholder@firm-demo.example]</strong>
            </div>
          </div>

          <div className="ask-withdraw-box">
            <div>
              <strong>Withdraw consent & remove local data</strong>
              <p>
                Clears your Ask AI chat history and sets Outlook connection status to disconnected
                {outlookConnected ? " (currently connected)." : " (currently disconnected)."}
              </p>
            </div>

            {!confirmDisconnect ? (
              <button
                type="button"
                className="btn danger"
                onClick={() => setConfirmDisconnect(true)}
              >
                <Trash2 size={14} aria-hidden="true" />
                Disconnect Outlook and delete my data
              </button>
            ) : (
              <div className="ask-confirm-delete">
                <div className="ask-confirm-warning">
                  <AlertTriangle size={15} aria-hidden="true" />
                  <span>Confirm: clear chat messages and disconnect Outlook?</span>
                </div>
                <div className="ask-confirm-btns">
                  <button
                    type="button"
                    className="btn secondary ask-btn-sm"
                    onClick={() => setConfirmDisconnect(false)}
                  >
                    Cancel
                  </button>
                  <button
                    type="button"
                    className="btn danger ask-btn-sm"
                    onClick={() => {
                      onDisconnectAndDelete();
                      setConfirmDisconnect(false);
                    }}
                  >
                    <Check size={13} aria-hidden="true" />
                    Confirm disconnect & delete
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>

        <div className="modal-actions">
          <button type="button" className="btn primary" onClick={onClose}>
            Done
          </button>
        </div>
      </div>
    </div>
  );
}

interface ActivityLogDrawerProps {
  entries: ActivityLogEntry[];
  onClose: () => void;
}

export function ActivityLogDrawer({ entries, onClose }: ActivityLogDrawerProps) {
  return (
    <>
      <div className="scrim" onClick={onClose} />
      <aside className="drawer ask-activity-drawer" aria-label="Activity log">
        <div className="drawer-head">
          <span className="task-id">PDPA AUDIT TRAIL · CONTENT-FREE</span>
          <h2>Activity log</h2>
          <p className="ask-drawer-sub">
            Actions recorded in local React state. Message contents are never logged.
          </p>
          <button
            type="button"
            className="icon-btn"
            aria-label="Close activity log"
            onClick={onClose}
          >
            <X size={18} />
          </button>
        </div>

        <div className="drawer-body">
          <div className="audit-list">
            {entries.map((entry) => (
              <article key={entry.id}>
                <i aria-hidden="true" />
                <div>
                  <small>
                    {entry.time} · {entry.user}
                  </small>
                  <p>{entry.action}</p>
                </div>
              </article>
            ))}
          </div>
        </div>
      </aside>
    </>
  );
}
