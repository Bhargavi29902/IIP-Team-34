import { useState } from "react";
import { ArrowRight, Check, Eye, EyeOff, HelpCircle, ShieldAlert, X } from "lucide-react";
import type { AskRole, HandoffChainData } from "../../mockData";
import { maskPersonalIdentifiers } from "../../mockData";

interface HandoffChainCardProps {
  handoff: HandoffChainData;
  role: AskRole;
  showFullPii: boolean;
  onToggleShowFullPii: () => void;
  onQuickReply: (label: string) => void;
  onAction: (action: string) => void;
  quickReplies?: string[];
}

export function HandoffChainCard({
  handoff,
  role,
  showFullPii,
  onToggleShowFullPii,
  onQuickReply,
  onAction,
  quickReplies = ["Remind Meera", "Show my calendar"],
}: HandoffChainCardProps) {
  const [showEvidence, setShowEvidence] = useState(false);
  const [confirmed, setConfirmed] = useState(false);
  const [dismissed, setDismissed] = useState(false);

  const maskedQuote = maskPersonalIdentifiers(handoff.evidenceQuote, showFullPii, role);
  const triggerIdx = maskedQuote.toLowerCase().indexOf(handoff.triggerPhrase.toLowerCase());

  if (dismissed) {
    return (
      <div className="card ask-result-card">
        <div className="ask-empty-rows">
          Handoff suggestion dismissed from active view.
        </div>
      </div>
    );
  }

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

        <div className="ask-handoff-body">
          <div className="ask-handoff-title-row">
            <strong>{handoff.title}</strong>
            <span className="badge amber">waiting 3 days</span>
          </div>

          <div className="ask-handoff-chain" role="list" aria-label="Report handoff chain">
            {handoff.nodes.map((node, index) => (
              <div key={node.id} className="ask-handoff-segment">
                <div
                  className={`ask-handoff-node ${node.isCurrentHolder ? "current" : ""}`}
                  role="listitem"
                >
                  <div className={`avatar ask-handoff-avatar ${node.isCurrentHolder ? "ringed" : ""}`}>
                    {node.initials}
                  </div>
                  <strong>{node.name}</strong>
                  <small>{node.role}</small>
                  <span className="ask-handoff-meta">
                    {node.waitingLabel ? (
                      <span className="badge red">{node.waitingLabel}</span>
                    ) : (
                      node.timestamp
                    )}
                  </span>
                  <span className="ask-handoff-email">
                    {maskPersonalIdentifiers(node.email, showFullPii, role)}
                  </span>
                </div>
                {index < handoff.nodes.length - 1 && (
                  <span className="ask-handoff-arrow" aria-hidden="true">
                    <ArrowRight size={16} />
                  </span>
                )}
              </div>
            ))}
          </div>

          <div className="ask-row-links">
            <button
              type="button"
              className="text-link ask-why-link"
              onClick={() => {
                setShowEvidence((prev) => !prev);
                onAction("Inspected source message for report handoff");
              }}
            >
              <HelpCircle size={12} aria-hidden="true" />
              Why was this suggested?
            </button>
          </div>

          {showEvidence && (
            <div className="ask-evidence-panel">
              <div className="ask-evidence-head">
                <span className="ask-evidence-label">
                  Source message · {handoff.source}
                </span>
                <span className="confidence-pill">{handoff.confidence}% confident</span>
              </div>
              <p className="ask-evidence-quote">
                {triggerIdx === -1 ? (
                  maskedQuote
                ) : (
                  <>
                    {maskedQuote.slice(0, triggerIdx)}
                    <mark className="ask-trigger-mark">
                      {maskedQuote.slice(triggerIdx, triggerIdx + handoff.triggerPhrase.length)}
                    </mark>
                    {maskedQuote.slice(triggerIdx + handoff.triggerPhrase.length)}
                  </>
                )}
              </p>
              <div className="ask-evidence-actions">
                <button
                  type="button"
                  className="btn primary ask-btn-sm"
                  disabled={confirmed}
                  onClick={() => {
                    setConfirmed(true);
                    onAction("Confirmed report handoff bottleneck");
                  }}
                >
                  <Check size={13} aria-hidden="true" />
                  {confirmed ? "Confirmed" : "Confirm"}
                </button>
                <button
                  type="button"
                  className="btn ghost ask-btn-sm ask-dismiss-btn"
                  onClick={() => {
                    setDismissed(true);
                    onAction("Dismissed handoff suggestion");
                  }}
                >
                  <X size={13} aria-hidden="true" />
                  Dismiss
                </button>
              </div>
            </div>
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
