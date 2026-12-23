import type { SourceEmailItem } from "../shared/workflowApiClient";

export function SourceEmailModal({
  email,
  highlightQuote,
  onClose,
  onOpenMailbox,
}: {
  email: SourceEmailItem | null;
  highlightQuote?: string;
  onClose: () => void;
  onOpenMailbox?: () => void;
}) {
  if (!email) return null;

  const quote = (highlightQuote || "").trim();
  const idx =
    quote && email.body
      ? email.body.toLowerCase().indexOf(quote.toLowerCase())
      : -1;

  return (
    <div className="modal-layer">
      <div className="modal-backdrop" onClick={onClose} />
      <section
        className="modal wide"
        role="dialog"
        aria-modal="true"
        aria-label={`Source message: ${email.subject}`}
      >
        <div className="modal-head">
          <h2>Source message · {email.subject}</h2>
          <button
            type="button"
            className="icon-btn"
            aria-label="Close source message"
            onClick={onClose}
          >
            ×
          </button>
        </div>
        <div className="modal-body">
          <div className="source-deep-meta">
            <span>
              <b>From:</b> {email.sender} ({email.address})
            </span>
            <span>
              <b>To:</b> {email.to}
            </span>
            <span>
              <b>Date:</b> {email.date}
            </span>
            <span>
              <b>ID:</b> {email.id}
            </span>
          </div>
          <div className="source-box">
            <span>EXTRACTED EVIDENCE HIGHLIGHTED</span>
            <pre className="source-pre-body">
              {idx >= 0 ? (
                <>
                  {email.body.slice(0, idx)}
                  <mark className="source-flash">
                    {email.body.slice(idx, idx + quote.length)}
                  </mark>
                  {email.body.slice(idx + quote.length)}
                </>
              ) : (
                <>
                  {email.body}
                  {quote ? (
                    <>
                      {"\n\n"}
                      <mark className="source-flash">Matched quote: {quote}</mark>
                    </>
                  ) : null}
                </>
              )}
            </pre>
          </div>
        </div>
        <div className="modal-actions">
          {onOpenMailbox && (
            <button
              type="button"
              className="btn secondary"
              onClick={() => {
                onClose();
                onOpenMailbox();
              }}
            >
              Open in Mailbox
            </button>
          )}
          <button type="button" className="btn primary" onClick={onClose}>
            Close
          </button>
        </div>
      </section>
    </div>
  );
}
