import type { RankedTask } from "../../shared/followUpEngine";

export function TopPriorityHighlightCard({
  ranked,
  onOpenTask,
  onOpenTodayView,
  onOpenSource,
}: {
  ranked: RankedTask | null;
  onOpenTask: (taskId: number) => void;
  onOpenTodayView: () => void;
  onOpenSource?: (sourceEmailId: string, sourceQuote?: string) => void;
}) {
  if (!ranked) {
    return (
      <section className="card priority-hero-card">
        <div className="priority-hero-head">
          <span className="eyebrow navy">DAILY TOP PRIORITY</span>
          <strong>All caught up</strong>
        </div>
        <p>No open tasks require prioritization right now.</p>
      </section>
    );
  }

  const { task, breakdown } = ranked;
  const startLabel = breakdown.workBackwardsStartAt
    ? new Intl.DateTimeFormat("en-SG", {
        day: "numeric",
        month: "short",
        timeZone: "Asia/Singapore",
      }).format(new Date(breakdown.workBackwardsStartAt))
    : "Needs date";

  return (
    <section className="card priority-hero-card" aria-label="Daily top priority">
      <div className="priority-hero-head">
        <div>
          <span className="eyebrow navy">
            #1 TOP PRIORITY TODAY · SCORE {breakdown.totalScore}/105
          </span>
          <h2>{task.title}</h2>
          <p className="priority-meta">
            {task.engagement} · Owner: <b>{task.owner}</b> · Due: <b>{task.due}</b>{" "}
            · Effort: <b>{breakdown.effort}</b> (start by {startLabel})
          </p>
        </div>
        <div className="priority-hero-actions">
          {task.sourceEmailId && onOpenSource && (
            <button
              type="button"
              className="btn secondary"
              onClick={() => onOpenSource(task.sourceEmailId!, task.sourceQuote)}
            >
              Source email
            </button>
          )}
          <button
            type="button"
            className="btn secondary"
            onClick={onOpenTodayView}
          >
            Open Today view
          </button>
          <button
            type="button"
            className="btn primary"
            onClick={() => onOpenTask(task.id)}
          >
            Open task
          </button>
        </div>
      </div>

      <div className="priority-why-box">
        <b>Why this is #1 today:</b>
        <span>{breakdown.explanation}</span>
      </div>

      <div className="priority-factor-pills tabular-nums">
        <span>Deadline worked backwards: +{breakdown.deadlinePoints}</span>
        <span>Effort ({breakdown.effort}): +{breakdown.effortPoints}</span>
        <span>Urgency: +{breakdown.urgencyPoints}</span>
        <span>FCFS queue age: +{breakdown.fcfsPoints}</span>
      </div>
    </section>
  );
}

export function TodayRankedList({
  ranked,
  onOpenTask,
  onMarkUpdated,
  onOpenSource,
}: {
  ranked: RankedTask[];
  onOpenTask: (taskId: number) => void;
  onMarkUpdated?: (taskId: number) => void;
  onOpenSource?: (sourceEmailId: string, sourceQuote?: string) => void;
}) {
  const top = ranked[0] || null;

  return (
    <div className="today-priority-wrap">
      <TopPriorityHighlightCard
        ranked={top}
        onOpenTask={onOpenTask}
        onOpenTodayView={() => {
          if (top) onOpenTask(top.task.id);
        }}
        onOpenSource={onOpenSource}
      />

      <section className="card today-ranked-table">
        <div className="section-head">
          <div>
            <h2>Today&apos;s objective ranking</h2>
            <p>
              Ranked deterministically by deadline worked backwards, effort,
              urgency, and first-come-first-served queue order.
            </p>
          </div>
          <span className="pill-count tabular-nums">{ranked.length} open</span>
        </div>

        {ranked.length === 0 ? (
          <p className="muted-empty">No open tasks in your Today queue.</p>
        ) : (
          <div className="today-rank-list">
            {ranked.map(({ task, rank, breakdown }) => (
              <article
                key={task.id}
                className={`today-rank-row ${rank === 1 ? "is-top" : ""}`}
              >
                <div className="rank-badge tabular-nums">#{rank}</div>
                <div className="rank-main">
                  <div className="rank-title-line">
                    <button
                      type="button"
                      className="link strong-link"
                      onClick={() => onOpenTask(task.id)}
                    >
                      {task.title}
                    </button>
                    <span className="score-chip tabular-nums">
                      Score {breakdown.totalScore}
                    </span>
                    <span className="effort-chip">{breakdown.effort} effort</span>
                    {task.overdue && <span className="overdue-pill">Overdue</span>}
                  </div>
                  <p className="rank-sub">
                    {task.engagement} · Owner: {task.owner} · Due: {task.due} ·
                    Status: {task.status}
                  </p>
                  <p className="rank-why">
                    <b>Why:</b> {breakdown.explanation}
                  </p>
                </div>
                <div className="rank-row-actions">
                  {task.sourceEmailId && onOpenSource && (
                    <button
                      type="button"
                      className="btn ghost"
                      onClick={() =>
                        onOpenSource(task.sourceEmailId!, task.sourceQuote)
                      }
                    >
                      Source
                    </button>
                  )}
                  {onMarkUpdated && (
                    <button
                      type="button"
                      className="btn secondary"
                      onClick={() => onMarkUpdated(task.id)}
                    >
                      Check in
                    </button>
                  )}
                  <button
                    type="button"
                    className="btn primary"
                    onClick={() => onOpenTask(task.id)}
                  >
                    Open
                  </button>
                </div>
              </article>
            ))}
          </div>
        )}
      </section>
    </div>
  );
}
