export function PrePlanningPauseCard({ busy, error, onContinue, onCancel }: {
  busy: boolean; error?: string; onContinue: () => void; onCancel?: () => void;
}) {
  return <div className="analysis-pause-inline" aria-label="继续未完成的需求分析">
      {onCancel && (
        <button
          type="button"
          className="analysis-pause-cancel-button"
          disabled={busy}
          onClick={onCancel}
        >
          取消
        </button>
      )}
      <button
        type="button"
        className="analysis-pause-continue-button"
        disabled={busy}
        onClick={onContinue}
      >
        继续分析
      </button>
      {error && <span role="alert">{error}</span>}
  </div>;
}
