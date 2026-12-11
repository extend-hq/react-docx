import * as React from "react";
import type {
  DocxProposal,
  DocxProposalSnapshot,
} from "@extend-ai/react-docx-agent";

export interface DocxProposalReviewRenderProps extends DocxProposalSnapshot {
  setSelected(index: number, selected: boolean): void;
  canAccept: boolean;
  accept(): void;
  reject(): void;
  error?: string;
}

export interface DocxProposalReviewProps {
  proposal: DocxProposal;
  readOnly?: boolean;
  renderReview?(review: DocxProposalReviewRenderProps): React.ReactNode;
}

export function DocxProposalReview(
  props: DocxProposalReviewProps
): React.ReactElement {
  const { proposal, readOnly, renderReview } = props;
  const snapshot = React.useSyncExternalStore(
    proposal.subscribe,
    proposal.getSnapshot,
    proposal.getSnapshot
  );
  const [failure, setFailure] = React.useState<{
    snapshot: DocxProposalSnapshot;
    message: string;
  }>();
  const { selected } = snapshot;
  const canAccept =
    !readOnly && snapshot.status === "open" && selected.length > 0;
  const review: DocxProposalReviewRenderProps = {
    ...snapshot,
    canAccept,
    error: failure?.snapshot === snapshot ? failure.message : undefined,
    setSelected: proposal.setSelected,
    accept() {
      if (!canAccept || proposal.getSnapshot() !== snapshot) return;
      const result = proposal.accept({
        only: selected,
        matchReview: true,
        origin: "user",
        label: "Accept proposed edits",
      });
      if (!result.ok)
        setFailure({
          snapshot: proposal.getSnapshot(),
          message: result.error.message,
        });
    },
    reject() {
      proposal.discard();
    },
  };
  if (renderReview) return <>{renderReview(review)}</>;
  if (snapshot.status !== "open")
    return (
      <span role="status">
        {snapshot.status === "accepted"
          ? `Accepted ${snapshot.acceptedIndices.length} of ${snapshot.edits.length} edits`
          : "Edits rejected"}
      </span>
    );
  return (
    <section aria-label="Proposed edits">
      <ul>
        {snapshot.edits.map((edit, index) => (
          <li key={index}>
            <label>
              <input
                type="checkbox"
                checked={selected.includes(index)}
                onChange={(e) => review.setSelected(index, e.target.checked)}
              />{" "}
              {edit.label}
            </label>
            {edit.context && <div>{edit.context}</div>}
            {edit.before !== undefined && (
              <div>
                <del>{edit.before}</del>
              </div>
            )}
            {edit.after !== undefined && (
              <div>
                <ins>{edit.after}</ins>
              </div>
            )}
          </li>
        ))}
      </ul>
      {review.error && <p role="alert">{review.error}</p>}
      <button type="button" onClick={review.reject}>
        Reject all
      </button>
      <button type="button" disabled={!canAccept} onClick={review.accept}>
        {selected.length === snapshot.edits.length
          ? "Accept all"
          : "Accept selected and reject the rest"}
      </button>
    </section>
  );
}
