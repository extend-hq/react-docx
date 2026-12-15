import {
  DocxProposalReview,
  type DocxProposalReviewRenderProps,
} from "@extend-ai/react-docx";
import type { DocxProposal } from "@extend-ai/react-docx/agent";
import { Button } from "@/components/ui/button";
import { Checkbox } from "@/components/ui/checkbox";

function renderReview(review: DocxProposalReviewRenderProps, requiresAcceptance?: boolean) {
  const total = review.edits.length;
  const all = review.selected.length === total;
  return (
    <section
      aria-label="Proposed edits"
      className="min-w-0 overflow-hidden rounded-lg border bg-background text-[13px]"
    >
      <h3 className="border-b px-3 py-2 font-medium">
        {total === 1 ? "Proposed edit" : `${total} proposed edits`}
      </h3>
      {requiresAcceptance && (
        <p className="px-3 pt-2 text-xs text-muted-foreground">
          Accept the edits you want to include before downloading this document.
        </p>
      )}
      <ul className="max-h-72 divide-y overflow-y-auto overscroll-contain">
        {review.edits.map((edit, index) => (
          <li className="flex items-start gap-2 px-3 py-2" key={index}>
            {total > 1 && (
              <Checkbox
                aria-label={`Include edit ${index + 1}: ${edit.label}`}
                checked={review.selected.includes(index)}
                className="mt-0.5"
                onCheckedChange={(checked) =>
                  review.setSelected(index, checked)
                }
              />
            )}
            <div className="min-w-0 flex-1">
              <div className="text-xs font-medium text-muted-foreground">
                {edit.label}
              </div>
              {edit.context && (
                <div className="mt-1 whitespace-pre-wrap wrap-anywhere text-muted-foreground">{edit.context}</div>
              )}
              {edit.before !== undefined && edit.before !== "" && (
                <del className="mt-1 block whitespace-pre-wrap wrap-anywhere border-s-2 border-destructive/40 ps-2 text-muted-foreground decoration-destructive/60">
                  {edit.before}
                </del>
              )}
              {edit.after !== undefined && edit.after !== "" && (
                <ins className="mt-1 block whitespace-pre-wrap wrap-anywhere border-s-2 border-success/55 ps-2 text-foreground no-underline">
                  {edit.after}
                </ins>
              )}
            </div>
          </li>
        ))}
      </ul>
      {review.error && (
        <p
          className="border-t px-3 py-2 text-xs text-destructive-foreground"
          role="alert"
        >
          {review.error}
        </p>
      )}
      <div className="flex flex-wrap items-center justify-end gap-1.5 border-t px-2.5 py-2">
        {!all && review.selected.length > 0 && (
          <p className="w-full text-xs text-muted-foreground">
            Unchecked edits will be rejected.
          </p>
        )}
        <Button size="xs" variant="ghost" onClick={review.reject}>
          {total === 1 ? "Reject" : "Reject all"}
        </Button>
        <Button size="xs" disabled={!review.canAccept} onClick={review.accept}>
          {total === 1
            ? "Accept"
            : all
            ? "Accept all"
            : `Accept selected (${review.selected.length})`}
        </Button>
      </div>
    </section>
  );
}

export function ProposalCard({
  proposal,
  readOnly,
}: {
  proposal: DocxProposal;
  readOnly: boolean;
}) {
  return (
    <DocxProposalReview
      proposal={proposal}
      readOnly={readOnly}
      renderReview={review => renderReview(review, proposal.requiresAcceptance)}
    />
  );
}
