import * as React from "react";
import type { DocxDocumentStore } from "@extend-ai/react-docx/agent";
import { SparklesIcon } from "@hugeicons/core-free-icons";
import { HugeiconsIcon } from "@hugeicons/react";
import { Button } from "@/components/ui/button";
import { cn } from "@/lib/utils";
import { agentChatFor, useAgentChatState } from "./use-agent-chat";

/**
 * The ribbon's button for the assistant panel. With the panel closed it also
 * shows when the assistant is still at work, since a turn carries on then.
 */
export const AgentToggle = React.memo(function AgentToggle({
  store,
  open,
  onOpenChange,
}: {
  store: DocxDocumentStore;
  open: boolean;
  onOpenChange(open: boolean): void;
}): React.ReactElement {
  const { running } = useAgentChatState(agentChatFor(store));
  return (
    <Button
      aria-expanded={open}
      className={cn(
        "ms-1 h-7 gap-1.5 rounded-md px-2 font-normal text-[13px] sm:h-7",
        open && "bg-brand/10 text-brand hover:bg-brand/15 dark:bg-brand/20"
      )}
      onClick={() => onOpenChange(!open)}
      size="sm"
      variant="ghost"
    >
      <HugeiconsIcon icon={SparklesIcon} aria-hidden="true" className="size-3.5! text-brand opacity-100!" />
      {open ? "Close agent" : "Open agent"}
      {running && !open ? (
        <span
          aria-label="The assistant is working"
          className="size-1.5 animate-pulse rounded-full bg-brand"
          role="status"
        />
      ) : null}
    </Button>
  );
});
