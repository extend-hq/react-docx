import { AgentSymbol } from "@/skins/agent-symbol";
import * as React from "react";
import type { DocxDocumentStore } from "@extend-ai/react-docx/agent";
import { Button } from "@/components/ui/button";
import { cn } from "@/lib/utils";
import clippyImage from "./clippy.webp";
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
      glass="agent"
      aria-expanded={open}
      aria-controls={open ? "document-agent" : undefined}
      className={cn(
        "ms-1 h-7 gap-1.5 rounded-md px-2 font-normal text-[13px] sm:h-7",
        open && "bg-brand/10 text-brand hover:bg-brand/15 dark:bg-brand/20"
      )}
      onClick={() => onOpenChange(!open)}
      size="sm"
      variant="ghost"
    >
      <AgentSymbol active={running}><img alt="" className="-mx-0.5 size-5 shrink-0 object-contain" src={clippyImage} /></AgentSymbol>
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
