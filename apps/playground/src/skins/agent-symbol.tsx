import type { ReactNode } from "react";
import { useSkin } from "./skin";

export function AgentSymbol({ children }: { children: ReactNode }) {
  const skin = useSkin();
  if (skin === "default") return <>{children}</>;
  return (
    <span data-agent-symbol={skin} aria-hidden="true">
      {skin === "glass" && <span data-light="" />}
      {skin === "terminal" && ">"}
    </span>
  );
}
