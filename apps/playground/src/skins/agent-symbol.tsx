import type { ReactNode } from "react";
import { useSkin } from "./skin";
import { SiriOrb } from "./siri-orb";

export function AgentSymbol({ children, active = false }: { children: ReactNode; active?: boolean }) {
  const skin = useSkin();
  if (skin === "default") return <>{children}</>;
  return (
    <span data-agent-symbol={skin} aria-hidden="true">
      {skin === "glass" && <SiriOrb active={active} />}
      {skin === "terminal" && ">"}
    </span>
  );
}
