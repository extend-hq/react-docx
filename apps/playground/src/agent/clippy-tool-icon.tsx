import { AgentSymbol } from "@/skins/agent-symbol";
import * as React from "react";
import { initAgent } from "clippyjs";
import { MarkerIcon } from "@/components/ui/marker";
import clippy from "clippyjs/agents/clippy";
import { agent as idleAgent, map as idleMap } from "virtual:clippy-idle";

const idle = {
  agent: async () => ({ default: idleAgent }),
  map: async () => ({ default: idleMap }),
};

export type ClippyAnimation = "CheckingSomething" | "Searching" | "Writing";

export function ClippyToolIcon({ animation, active, justFinished, icon }: {
  animation: ClippyAnimation;
  active: boolean;
  justFinished: boolean;
  icon: React.ReactNode;
}): React.ReactElement {
  const [showMotion, setShowMotion] = React.useState(active || justFinished);

  React.useEffect(() => {
    if (active) {
      setShowMotion(true);
    } else if (showMotion) {
      // Keep movement visible when a local tool finishes within a frame.
      const timer = window.setTimeout(() => setShowMotion(false), 1500);
      return () => window.clearTimeout(timer);
    }
  }, [active, showMotion]);

  if (active || showMotion) return <ClippySprite animation={animation} />;
  return <MarkerIcon className="flex h-5 w-7 items-center justify-center">{icon}</MarkerIcon>;
}

type SpriteProps = {
  animation: ClippyAnimation | "Thinking" | "Processing" | "IdleEyeBrowRaise";
  large?: boolean;
};

export function ClippySprite({ animation, large = false }: SpriteProps): React.ReactElement {
  return (
    <MarkerIcon
      className={`relative flex items-center justify-center ${large ? "h-11 w-14" : "h-5 w-7"}`}
      data-clippy-large={large || undefined}
    >
      <AgentSymbol active={animation !== "IdleEyeBrowRaise"}><SpritePlayer animation={animation} /></AgentSymbol>
    </MarkerIcon>
  );
}

function SpritePlayer({ animation }: SpriteProps) {
  const host = React.useRef<HTMLSpanElement>(null);

  React.useLayoutEffect(() => {
    const spriteHost = host.current;
    if (!spriteHost) return;
    const preference = window.matchMedia("(prefers-reduced-motion: reduce)");
    let stop: (() => void) | undefined;

    function syncMotion() {
      stop?.();
      stop = undefined;
      if (preference.matches) return;
      let cancelled = false;
      let agent: Awaited<ReturnType<typeof initAgent>> | undefined;
      stop = () => {
        cancelled = true;
        agent?.dispose();
        agent = undefined;
      };

      void (async () => {
        const loaders = animation === "IdleEyeBrowRaise" ? idle : clippy;
        const player = await initAgent({ ...loaders, sound: async () => ({ default: {} }) });
        if (cancelled) {
          player.dispose();
          return;
        }
        agent = player;
        // Mount the sprite inline so it scrolls with the activity row.
        player._el.style.position = "static";
        const play = () => player.play(animation, 0, play);
        if (play()) spriteHost?.append(player._el);
      })().catch(stop);
    }

    preference.addEventListener("change", syncMotion);
    syncMotion();
    return () => {
      preference.removeEventListener("change", syncMotion);
      stop?.();
    };
  }, [animation]);

  return (
    <>
      <span ref={host} data-clippy-sprite={animation} />
      <span data-clippy-first-frame="" style={{
        width: idleAgent.framesize[0], height: idleAgent.framesize[1], backgroundImage: `url(${idleMap})`,
      }} />
    </>
  );
}
