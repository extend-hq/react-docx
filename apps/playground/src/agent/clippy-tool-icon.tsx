import * as React from "react";
import type { initAgent } from "clippyjs";
import { MarkerIcon } from "@/components/ui/marker";
import clippyImage from "./clippy.webp";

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

export function ClippySprite({ animation, large = false }: {
  animation: ClippyAnimation | "Thinking" | "Processing" | "IdleEyeBrowRaise";
  large?: boolean;
}): React.ReactElement {
  const host = React.useRef<HTMLSpanElement>(null);

  React.useEffect(() => {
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
        const [{ initAgent }, { default: clippy }] = await Promise.all([
          import("clippyjs"),
          import("clippyjs/agents/clippy"),
        ]);
        if (cancelled) return;
        const player = await initAgent({ ...clippy, sound: async () => ({ default: {} }) });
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
    <MarkerIcon
      className={`relative flex items-center justify-center ${large ? "h-11 w-14" : "h-5 w-7"}`}
      data-clippy-large={large || undefined}
    >
      <span ref={host} data-clippy-sprite={animation} />
      <img alt="" className={large ? "size-10 object-contain" : "size-5 object-contain"} src={clippyImage} />
    </MarkerIcon>
  );
}
