import { createContext, useContext, useEffect, useMemo, useState, type ReactElement, type ReactNode } from "react";
import { useGlass } from "./skin";

type Kit = typeof import("./liquid-glass/glass-popup");
type Parts = { anchor: ReactElement; surface: ReactElement };
const PopupContext = createContext<Parts | null>(null);
export const usePopupGlass = () => useContext(PopupContext);
let loaded: Kit | undefined;

// Keep the controls mounted while the trigger and its portal acquire a shared simulation.
export function PopupGlass({ opening, children }: { opening: "grow" | "stretch"; children: ReactNode }) {
  const enabled = useGlass();
  const [kit, setKit] = useState(loaded);
  useEffect(() => {
    if (!enabled || kit) return;
    let active = true;
    void import("./liquid-glass/glass-popup").then((module) => {
      loaded = module;
      if (active) setKit(module);
    });
    return () => { active = false; };
  }, [enabled, kit]);

  const parts = useMemo(() => {
    if (!enabled || !kit) return null;
    const popup = kit.createMorph(false, opening, "top");
    popup.setTempo("quick");
    return {
      anchor: <kit.GlassPopupAnchor popup={popup} />,
      surface: <kit.GlassPopupSurface popup={popup} />,
    };
  }, [enabled, kit, opening]);
  return <PopupContext.Provider value={parts}>{children}</PopupContext.Provider>;
}
