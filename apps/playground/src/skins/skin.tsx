import * as React from "react";
import "./skins.css";

export const themes = {
  default: "Default",
  win98: "Windows 98",
  glass: "Liquid Glass",
  material: "Material You",
  aqua: "Aqua",
  terminal: "Terminal",
};
export type SkinName = keyof typeof themes;

export function initialSkin(): SkinName {
  const value = new URLSearchParams(location.search).get("skin");
  return value && Object.hasOwn(themes, value) ? (value as SkinName) : "default";
}

const SkinContext = React.createContext<SkinName>("default");
export const useSkin = () => React.useContext(SkinContext);
type ChangeSkin = (name: SkinName) => void;
const ChangeContext = React.createContext<ChangeSkin | undefined>(undefined);
export const useChangeSkin = () => React.useContext(ChangeContext);
const GlassContext = React.createContext(false);
export const useGlass = () => React.useContext(GlassContext);

type SkinProps = { name: SkinName; onNameChange?: ChangeSkin; children: React.ReactNode };

export function Skin({ name, onNameChange, children }: SkinProps) {
  const [transparent, setTransparent] = React.useState(false);
  React.useLayoutEffect(() => {
    if (name !== "glass") return;
    const query = matchMedia("(prefers-reduced-transparency: reduce)");
    const update = () => setTransparent(!query.matches);
    update();
    query.addEventListener("change", update);
    return () => query.removeEventListener("change", update);
  }, [name]);

  React.useLayoutEffect(() => {
    const root = document.documentElement;
    root.dataset.skin = name;
    return () => {
      delete root.dataset.skin;
    };
  }, [name]);

  return (
    <SkinContext.Provider value={name}>
      <GlassContext.Provider value={name === "glass" && transparent}>
        <ChangeContext.Provider value={onNameChange}>
          <div data-playground-host="">{children}</div>
        </ChangeContext.Provider>
      </GlassContext.Provider>
    </SkinContext.Provider>
  );
}
