import { lazy, Suspense } from "react";
import { useGlass } from "./skin";

const Layer = lazy(() => import("./glass-layer"));
const Control = lazy(() => import("./glass-control"));
export type Surface =
  | "action"
  | "button"
  | "primary"
  | "agent"
  | "tools"
  | "composer"
  | "input"
  | "select"
  | "popup"
  | "tip";
export type GlassProps =
  | { kind: Surface }
  | { kind: "tabs"; value: string }
  | { kind: "switch"; checked: boolean }
  | { kind: "checkbox"; checked: boolean }
  | { kind: "slider"; fraction: number };

export function Glass(props: GlassProps) {
  if (!useGlass()) return null;
  return (
    <Suspense fallback={null}>
      {props.kind === "slider" || props.kind === "switch" || props.kind === "checkbox" ? (
        <Control {...props} />
      ) : (
        <Layer {...props} />
      )}
    </Suspense>
  );
}
