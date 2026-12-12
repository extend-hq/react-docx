import { GlassLayer } from "./liquid-glass/glass-layer";
import { GlassLens } from "./liquid-glass/glass-lens";
import type { Surface } from "./glass";

type Props = { kind: Surface } | { kind: "tabs"; value: string };

export default function Layer(props: Props) {
  if (props.kind === "tabs") return <GlassLens value={props.value} orientation="horizontal" />;
  const { kind } = props;
  const button = ["action", "button", "primary", "agent"].includes(kind);
  const tinted =
    kind === "primary" || kind === "button" || kind === "tip" || kind === "input";
  return (
    <span data-glass-host="" data-mac-surface={kind} aria-hidden="true">
      <GlassLayer
        material={tinted ? "tinted" : "clear"}
        swell={button}
        pull={false}
        trigger={button ? "button,a,[role=button],[role=combobox]" : undefined}
        tint={button ? 0.7 : kind === "tools" ? 0.74 : 0.88}
        blur={button ? 5 : kind === "popup" ? 22 : 10}
        restHeight={kind === "composer" ? 28 : undefined}
        except="[data-docx-editor-root], input, textarea, [contenteditable], [data-slot=message-scroller-content], [data-mac-surface], :has(> [data-mac-surface])"
      />
    </span>
  );
}
