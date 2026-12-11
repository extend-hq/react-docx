import license from "./liquid-glass/LICENSE?raw";
import wrapper from "./skin.tsx?raw";
import styles from "./skins.css?raw";
import symbols from "./agent-symbol.tsx?raw";

export default function Source() {
  return (
    <>
      {Object.entries({
        "React wrapper": wrapper,
        "Assistant symbols": symbols,
        "Skin styles": styles,
        "Liquid Glass UI license": license,
      }).map(([label, source]) => (
        <details className="mt-4 text-sm" key={label}>
          <summary className="cursor-pointer">{label}</summary>
          <pre className="mt-2 max-h-64 overflow-auto rounded-lg bg-muted p-3 text-xs">{source}</pre>
        </details>
      ))}
    </>
  );
}
