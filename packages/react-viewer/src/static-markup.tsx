import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";

type StyledProps = { style?: unknown; children?: React.ReactNode };

/**
 * Drops the values that could end their own declaration. No value the viewer
 * writes itself contains a `;`, so one that does came out of a document.
 */
function safeStyle(style: unknown): unknown {
  if (!style || typeof style !== "object") return style;
  const unsafe = Object.entries(style).filter(
    ([, value]) => typeof value === "string" && value.includes(";")
  );
  if (unsafe.length === 0) return style;
  const safe: Record<string, unknown> = { ...style };
  for (const [property] of unsafe) delete safe[property];
  return safe;
}

function withSafeStyles(node: React.ReactNode): React.ReactNode {
  if (Array.isArray(node)) {
    const next = node.map(withSafeStyles);
    return next.every((child, index) => child === node[index]) ? node : next;
  }
  if (!React.isValidElement<StyledProps>(node)) return node;

  const { style, children } = node.props;
  const nextStyle = safeStyle(style);
  const nextChildren = withSafeStyles(children);
  if (nextStyle === style && nextChildren === children) return node;
  const props = nextStyle === style ? {} : { style: nextStyle };
  if (nextChildren === children) return React.cloneElement(node, props);
  return Array.isArray(nextChildren)
    ? React.cloneElement(node, props, ...nextChildren)
    : React.cloneElement(node, props, nextChildren);
}

/**
 * Renders to HTML for the surfaces that are edited as HTML.
 *
 * The server renderer joins a style object into one `style` attribute without
 * looking inside the values, so this is the last place to stop a document's
 * font or color from adding declarations of its own.
 */
export function renderStaticHtml(node: React.ReactNode): string {
  return renderToStaticMarkup(<>{withSafeStyles(node)}</>);
}
