import type { MouseEvent } from "react";

export function safeHyperlink(raw: string | undefined): string | undefined {
  const value = raw?.trim();
  if (!value || /[\u0000-\u001f\u007f\\]/.test(value) || value.startsWith("//")) {
    return undefined;
  }

  try {
    const url = new URL(value, "https://relative.invalid/");
    return ["http:", "https:", "mailto:", "tel:"].includes(url.protocol)
      ? value
      : undefined;
  } catch {
    return undefined;
  }
}

export type HyperlinkClickHandler = (link: { href: string }) => boolean | void;

export function hyperlinkAttributes(raw: string) {
  const href = safeHyperlink(raw);
  if (!href || href.startsWith("#")) return { href };

  return { href, target: "_blank", rel: "noreferrer noopener", "data-docx-hyperlink": "true" };
}

export function hyperlinkClickHandlers(onHyperlinkClick?: HyperlinkClickHandler) {
  if (!onHyperlinkClick) return;

  // Editable content is serialized to HTML, so handle activation at the viewer root.
  const handleClick = (event: MouseEvent<HTMLDivElement>) => {
    if (event.defaultPrevented || (event.type === "auxclick" && event.button !== 1)) return;
    if (!(event.target instanceof Element)) return;

    const link = event.target.closest<HTMLAnchorElement>("a[data-docx-hyperlink][href]");
    if (link && onHyperlinkClick({ href: link.href }) === false) {
      event.preventDefault();
    }
  };

  return { onClickCapture: handleClick, onAuxClickCapture: handleClick };
}
