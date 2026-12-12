import * as React from "react";
import { createStreamPaint } from "./stream-paint";
import { streamingTextPrefix } from "@extend-ai/react-docx/agent";
import { cn } from "@/lib/utils";

/**
 * The assistant's replies, which models write in Markdown, shown as text.
 *
 * It covers what a model writes in a chat about a document: paragraphs,
 * headings, lists, quotes, code, emphasis and links. It reads text that is
 * still arriving, so a half-written line is shown as it stands and takes its
 * final form once the rest is there. Nothing in a reply is ever treated as
 * HTML.
 */

type Block =
  | { type: "paragraph"; text: string }
  | { type: "heading"; level: number; text: string }
  | { type: "code"; text: string }
  | { type: "quote"; text: string }
  | { type: "list"; ordered: boolean; start: number; items: string[] }
  | { type: "rule" };

const FENCE = /^\s{0,3}(```+|~~~+)/;
const HEADING = /^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$/;
const RULE = /^\s{0,3}([-*_])(?:\s*\1){2,}\s*$/;
const QUOTE = /^\s{0,3}>\s?(.*)$/;
const BULLET = /^(\s*)[-*+]\s+(.*)$/;
const NUMBERED = /^(\s*)(\d{1,9})[.)]\s+(.*)$/;

function parseBlocks(source: string): Block[] {
  const lines = source.replace(/\r\n?/g, "\n").split("\n");
  const blocks: Block[] = [];
  let paragraph: string[] = [];
  const endParagraph = (): void => {
    if (paragraph.length > 0) {
      blocks.push({ type: "paragraph", text: paragraph.join("\n") });
      paragraph = [];
    }
  };

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index]!;

    const fence = FENCE.exec(line);
    if (fence) {
      endParagraph();
      const marker = fence[1]!;
      const code: string[] = [];
      index += 1;
      // A fence that has not been closed yet runs to the end of the reply.
      while (index < lines.length && !lines[index]!.trimStart().startsWith(marker)) {
        code.push(lines[index]!);
        index += 1;
      }
      blocks.push({ type: "code", text: code.join("\n") });
      continue;
    }

    if (!line.trim()) {
      endParagraph();
      continue;
    }

    const heading = HEADING.exec(line);
    if (heading) {
      endParagraph();
      blocks.push({
        type: "heading",
        level: heading[1]!.length,
        text: heading[2]!,
      });
      continue;
    }

    if (RULE.test(line)) {
      endParagraph();
      blocks.push({ type: "rule" });
      continue;
    }

    if (QUOTE.test(line)) {
      endParagraph();
      const quoted: string[] = [];
      while (index < lines.length && QUOTE.test(lines[index]!)) {
        quoted.push(QUOTE.exec(lines[index]!)![1]!);
        index += 1;
      }
      index -= 1;
      blocks.push({ type: "quote", text: quoted.join("\n") });
      continue;
    }

    const bullet = BULLET.exec(line);
    const numbered = bullet ? null : NUMBERED.exec(line);
    if (bullet || numbered) {
      endParagraph();
      const ordered = numbered !== null;
      const items: string[] = [];
      for (; index < lines.length; index += 1) {
        const current = lines[index]!;
        const item = ordered ? NUMBERED.exec(current) : BULLET.exec(current);
        if (item) {
          items.push(item[item.length - 1]!);
        } else if (current.trim() && /^\s+/.test(current) && items.length > 0) {
          // An indented line carries on the item above it.
          items[items.length - 1] += `\n${current.trim()}`;
        } else if (
          !current.trim() &&
          index + 1 < lines.length &&
          (ordered ? NUMBERED : BULLET).test(lines[index + 1]!)
        ) {
          // A blank line between two items of the same list.
        } else {
          break;
        }
      }
      index -= 1;
      blocks.push({
        type: "list",
        ordered,
        start: numbered ? Number(numbered[2]) : 1,
        items,
      });
      continue;
    }

    paragraph.push(line);
  }
  endParagraph();
  return blocks;
}

/** Links go only where a reader would expect a link in a reply to go. */
function safeHref(href: string): string | undefined {
  return /^(https?:\/\/|mailto:)/i.test(href) ? href : undefined;
}

const INLINE =
  /(`+)([^`]|[^`][\s\S]*?[^`])\1(?!`)|\[([^\]\n]+)\]\(([^()\s]+)\)|(\*\*|__)(?=\S)([\s\S]*?\S)\5|(\*|_)(?=\S)([\s\S]*?\S)\7(?![\p{L}\p{N}])|~~(?=\S)([\s\S]*?\S)~~|\\([\\`*_{}[\]()#+\-.!>~|])/u;

function renderInline(text: string, keyPrefix = ""): React.ReactNode[] {
  const nodes: React.ReactNode[] = [];
  let rest = text;
  let count = 0;
  while (rest) {
    const match = INLINE.exec(rest);
    if (!match) {
      nodes.push(rest);
      break;
    }
    // An underscore inside a word is part of the word: snake_case, a_b_c.
    if (
      match[7] === "_" &&
      match.index > 0 &&
      /[\p{L}\p{N}]/u.test(rest[match.index - 1]!)
    ) {
      nodes.push(rest.slice(0, match.index + 1));
      rest = rest.slice(match.index + 1);
      continue;
    }
    if (match.index > 0) {
      nodes.push(rest.slice(0, match.index));
    }
    const key = `${keyPrefix}${count}`;
    count += 1;
    if (match[1] !== undefined) {
      nodes.push(
        <code
          className="rounded-sm bg-muted px-1 py-0.5 font-mono text-[0.85em]"
          key={key}
        >
          {match[2]!.replace(/^ (.*) $/s, "$1")}
        </code>
      );
    } else if (match[3] !== undefined) {
      const href = safeHref(match[4]!);
      nodes.push(
        href ? (
          <a
            className="text-brand underline underline-offset-3 hover:no-underline"
            href={href}
            key={key}
            rel="noreferrer noopener"
            target="_blank"
          >
            {renderInline(match[3], `${key}-`)}
          </a>
        ) : (
          <React.Fragment key={key}>
            {renderInline(match[3], `${key}-`)}
          </React.Fragment>
        )
      );
    } else if (match[5] !== undefined) {
      nodes.push(
        <strong className="font-semibold" key={key}>
          {renderInline(match[6]!, `${key}-`)}
        </strong>
      );
    } else if (match[7] !== undefined) {
      nodes.push(<em key={key}>{renderInline(match[8]!, `${key}-`)}</em>);
    } else if (match[9] !== undefined) {
      nodes.push(<del key={key}>{renderInline(match[9], `${key}-`)}</del>);
    } else {
      nodes.push(match[10]);
    }
    rest = rest.slice(match.index + match[0].length);
  }
  return nodes;
}

const HEADING_CLASSES = [
  "text-[15px] font-semibold",
  "text-sm font-semibold",
  "text-sm font-semibold",
  "text-sm font-medium",
  "text-sm font-medium",
  "text-sm font-medium",
];

export const Markdown = React.memo(function Markdown({
  text,
  className,
  streaming = false,
}: {
  text: string;
  className?: string;
  streaming?: boolean;
}): React.ReactElement {
  const previousSource = React.useRef("");
  const wasStreaming = React.useRef(streaming);
  const visibleText = streaming
    ? streamingTextPrefix(text, text.startsWith(previousSource.current) ? previousSource.current.length : 0)
    : text;
  const blocks = React.useMemo(() => parseBlocks(visibleText), [visibleText]);
  const rootRef = React.useRef<HTMLDivElement>(null);
  const painter = React.useRef<ReturnType<typeof createStreamPaint>>(undefined);
  const previous = React.useRef("");
  React.useLayoutEffect(() => {
    const root = rootRef.current;
    if (!root) return;
    const visible = root.textContent ?? "";
    if ((streaming || wasStreaming.current) && visible.startsWith(previous.current) && visible.length > previous.current.length) {
      painter.current ??= createStreamPaint(root, () => [root]);
      painter.current.add({ block: "", start: previous.current.length, text: visible.slice(previous.current.length) });
    }
    previous.current = visible;
    previousSource.current = visibleText;
    wasStreaming.current = streaming;
  }, [visibleText, streaming]);
  React.useEffect(() => () => {
    painter.current?.dispose();
    painter.current = undefined;
  }, []);
  return (
    <div
      ref={rootRef}
      className={cn(
        "flex min-w-0 flex-col gap-2.5 text-sm leading-relaxed wrap-break-word",
        className
      )}
    >
      {blocks.map((block, index) => {
        switch (block.type) {
          case "heading":
            return (
              <p
                aria-level={block.level}
                className={cn("mt-1 first:mt-0", HEADING_CLASSES[block.level - 1])}
                key={index}
                role="heading"
              >
                {renderInline(block.text)}
              </p>
            );
          case "code":
            return (
              <pre
                className="overflow-x-auto rounded-lg border bg-muted/60 px-3 py-2 font-mono text-xs leading-relaxed"
                key={index}
              >
                <code>{block.text}</code>
              </pre>
            );
          case "quote":
            return (
              <blockquote
                className="border-s-2 ps-3 text-muted-foreground"
                key={index}
              >
                <Markdown text={block.text} />
              </blockquote>
            );
          case "list": {
            const List = block.ordered ? "ol" : "ul";
            return (
              <List
                className={cn(
                  "flex flex-col gap-1 ps-5",
                  block.ordered ? "list-decimal" : "list-disc"
                )}
                key={index}
                {...(block.ordered && block.start !== 1
                  ? { start: block.start }
                  : {})}
              >
                {block.items.map((item, itemIndex) => (
                  <li className="ps-0.5 marker:text-muted-foreground" key={itemIndex}>
                    {renderInline(item)}
                  </li>
                ))}
              </List>
            );
          }
          case "rule":
            return <hr className="my-1" key={index} />;
          case "paragraph":
            return (
              <p className="whitespace-pre-wrap" key={index}>
                {renderInline(block.text)}
              </p>
            );
        }
      })}
    </div>
  );
});
