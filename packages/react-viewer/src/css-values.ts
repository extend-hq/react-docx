/**
 * Text from a document reaches CSS as fonts and colors. React sets one property
 * at a time in the browser, but a style written out as HTML is a single string,
 * where a `;` inside a value starts a declaration of the document's choosing.
 * Everything here keeps a document's text inside the one value it belongs to.
 */
import type { DocxTypographyOptions } from "./font-features";

const COLOR = /^(?:#[\da-f]{3,8}|[a-z]+|(?:rgb|hsl)a?\([\da-z\s.,%/+-]*\))$/i;
const IDENTIFIER = /^-?[a-z_\u0080-\uffff][\w\u0080-\uffff-]*$/i;

/** The color if it is one plain CSS color, so it can be placed inside a larger value. */
export function safeCssColor(color: string | undefined): string | undefined {
  const value = color?.trim();
  return value && COLOR.test(value) ? value : undefined;
}

/** The value if it is a single word, such as a border style. */
export function safeCssKeyword(value: string | undefined): string | undefined {
  return value && /^[a-z]+$/i.test(value) ? value : undefined;
}

/** A string CSS reads as exactly this family name, with no literal `;` in it. */
export function quoteFontFamily(family: string): string {
  const escaped = family
    .replace(/[\u0000-\u001f\u007f]/g, " ")
    .replace(/["\\]/g, "\\$&")
    .replace(/;/g, "\\3b ");
  return `"${escaped}"`;
}

/** Splits a family list at the commas that are outside quotes. */
function splitFontFamilies(list: string): string[] {
  const names: string[] = [];
  let quote: string | undefined;
  let start = 0;
  for (let index = 0; index < list.length; index += 1) {
    const character = list[index];
    if (character === "\\") {
      index += 1;
    } else if (quote) {
      if (character === quote) quote = undefined;
    } else if (character === '"' || character === "'") {
      quote = character;
    } else if (character === ",") {
      names.push(list.slice(start, index));
      start = index + 1;
    }
  }
  names.push(list.slice(start));
  return names.map((name) => name.trim()).filter(Boolean);
}

function unquoteFontFamily(name: string): string {
  return name.replace(/^['"]+|['"]+$/g, "");
}

function isPlainFontFamily(name: string): boolean {
  if (/^(?:"[^"\\;\u0000-\u001f\u007f]*"|'[^'\\;\u0000-\u001f\u007f]*')$/.test(name)) {
    return true;
  }
  return name.split(/ +/).every((word) => IDENTIFIER.test(word));
}

/** The key a document's own fonts are filed under. */
export function fontFamilyKey(family: string): string {
  return unquoteFontFamily(family.trim()).trim().toLowerCase();
}

function embeddedFontName(
  family: string,
  typography: DocxTypographyOptions | undefined
): string | undefined {
  const names = typography?.embeddedFontNames;
  const key = fontFamilyKey(family);
  return names && Object.prototype.hasOwnProperty.call(names, key)
    ? names[key]
    : undefined;
}

/**
 * A document's list of families with each name quoted where it has to be. A font
 * the document embeds is registered under a name of its own, which goes first;
 * the original name stays behind it for glyphs the embedded font lacks.
 */
export function cssFontFamilyList(
  fontFamily: string | undefined,
  typography: DocxTypographyOptions | undefined
): string | undefined {
  const list = fontFamily?.trim() ?? "";
  const names = splitFontFamilies(list);
  if (
    names.every(isPlainFontFamily) &&
    !names.some((name) => embeddedFontName(name, typography))
  ) {
    return list || undefined;
  }
  return names
    .flatMap((name) => {
      const embedded = embeddedFontName(name, typography);
      const css = isPlainFontFamily(name)
        ? name
        : quoteFontFamily(unquoteFontFamily(name));
      return embedded ? [quoteFontFamily(embedded), css] : [css];
    })
    .join(", ");
}

/** The CSS `font-family` for a family named in a document, with a generic one behind it. */
export function cssFontFamily(
  fontFamily: string | undefined,
  typography: DocxTypographyOptions | undefined
): string | undefined {
  const trimmed = fontFamily?.trim();
  if (!trimmed) {
    return undefined;
  }

  if (trimmed.includes(",")) {
    return cssFontFamilyList(trimmed, typography);
  }

  const normalized = unquoteFontFamily(trimmed);
  if (!normalized) {
    return undefined;
  }

  const familyToken = IDENTIFIER.test(normalized)
    ? normalized
    : quoteFontFamily(normalized);
  const lower = normalized.toLowerCase();
  const genericFamily = /(mono|consolas|courier|menlo|code)/.test(lower)
    ? "monospace"
    : /(times|cambria|georgia|garamond|baskerville|serif)/.test(lower)
    ? "serif"
    : "sans-serif";

  const embedded = embeddedFontName(normalized, typography);
  return `${embedded ? `${quoteFontFamily(embedded)}, ` : ""}${familyToken}, ${genericFamily}`;
}

/** Takes the page-only names of embedded fonts back out of CSS that leaves the page. */
export function withoutEmbeddedFontNames<T extends string | undefined>(
  css: T,
  typography: DocxTypographyOptions | undefined
): T {
  let result: string | undefined = css;
  for (const name of Object.values(typography?.embeddedFontNames ?? {})) {
    result = result?.split(`${quoteFontFamily(name)}, `).join("");
  }
  return result as T;
}
