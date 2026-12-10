/**
 * Reads JSON that is still being written.
 *
 * A model writes a tool call's input a few characters at a time. This reads as
 * much of it as has arrived and says, of every value, whether all of it is
 * there. The difference matters: text that is still arriving can already be
 * shown, but an id of which only "b1" has arrived may yet turn out to be
 * "b12", and must not be acted on.
 */
export type PartialJson =
  | { type: "string"; value: string; complete: boolean }
  | { type: "number"; value: number; complete: true }
  | { type: "boolean"; value: boolean; complete: true }
  | { type: "null"; value: null; complete: true }
  | { type: "array"; items: PartialJson[]; complete: boolean }
  | { type: "object"; entries: Map<string, PartialJson>; complete: boolean };

interface Reader {
  readonly text: string;
  at: number;
}

const WHITESPACE = new Set([" ", "\n", "\r", "\t"]);
const SIMPLE_ESCAPES: Record<string, string> = {
  '"': '"',
  "\\": "\\",
  "/": "/",
  b: "\b",
  f: "\f",
  n: "\n",
  r: "\r",
  t: "\t",
};
const NUMBER = /-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/y;
const NUMBER_CHARACTER = /[-+0-9.eE]/;
const HEX4 = /^[0-9a-fA-F]{4}$/;
const LITERALS: Array<[string, PartialJson]> = [
  ["true", { type: "boolean", value: true, complete: true }],
  ["false", { type: "boolean", value: false, complete: true }],
  ["null", { type: "null", value: null, complete: true }],
];

function skipWhitespace(reader: Reader): void {
  while (reader.at < reader.text.length && WHITESPACE.has(reader.text[reader.at]!)) {
    reader.at += 1;
  }
}

/** Stops the read: what follows is not JSON, or is not all there yet. */
function giveUp(reader: Reader): void {
  reader.at = reader.text.length;
}

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function readString(reader: Reader): PartialJson {
  const { text } = reader;
  let value = "";
  let from = reader.at + 1;
  let at = from;
  const unfinished = (): PartialJson => {
    value += text.slice(from, at);
    giveUp(reader);
    // Half of a character that takes two code units is not a character yet.
    if (value.length > 0 && isHighSurrogate(value.charCodeAt(value.length - 1))) {
      value = value.slice(0, -1);
    }
    return { type: "string", value, complete: false };
  };

  while (at < text.length) {
    const character = text[at]!;
    if (character === '"') {
      value += text.slice(from, at);
      reader.at = at + 1;
      return { type: "string", value, complete: true };
    }
    if (character !== "\\") {
      at += 1;
      continue;
    }
    // An escape. What has been read so far stands; the escape counts only
    // once all of it has arrived.
    const escape = text[at + 1];
    if (escape === undefined) {
      return unfinished();
    }
    if (escape === "u") {
      const digits = text.slice(at + 2, at + 6);
      if (digits.length < 4 || !HEX4.test(digits)) {
        return unfinished();
      }
      value += text.slice(from, at) + String.fromCharCode(parseInt(digits, 16));
      at += 6;
    } else {
      const simple = SIMPLE_ESCAPES[escape];
      if (simple === undefined) {
        return unfinished();
      }
      value += text.slice(from, at) + simple;
      at += 2;
    }
    from = at;
  }
  return unfinished();
}

function readNumber(reader: Reader): PartialJson | undefined {
  NUMBER.lastIndex = reader.at;
  const match = NUMBER.exec(reader.text);
  const end = match ? reader.at + match[0].length : reader.at;
  const next = reader.text[end];
  // A number at the very end may have more digits coming, and one followed
  // by more of a number's characters has not been read to its end.
  if (!match || next === undefined || NUMBER_CHARACTER.test(next)) {
    giveUp(reader);
    return undefined;
  }
  reader.at = end;
  return { type: "number", value: Number(match[0]), complete: true };
}

function readLiteral(reader: Reader): PartialJson | undefined {
  for (const [word, value] of LITERALS) {
    if (reader.text.startsWith(word, reader.at)) {
      reader.at += word.length;
      return value;
    }
  }
  giveUp(reader);
  return undefined;
}

function readArray(reader: Reader): PartialJson {
  const items: PartialJson[] = [];
  reader.at += 1;
  for (;;) {
    skipWhitespace(reader);
    const character = reader.text[reader.at];
    if (character === "]") {
      reader.at += 1;
      return { type: "array", items, complete: true };
    }
    const item = character === undefined ? undefined : readValue(reader);
    if (!item) {
      break;
    }
    items.push(item);
    if (!item.complete) {
      break;
    }
    skipWhitespace(reader);
    const separator = reader.text[reader.at];
    if (separator === ",") {
      reader.at += 1;
    } else if (separator !== "]") {
      break;
    }
  }
  giveUp(reader);
  return { type: "array", items, complete: false };
}

function readObject(reader: Reader): PartialJson {
  const entries = new Map<string, PartialJson>();
  reader.at += 1;
  for (;;) {
    skipWhitespace(reader);
    const character = reader.text[reader.at];
    if (character === "}") {
      reader.at += 1;
      return { type: "object", entries, complete: true };
    }
    if (character !== '"') {
      break;
    }
    const key = readString(reader);
    if (key.type !== "string" || !key.complete) {
      break;
    }
    skipWhitespace(reader);
    if (reader.text[reader.at] !== ":") {
      break;
    }
    reader.at += 1;
    const value = readValue(reader);
    if (!value) {
      break;
    }
    entries.set(key.value, value);
    if (!value.complete) {
      break;
    }
    skipWhitespace(reader);
    const separator = reader.text[reader.at];
    if (separator === ",") {
      reader.at += 1;
    } else if (separator !== "}") {
      break;
    }
  }
  giveUp(reader);
  return { type: "object", entries, complete: false };
}

function readValue(reader: Reader): PartialJson | undefined {
  skipWhitespace(reader);
  const character = reader.text[reader.at];
  if (character === undefined) {
    return undefined;
  }
  if (character === '"') {
    return readString(reader);
  }
  if (character === "{") {
    return readObject(reader);
  }
  if (character === "[") {
    return readArray(reader);
  }
  if (character === "-" || (character >= "0" && character <= "9")) {
    return readNumber(reader);
  }
  return readLiteral(reader);
}

/**
 * Reads the beginning of a JSON text. Returns nothing while not even the
 * start of a value has arrived.
 *
 * A string that is cut off comes back with what there is of it and
 * `complete: false`. A number or a `true`, `false` or `null` that is cut off
 * is left out, since half of one means nothing. A list or an object holds the
 * values that have at least begun, and is complete once it has been closed.
 * Text that is not JSON is read up to where it goes wrong.
 */
export function readPartialJson(text: string): PartialJson | undefined {
  return readValue({ text, at: 0 });
}

/** The value under `key`, when `value` is an object that has one. */
export function partialField(
  value: PartialJson | undefined,
  key: string
): PartialJson | undefined {
  return value?.type === "object" ? value.entries.get(key) : undefined;
}

/** The string, once all of it has arrived. */
export function completeString(
  value: PartialJson | undefined
): string | undefined {
  return value?.type === "string" && value.complete ? value.value : undefined;
}

export function completeNumber(
  value: PartialJson | undefined
): number | undefined {
  return value?.type === "number" ? value.value : undefined;
}
