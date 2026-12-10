import { describe, expect, it } from "vitest";
import {
  completeNumber,
  completeString,
  partialField,
  readPartialJson,
  type PartialJson,
} from "../../apps/playground/src/agent/partial-json";

/** The plain value a reading stands for, whether or not it is complete. */
function toValue(partial: PartialJson | undefined): unknown {
  if (!partial) {
    return undefined;
  }
  if (partial.type === "array") {
    return partial.items.map(toValue);
  }
  if (partial.type === "object") {
    return Object.fromEntries(
      [...partial.entries].map(([key, value]) => [key, toValue(value)])
    );
  }
  return partial.value;
}

/**
 * Whether a reading of the first part of a JSON text agrees with what the
 * whole text says: nothing in it is wrong, and nothing is called complete
 * that is not.
 */
function agrees(partial: PartialJson | undefined, whole: unknown): boolean {
  if (!partial) {
    return true;
  }
  switch (partial.type) {
    case "string":
      return (
        typeof whole === "string" &&
        (partial.complete
          ? whole === partial.value
          : whole.startsWith(partial.value))
      );
    case "number":
    case "boolean":
    case "null":
      return whole === partial.value;
    case "array":
      return (
        Array.isArray(whole) &&
        (partial.complete
          ? partial.items.length === whole.length
          : partial.items.length <= whole.length) &&
        partial.items.every((item, index) => agrees(item, whole[index])) &&
        // Only the last value of something unfinished can itself be unfinished.
        partial.items.slice(0, -1).every((item) => item.complete) &&
        (!partial.complete || partial.items.every((item) => item.complete))
      );
    case "object": {
      if (typeof whole !== "object" || whole === null || Array.isArray(whole)) {
        return false;
      }
      const record = whole as Record<string, unknown>;
      const keys = [...partial.entries.keys()];
      const values = [...partial.entries.values()];
      return (
        (partial.complete
          ? keys.length === Object.keys(record).length
          : keys.length <= Object.keys(record).length) &&
        keys.every((key) => key in record && agrees(partial.entries.get(key), record[key])) &&
        values.slice(0, -1).every((value) => value.complete) &&
        (!partial.complete || values.every((value) => value.complete))
      );
    }
  }
}

const EDIT_INPUT = {
  ops: [
    {
      op: "insertParagraphs",
      after: "b12",
      paragraphs: [
        { text: 'She said "wait" \\ then left.\nA second line\twith a tab.' },
        { text: "Café, naïve, 你好, and an emoji 🙂 at the end 🙂", heading: 2 },
        { text: "", align: "center" },
      ],
    },
    { op: "replaceText", block: "b3", find: "1.5e3", replace: "-0.25", occurrence: 2 },
    { op: "setParagraphStyle", block: "b4", heading: 0, flags: [true, false, null] },
  ],
};

describe("readPartialJson", () => {
  it("reads a whole text the way JSON.parse does", () => {
    for (const value of [
      EDIT_INPUT,
      [],
      {},
      [[], {}, [{}]],
      "plain",
      "",
      0,
      -12.5e-3,
      true,
      null,
      { "key with \"quotes\"": "\u0000\u001f " },
    ]) {
      for (const text of [JSON.stringify(value), JSON.stringify(value, null, 2)]) {
        // A number or a word with nothing after it could still be growing.
        const padded = `${text} `;
        const read = readPartialJson(padded);
        expect(read?.complete, text).toBe(true);
        expect(toValue(read), text).toEqual(value);
      }
    }
  });

  it("never contradicts the whole text, at any point in its arrival", () => {
    for (const text of [
      JSON.stringify(EDIT_INPUT),
      JSON.stringify(EDIT_INPUT, null, 2),
      // Everything escaped that can be, as a model that plays safe writes it.
      JSON.stringify(EDIT_INPUT).replace(
        /[^\x20-\x7e]/g,
        (unit) => `\\u${unit.charCodeAt(0).toString(16).padStart(4, "0")}`
      ),
    ]) {
      const whole = JSON.parse(text) as unknown;
      for (let length = 0; length <= text.length; length += 1) {
        const read = readPartialJson(text.slice(0, length));
        expect(agrees(read, whole), text.slice(0, length)).toBe(true);
      }
      expect(toValue(readPartialJson(text))).toEqual(whole);
    }
  });

  it("gives the text of a string that is still arriving", () => {
    const read = readPartialJson('{"ops":[{"op":"insertParagraphs","after":"b12","paragraphs":[{"text":"Hello wor');
    const op = partialField(read, "ops");
    expect(op?.type === "array" && op.complete).toBe(false);
    const first = op?.type === "array" ? op.items[0] : undefined;
    expect(completeString(partialField(first, "op"))).toBe("insertParagraphs");
    expect(completeString(partialField(first, "after"))).toBe("b12");
    const paragraphs = partialField(first, "paragraphs");
    const text = partialField(
      paragraphs?.type === "array" ? paragraphs.items[0] : undefined,
      "text"
    );
    expect(text).toEqual({ type: "string", value: "Hello wor", complete: false });
    // Still arriving, so not yet something to act on.
    expect(completeString(text)).toBeUndefined();
  });

  it("does not report an id before all of it has arrived", () => {
    const read = readPartialJson('{"after":"b1');
    expect(partialField(read, "after")).toEqual({
      type: "string",
      value: "b1",
      complete: false,
    });
    expect(completeString(partialField(read, "after"))).toBeUndefined();
  });

  it("leaves out a number or a word that may not be finished", () => {
    expect(toValue(readPartialJson('{"heading":1'))).toEqual({});
    expect(completeNumber(partialField(readPartialJson('{"heading":1'), "heading"))).toBeUndefined();
    expect(toValue(readPartialJson('{"heading":1}'))).toEqual({ heading: 1 });
    expect(toValue(readPartialJson('{"heading":1,'))).toEqual({ heading: 1 });
    expect(toValue(readPartialJson("[12"))).toEqual([]);
    expect(toValue(readPartialJson("[12."))).toEqual([]);
    expect(toValue(readPartialJson("[12.5e"))).toEqual([]);
    expect(toValue(readPartialJson("[12 "))).toEqual([12]);
    expect(toValue(readPartialJson("[tru"))).toEqual([]);
    expect(toValue(readPartialJson("[true"))).toEqual([true]);
    expect(toValue(readPartialJson('{"a":nul'))).toEqual({});
  });

  it("holds back an escape or a character that has only half arrived", () => {
    const value = (text: string): unknown => toValue(readPartialJson(text));
    expect(value('"line\\')).toBe("line");
    expect(value('"line\\n')).toBe("line\n");
    expect(value('"caf\\u00e')).toBe("caf");
    expect(value('"caf\\u00e9')).toBe("café");
    // An emoji written as two escapes, and one cut in half as it is.
    expect(value('"ok \\ud83d')).toBe("ok ");
    expect(value('"ok \\ud83d\\ude42')).toBe("ok 🙂");
    expect(value(`"ok ${"🙂"[0]}`)).toBe("ok ");
  });

  it("leaves out a key that has no value yet", () => {
    expect(toValue(readPartialJson('{"op":"setText","te'))).toEqual({ op: "setText" });
    expect(toValue(readPartialJson('{"op":"setText","text"'))).toEqual({ op: "setText" });
    expect(toValue(readPartialJson('{"op":"setText","text":'))).toEqual({ op: "setText" });
    expect(toValue(readPartialJson('{"op":"setText","text":"'))).toEqual({
      op: "setText",
      text: "",
    });
  });

  it("returns nothing before a value has begun", () => {
    expect(readPartialJson("")).toBeUndefined();
    expect(readPartialJson("  \n")).toBeUndefined();
  });

  it("reads text that is not JSON up to where it goes wrong", () => {
    expect(toValue(readPartialJson('{"a":1,"b":oops,"c":3}'))).toEqual({ a: 1 });
    expect(readPartialJson('{"a":1,"b":oops,"c":3}')?.complete).toBe(false);
    expect(toValue(readPartialJson('[1,2 3]'))).toEqual([1, 2]);
    expect(readPartialJson('[1,2 3]')?.complete).toBe(false);
    expect(toValue(readPartialJson('{"a":"x\\q"}'))).toEqual({ a: "x" });
    expect(toValue(readPartialJson("{a:1}"))).toEqual({});
    expect(readPartialJson("nonsense")).toBeUndefined();
  });
});
