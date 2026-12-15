import { describe, expect, it } from "vitest";
import { decodeImageInput } from "../../packages/agent/src/image-input";

const png =
  "iVBORw0KGgoAAAANSUhEUgAAAAMAAAACAQMAAACnuvRZAAAAA1BMVEUAAP+KeNJXAAAADElEQVQI12NgYGAAAAAEAAEnNCcKAAAAAElFTkSuQmCC";
const jpeg =
  "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgICAgMCAgIDAwMDBAYEBAQEBAgGBgUGCQgKCgkICQkKDA8MCgsOCwkJDRENDg8QEBEQCgwSExIQEw8QEBD/2wBDAQMDAwQDBAgEBAgQCwkLEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBD/wAARCAACAAMDAREAAhEBAxEB/8QAFAABAAAAAAAAAAAAAAAAAAAACf/EABQQAQAAAAAAAAAAAAAAAAAAAAD/xAAVAQEBAAAAAAAAAAAAAAAAAAAGCf/EABQRAQAAAAAAAAAAAAAAAAAAAAD/2gAMAwEAAhEDEQA/AD3VTB3/2Q==";
const gif = "R0lGODlhAwACAPAAAAAA/wAAACH5BAAAAAAALAAAAAADAAIAAAIChF8AOw==";
const bmp =
  "Qk1OAAAAAAAAADYAAAAoAAAAAwAAAAIAAAABABgAAAAAABgAAAAAAAAAAAAAAAAAAAAAAAAA/wAA/wAA/wAAAAAA/wAA/wAA/wAAAAAA";

describe("agent picture input", () => {
  it.each([
    ["image/png", png],
    ["image/jpeg", jpeg],
    ["image/gif", gif],
    ["image/bmp", bmp],
  ])("inspects %s from bytes and a data URL", (mime, bytes) => {
    const src = `data:${mime};base64,${bytes}`;
    const result = decodeImageInput(bytes);
    expect(result).toEqual({
      src,
      contentType: mime,
      data: new Uint8Array(Buffer.from(bytes, "base64")),
      widthPx: 3,
      heightPx: 2,
    });
    expect(decodeImageInput(src, mime)).toEqual(result);
    expect(() => decodeImageInput(bytes.slice(0, -4))).toThrow();
  });

  it("canonicalizes JPEG aliases and checks both MIME hints", () => {
    expect(decodeImageInput(jpeg, "image/JPG").contentType).toBe("image/jpeg");
    expect(() => decodeImageInput(png, "image/jpeg")).toThrow(/content type/);
    expect(() => decodeImageInput(`data:image/jpeg;base64,${png}`, "image/png")).toThrow(
      /content type/
    );
  });

  it("rejects malformed base64 and non-raster input", () => {
    for (const input of ["", "?", png + "=", png + "\n", "https://invalid/", btoa("<svg/>")]) {
      expect(() => decodeImageInput(input)).toThrow();
    }
  });

  it("rejects malformed segment lengths", () => {
    for (const [bytes, offset] of [
      [png, 33],
      [jpeg, 4],
      [gif, 21],
      [bmp, 10],
    ] as const) {
      const input = Buffer.from(bytes, "base64");
      input[offset] = 255;
      expect(() => decodeImageInput(input.toString("base64"))).toThrow(/valid PNG/);
    }
  });

  it("caps the encoded and declared pixel sizes", () => {
    expect(() => decodeImageInput("A".repeat(23_000_000))).toThrow(/MiB/);
    for (const [width, height] of [
      [0, 2],
      [3, 0],
      [65536, 1],
      [10000, 10000],
    ]) {
      const input = Buffer.from(png, "base64");
      input.writeUInt32BE(width, 16);
      input.writeUInt32BE(height, 20);
      expect(() => decodeImageInput(input.toString("base64"))).toThrow(/dimensions/);
    }
  });
});
