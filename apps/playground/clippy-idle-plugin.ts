import clippy from "clippyjs/agents/clippy";
import { decode, encode } from "fast-png";
import type { Plugin } from "vite";

export function clippyIdleSprite(): Plugin {
  const id = "virtual:clippy-idle";
  return {
    name: "clippy-idle-sprite",
    resolveId(source) {
      if (source === id) return "\0" + id;
    },
    async load(source) {
      if (source !== "\0" + id) return;
      const [{ default: agent }, { default: map }] = await Promise.all([clippy.agent(), clippy.map()]);
      const { framesize, overlayCount } = agent;
      const idle = agent.animations.IdleEyeBrowRaise;
      const [frameWidth, frameHeight] = framesize;
      const frames = idle.frames.flatMap(frame => frame.images);
      const width = Math.max(...frames.map(([x]) => x)) + frameWidth;
      const height = Math.max(...frames.map(([, y]) => y)) + frameHeight;
      const sheet = decode(Buffer.from(map.split(",")[1], "base64"));
      if (!sheet.palette || sheet.depth !== 8) throw new Error("Expected an indexed Clippy sprite sheet.");

      // Keep the original coordinates and timing while shipping only the idle pixels up front.
      const pixels = new Uint8Array(width * height * 4);
      for (const [x, y] of frames) {
        for (let row = y; row < y + frameHeight; row++) {
          for (let col = x; col < x + frameWidth; col++) {
            const color = sheet.palette[sheet.data[row * sheet.width + col]];
            pixels.set(color, (row * width + col) * 4);
          }
        }
      }
      const png = encode({ width, height, data: pixels, channels: 4 });
      const url = "data:image/png;base64," + Buffer.from(png).toString("base64");
      const data = { framesize, overlayCount, sounds: [], animations: { IdleEyeBrowRaise: idle } };
      return `export const map = ${JSON.stringify(url)}; export const agent = ${JSON.stringify(data)};`;
    },
  };
}
