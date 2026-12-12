import { useLayoutEffect, useRef, useState } from "react";
import { drawTrack, roundRect, scaleOptics } from "./liquid-glass/controls/glass/draw";
import {
  pressedLens,
  saturate,
  sliderOptics,
  stepSpring,
} from "./liquid-glass/controls/glass/physics";
import { SPRINGS } from "./liquid-glass/engine";
import { useGlassCanvas } from "./liquid-glass/controls/glass/useGlassCanvas";

type Props = { kind: "switch" | "checkbox"; checked: boolean } | { kind: "slider"; fraction: number };

const accent = "#007aff";
// The thumb travels slightly past the stop before settling at the end of the toggle.
const toggle = { omega: 13.87, zeta: 0.72, duration: 0.29 };
const travel = { switch: toggle, slider: SPRINGS.drag, checkbox: SPRINGS.slide };
const sizes = {
  switch: { unit: 19 / 60, rest: { w: 81, h: 51 }, held: { w: 125, h: 79 } },
  slider: { unit: 7 / 32, rest: { w: 132, h: 68 }, held: { w: 245, h: 120 } },
  checkbox: { unit: 16 / 100, rest: { w: 120, h: 120 }, held: { w: 142, h: 142 } },
};

// The underlying control owns the value, focus and gestures. The canvas only paints.
export default function GlassControl(props: Props) {
  const { kind } = props;
  const { unit, rest, held } = sizes[kind];
  const target = props.kind === "slider" ? saturate(props.fraction) : Number(props.checked);
  const [length, setLength] = useState(0);
  const motion = useRef({ pos: { x: target, v: 0 }, press: { x: 0, v: 0 }, target, elapsed: 0 });
  const side = kind === "switch" ? 16 : 24;
  const width = length + 2 * side;
  const height = 84;
  const { canvasRef } = useGlassCanvas({
    width,
    height,
    unit,
    cursorLight: true,
    step(dt, reduced) {
      const host = canvasRef.current?.parentElement;
      const active = host?.matches(":active, [data-dragging], :has([data-dragging])");
      const state = motion.current;
      const { pos, press } = state;
      if (reduced) {
        state.target = target;
        state.elapsed = toggle.duration;
        pos.x = target;
        pos.v = 0;
        press.x = active ? 1 : 0;
        press.v = 0;
        return false;
      }
      const { omega, zeta } = travel[kind];
      if (kind === "switch") {
        state.elapsed = state.target === target ? state.elapsed + dt : dt;
        state.target = target;
        if (state.elapsed >= toggle.duration) {
          pos.x = target;
          pos.v = 0;
        }
      }
      const move = stepSpring(pos, target, omega, zeta, dt);
      const crossing = kind === "switch" && Math.abs(pos.x - target) > 0.4;
      const swell = stepSpring(press, active || crossing ? 1 : 0, SPRINGS.press.omega, SPRINGS.press.zeta, dt);
      return move || swell;
    },
    draw(bg, _fg, tokens) {
      const { pos, press } = motion.current;
      const p = saturate(pos.x);
      const box = kind === "checkbox";
      const toggled = kind === "switch";
      const optics = scaleOptics(sliderOptics, held.h / 120);
      const lens = pressedLens(press.x, rest, held, box ? 0 : 1, {
        ...optics,
        cornerRadius: box ? 36 : 999,
        refraction: toggled ? 26 : optics.refraction,
        restRefraction: box ? optics.refraction * 0.55 : optics.restRefraction,
      });
      const inset = toggled ? 45 * unit : (rest.w * unit) / 2;
      const cx = side + (box ? length / 2 : inset + pos.x * Math.max(0, length - 2 * inset));
      const cy = 24;
      if (box) {
        roundRect(bg, cx - 8, cy - 8, 16, 16, 4);
        bg.fillStyle = tokens.well;
        bg.fill();
        bg.globalAlpha = p;
        bg.fillStyle = accent;
        bg.fill();
        bg.strokeStyle = "white";
        bg.lineWidth = 2;
        bg.lineCap = "round";
        bg.lineJoin = "round";
        bg.setLineDash([14, 14]);
        bg.lineDashOffset = (1 - p) * 14;
        bg.beginPath();
        bg.moveTo(cx - 4, cy);
        bg.lineTo(cx - 1, cy + 3);
        bg.lineTo(cx + 4.5, cy - 3.5);
        bg.stroke();
        bg.globalAlpha = 1;
        lens.radius = lens.hy * 0.55;
      } else {
        drawTrack(bg, {
          x: side,
          y: cy,
          length,
          height: toggled ? 19 : 7,
          fillEnd: toggled ? side + length : cx,
          track: tokens.track,
          accent,
          fillOpacity: toggled ? p : 1,
        });
      }
      const stretch = kind === "slider" ? Math.min(0.04, Math.abs(pos.v) * 0.01) : 0;
      return {
        ...lens,
        x: cx / unit,
        y: cy / unit,
        stretchX: 1 + stretch,
        stretchY: 1 - stretch * 0.45,
        shiftX: 0,
        frostCenter: "#ffffff",
        frostEdge: "#e9ebef",
      };
    },
  });
  useLayoutEffect(() => {
    const host = canvasRef.current?.parentElement;
    if (!host) return;
    const measure = () => setLength(host.clientWidth);
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(host);
    return () => observer.disconnect();
  }, [canvasRef]);

  return (
    <canvas
      aria-hidden="true"
      data-glass-control={kind}
      ref={canvasRef}
      style={{
        width,
        height,
        position: "absolute",
        pointerEvents: "none",
        left: -side,
        top: "calc(50% - 24px)",
      }}
    />
  );
}
