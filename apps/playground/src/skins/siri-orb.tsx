import { useLayoutEffect, useRef } from "react";

const size = 128;
const half = size / 2;
const restingPhase = 0.38;
const bell = (x: number) => Math.exp(-x * x);

// Compute the silver reflections once. The sphere normal controls the dark glass edge.
function makeOrb() {
  const image = new ImageData(size, size);
  const silver = new Float32Array(size * size);
  const rim = new Float32Array(size * size);
  for (let i = 0; i < silver.length; i++) {
    const x = ((i % size) + 0.5) / half - 1;
    const y = (Math.floor(i / size) + 0.5) / half - 1;
    const r = Math.hypot(x, y);
    if (r >= 1) continue;
    const z = Math.sqrt(1 - r * r);
    const top = 34 + 32 * bell((x + 0.04) * 2.4) * bell((y + 0.68) * 3.6)
      + 24 * bell((x + 0.08) * 2.7) * bell((y + 0.22) * 4);
    const horizon = 1 / (1 + Math.exp(-6.4 * (y - 0.15)));
    const floor = 181 + y * 41 - 65 * x * x + 42 * bell(x * 2.5) * bell((y - 0.71) * 6);
    const face = top + (floor - top) * horizon;
    const edge = Math.min(1, Math.max(0, (0.29 + 0.048 * y - z) * 14));
    silver[i] = face * (1 - edge) + (81 + 51 * y) * edge + (1 - z) ** 7 * 15;
    rim[i] = bell((z - 0.29) * 8);
    image.data[i * 4 + 3] = Math.min(1, (1 - r) * half) * 255;
  }

  return (phase: number, activity: number) => {
    const pixels = image.data;
    const refract = Math.cos(phase);
    for (let col = 0; col < size; col++) {
      const x = (col + 0.5) / half - 1;
      const envelope = bell(x * 1.06);
      const wave = (0.188 + 0.055 * activity) * Math.sin(phase + 2.4 * x) * envelope;
      const echo = 0.19 * Math.sin(phase * 1.6 - 2.8 * x) * envelope;
      const dispersion = 0.038 * refract * envelope;
      const width = 0.025 + 0.055 * bell(x * 1.32);
      const intensity = 220 * bell(x * 2.05) * (1 - 0.24 * activity);
      const halo = 6 + 59 * envelope ** 3;
      const side = x * 0.31 * refract;
      for (let row = 0; row < size; row++) {
        const i = row * size + col;
        if (!pixels[i * 4 + 3]) continue;
        const y = (row + 0.5) / half - 1;
        const d = y - wave;
        const light = bell(d / 0.31) * halo + (activity ? activity * 108 * envelope * bell((y - echo) / width) : 0);
        const edge = rim[i] > 0.001 ? rim[i] * (6 + 135 * bell((y - side) * 5.4)) : 0;
        const fringe = edge ? rim[i] * 52 * Math.sin((y - side) * 10) * bell((y - side) * 4) : 0;
        const base = silver[i] + light + edge;
        pixels[i * 4] = base - fringe + intensity * bell((d + dispersion) / width);
        pixels[i * 4 + 1] = base + 3 + intensity * bell(d / width);
        pixels[i * 4 + 2] = base + 7 + fringe + intensity * bell((d - dispersion) / width);
      }
    }
    return image;
  };
}

// All visible copies share one phase, one pixel buffer and one animation clock.
const views = new Set<CanvasRenderingContext2D>();
function animate() {
  const render = makeOrb();
  const reduced = matchMedia("(prefers-reduced-motion: reduce)");
  let frame = 0;
  let last = performance.now();
  let phase = restingPhase;
  let activity = 0;
  let image: ImageData;
  function paint(now: number) {
    const dt = Math.max(0, Math.min((now - last) / 1000, 0.05));
    last = now;
    let working = false;
    for (const ctx of views) working ||= ctx.canvas.hasAttribute("data-active");
    activity += (Number(working) - activity) * (1 - Math.exp(-dt * 18));
    if (activity < 0.001) activity = 0;
    phase += dt * Math.PI * (1 + 0.75 * activity);
    image = reduced.matches ? render(restingPhase, 0) : render(phase, activity);
    for (const ctx of views) ctx.putImageData(image, 0, 0);
    if (!reduced.matches) frame = requestAnimationFrame(paint);
  }
  function restart() {
    cancelAnimationFrame(frame);
    paint(performance.now());
  }
  reduced.addEventListener("change", restart);
  restart();
  return {
    draw(ctx: CanvasRenderingContext2D) {
      ctx.putImageData(image, 0, 0);
    },
    stop() {
      cancelAnimationFrame(frame);
      reduced.removeEventListener("change", restart);
    },
  };
}

let animation: ReturnType<typeof animate> | undefined;

export function SiriOrb({ active }: { active: boolean }) {
  const ref = useRef<HTMLCanvasElement>(null);
  useLayoutEffect(() => {
    const ctx = ref.current?.getContext("2d");
    if (!ctx) return;
    views.add(ctx);
    if (animation) animation.draw(ctx);
    else animation = animate();
    return () => {
      views.delete(ctx);
      if (views.size === 0) {
        animation?.stop();
        animation = undefined;
      }
    };
  }, []);
  return <canvas ref={ref} width={size} height={size} data-active={active || undefined} aria-hidden="true" />;
}
