import { useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import desktop from "./golden-gate.webp";

type WindowMode = "window" | "zoom" | "minimized" | "closed";

export function MacWindow({ title }: { title: string }) {
  const lights = useRef<HTMLSpanElement>(null);
  const restore = useRef<HTMLButtonElement>(null);
  const [mode, setMode] = useState<WindowMode>("window");
  const small = mode === "minimized" || mode === "closed";
  useLayoutEffect(() => {
    const header = lights.current?.closest("header");
    const parent = header?.closest<HTMLElement>("[data-playground-host]");
    if (!parent || !header) return;
    parent.dataset.windowMode = mode;
    if (small) restore.current?.focus({ preventScroll: true });
    return () => {
      delete parent.dataset.windowMode;
    };
  }, [mode, small]);

  useLayoutEffect(() => {
    const header = lights.current?.closest("header");
    const parent = header?.closest<HTMLElement>("[data-playground-host]");
    if (!parent || !header || small) return;
    const pane = header.parentElement!;
    const draggable = (e: MouseEvent) =>
      e.target instanceof Element && !e.target.closest("button,a,input,select,[role=switch]");
    const zoom = (e: MouseEvent) => {
      if (draggable(e)) setMode(mode === "zoom" ? "window" : "zoom");
    };
    let origin: { x: number; y: number } | undefined;
    const start = (e: PointerEvent) => {
      if (mode !== "window" || !e.isPrimary || e.button !== 0 || !draggable(e)) return;
      header.setPointerCapture(e.pointerId);
      const rect = pane.getBoundingClientRect();
      origin = { x: e.clientX - rect.left, y: e.clientY - rect.top };
    };
    const place = (x: number, y: number) => {
      const bounds = parent.getBoundingClientRect();
      const left = bounds.left + (bounds.width - pane.offsetWidth) / 2;
      const floating = getComputedStyle(parent);
      const centerX = left + (parseFloat(floating.paddingLeft) - parseFloat(floating.paddingRight)) / 2;
      const centerY =
        bounds.top +
        (bounds.height -
          pane.offsetHeight +
          parseFloat(floating.paddingTop) -
          parseFloat(floating.paddingBottom)) /
          2;
      const boundedX = Math.max(bounds.left + 2, Math.min(bounds.right - pane.offsetWidth - 2, x));
      const boundedY = Math.max(bounds.top + 2, Math.min(bounds.bottom - pane.offsetHeight - 2, y));
      parent.style.setProperty("--window-x", Math.round(boundedX - centerX) + "px");
      parent.style.setProperty("--window-y", Math.round(boundedY - centerY) + "px");
    };
    const move = (e: PointerEvent) => {
      if (!origin || !header.hasPointerCapture(e.pointerId)) return;
      place(e.clientX - origin.x, e.clientY - origin.y);
    };
    const stop = () => {
      if (!origin) return;
      origin = undefined;
      for (const node of parent.querySelectorAll("[data-mac-surface]"))
        node.dispatchEvent(new Event("glass-measure"));
    };
    const center = () => {
      parent.style.removeProperty("--window-x");
      parent.style.removeProperty("--window-y");
    };
    header.addEventListener("dblclick", zoom);
    header.addEventListener("pointerdown", start);
    header.addEventListener("pointermove", move);
    header.addEventListener("lostpointercapture", stop);
    window.addEventListener("resize", center);
    return () => {
      header.removeEventListener("dblclick", zoom);
      header.removeEventListener("pointerdown", start);
      header.removeEventListener("pointermove", move);
      header.removeEventListener("lostpointercapture", stop);
      window.removeEventListener("resize", center);
      center();
    };
  }, [mode, small]);

  return (
    <>
      {createPortal(
        <>
          <img data-desktop="" src={desktop} alt="" draggable={false} />
          {small && (
            <button type="button" data-restore={mode} ref={restore} onClick={() => setMode("window")}>
              <svg width="20" height="22" viewBox="0 0 20 22" fill="none" aria-hidden="true">
                <path
                  d="M4 1h8l5 5v13a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V3a2 2 0 0 1 2-2Z"
                  fill="white"
                  stroke="#0002"
                />
                <path d="M12 1v5h5M5 10h9m-9 3h9m-9 3h6" stroke="#1378ed" strokeWidth="1.3" />
              </svg>
              {title}
            </button>
          )}
        </>,
        document.body
      )}
      <span ref={lights} data-traffic-lights="" role="group" aria-label="Window">
        <button
          type="button"
          aria-label="Close window"
          title="Close window"
          onClick={() => setMode("closed")}
        >
          <span>×</span>
        </button>
        <button
          type="button"
          aria-label="Minimize window"
          title="Minimize"
          onClick={() => setMode("minimized")}
        >
          <span>−</span>
        </button>
        <button
          type="button"
          aria-label={mode === "zoom" ? "Restore window" : "Zoom window"}
          title="Zoom"
          onClick={() => setMode(mode === "zoom" ? "window" : "zoom")}
        >
          <span>⤢</span>
        </button>
      </span>
    </>
  );
}
