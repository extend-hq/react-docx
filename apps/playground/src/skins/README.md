# Playground skins

The theme menu changes the React playground and its assistant. Skins stay out of the public packages and saved documents. Open the playground with `?skin=glass`, `?skin=win98`, `?skin=material`, `?skin=aqua` or `?skin=terminal` to share a particular look. Removing the parameter restores Default and its saved light or dark preference.

The wrapper sets the skin on the page root so portalled controls use the same colors. Keep the editor and chat mounted when changing the name. The symbol slot mounts the original sprite player only in Default.

## Liquid Glass

[Liquid Glass UI](https://liquidglass.onemorethink.dev/docs) supplies the renderer. The playground loads it on demand. Buttons, fields and dialogs use GlassLayer. Ribbon tabs use GlassLens. Switches, checkboxes and the zoom slider use the control renderer, springs and lens optics with the existing Base UI controls. Base UI keeps focus, keyboard input, labels and value changes. The CSS controls remain visible until the canvas has rendered and when WebGL2 or transparency is unavailable.

The [menu](https://liquidglass.onemorethink.dev/docs/menu) and [select](https://liquidglass.onemorethink.dev/docs/select) use the shared GlassPopup simulation across their trigger and portal. Menus grow from the trigger. Selects stretch away and reveal their options in order. Both reverse on dismissal. The Quick timing targets 250 ms to open and 200 ms to close, independent of list length. The popups use viewport positioning so their glass can extend past the screen edge without making the page scroll. Keyboard and reduced-motion interactions skip the spring animation.

Menus follow the same opening spring as selects. The switch uses a separate spring fitted to the thumb travel of a macOS switch, settling in about 290 ms. Reduced motion makes the change immediate.

Liquid Glass and Aqua use the same neutral canvas as Default. In Liquid Glass, one animation loop draws a silver orb with a traveling light wave wherever the assistant appears. The wave responds to agent activity and stays still with reduced motion. The renderer draws the orb procedurally and uses no Apple assets or audio input.

The vendored subset in `liquid-glass` comes from the [upstream registry](https://liquidglass.onemorethink.dev/r/liquid-glass.json). Its MIT license is included. Local changes remove unused exports and usage comments, mark control canvases ready after their first draw, exclude editor content from popup snapshots and adapt the springs, option timing and exit animations to Base UI.

Run `pnpm exec playwright test tests/visual/fidelity-smoke.spec.ts` from the repository root to check editing, switching themes, zoom and proposal review.
