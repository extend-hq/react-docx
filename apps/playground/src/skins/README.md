# Playground skins

The theme menu changes the React playground and its assistant. The public packages and document format are unchanged. Open the playground with `?skin=glass`, `?skin=win98`, `?skin=material`, `?skin=aqua` or `?skin=terminal` to share a particular look. Removing the parameter restores Default and its saved light or dark preference.

The wrapper sets the skin on the page root so portalled controls use the same colors. Keep the editor and chat mounted when changing the name. The symbol slot mounts the original sprite player only in Default.

## Liquid Glass

[Liquid Glass UI](https://liquidglass.onemorethink.dev/docs) supplies the renderer. The playground loads it on demand. Buttons, fields, menus, popovers and dialogs use GlassLayer. Ribbon tabs use GlassLens. Switches, checkboxes and the zoom slider use the control renderer, springs and lens optics with the existing Base UI controls. Base UI keeps focus, keyboard input, labels and value changes. The CSS controls remain visible until the canvas has rendered and when WebGL2 or transparency is unavailable.

The vendored subset in `liquid-glass` comes from the [upstream registry](https://liquidglass.onemorethink.dev/r/liquid-glass.json). Its MIT license is included. Local changes remove usage comments and mark control canvases ready after their first draw. The Golden Gate wallpaper is original generated artwork.

Run `pnpm exec playwright test tests/visual/fidelity-smoke.spec.ts` from the repository root to check editing, switching themes, zoom and proposal review.
