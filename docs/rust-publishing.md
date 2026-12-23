# Updating the parser runtime

The Rust parser and its WASM bindings are maintained in Office Kit and published to npm as [`@extend-ai/pages`](https://www.npmjs.com/package/@extend-ai/pages). React DOCX copies that package's WASM into the browser module it ships, so building the viewer needs no Rust toolchain and applications install only the viewer.

`packages/wasm/package.json` pins an exact version. To adopt a new one, change the pin and run:

```sh
pnpm install
pnpm run build
pnpm run typecheck
pnpm run test:unit
```

Commit the lockfile with the regenerated bindings, WASM binary, build information and notices. The published viewer includes the package version and WASM hash as `dist/rust-runtime-build-info.json`.

To try an unpublished parser, build the `pages` package in an Office Kit checkout and point the pin at it with a `file:` path. Do not commit that path.
