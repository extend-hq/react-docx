# Playground deployment

The [live playground](https://react-docx-playground.vercel.app) includes Office Agent Kit, so Extend deploys it from the private kit repository. Merging to `main` here does not change it.

Vercel deploys a preview of the `apps/playground` application for each other branch. Its build command runs `scripts/build-playground-vercel.sh`, which runs the playground build. The dependency lockfile is enforced.

`scripts/build-playground.mjs` copies the pinned `@extend-ai/pages` WASM runtime before building the viewer and application. The deployed playground therefore follows the deployed Git revision without requiring a viewer release. Published packages retain their own released code until a separate release is cut.

The build writes `/build-info.json` with the Git revision, parser package version, WASM SHA-256, and build timestamp. The application exposes this through its Build link. The build fails if the emitted WASM asset differs from the copied runtime. The manifest is served with `Cache-Control: no-store`; the WASM asset has a content-based filename.

Verify a preview by comparing the manifest revision with the commit, comparing its parser version with the pin in `packages/wasm/package.json`, and downloading its listed WASM asset to check the recorded hash.

The file picker, drag-and-drop paths, and viewer import validation accept DOC, DOT, DOCX, DOTX, DOCM, and DOTM. Import parses their document content. Downloads use the extension and MIME type of the retained OOXML package family; imported binary DOC/DOT is converted to DOCX. This does not promise lossless template or macro round trips, and macros are never executed.
