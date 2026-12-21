# 01: Vite workspace and editor package contract

**What to build:** A React host can mount a typed VibeOffice editor package, and the Vite workspace can build the standalone and distributable package entry points.

**Blocked by:** 00: Direct editor-engine mount foundation (complete).

**Status:** complete

**Package contract acceptance:** `npm run test:packed` installs four real npm tarballs offline outside the workspace. The host fixture compiles with strict TypeScript NodeNext in an ESM consumer without workspace paths or skipLibCheck. All editor frames render via public imports, all stylesheet exports resolve, and every runtime manifest script and external stylesheet exists. Workspace 47/47 and the packed consumer pass. Together with #00 sequential mount/dispose, these cover the seven criteria below. The static compatibility assets are still shipped; removing them and final delivery remain under #14 and #16–20, not claimed here.

- [x] The workspace contains the requested Wordx, Excelx, and PPTX package boundaries plus one shared package.
- [x] New React-facing APIs use strict TypeScript, explicit public types, and generated declaration files.
- [x] React and React DOM are peer dependencies of the editor packages.
- [x] A minimal host fixture can import and mount each package without relying on the VibeOffice Start Center.
- [x] Vite can build the package artifacts and standalone entry points without adding runtime server requirements.
- [x] The existing JavaScript document engines remain available through typed interfaces without an iframe or nested browsing context.
- [x] Each editor engine can mount and dispose inside a React-owned host container without an iframe or nested browsing context.

## Comments

- 2026-11-15: Acceptance audit confirms the typed `EditorMount`/`EngineRuntimeOptions` seam exposes the existing engines without an iframe, and the production package/suite checks mount each editor into a React-owned container, dispose it, and switch sequentially among all three. The direct-shell container-ownership regression also confirms mount/unmount preserves host-owned siblings. `npm run typecheck`, `npm run build:apps`, `node tools/quick.mjs` (all 9 groups), focused `tests/ui/react-host-packages.test.mjs`, and `git diff --check` pass. This resolves only the typed seam and mount/dispose criteria; `#01` remains in progress because its foundation depends on the still-open full runtime/module migration and singleton isolation.

- 2026-11-15: The consumer-style Vite host now forwards missing legacy asset paths back to Vite, so package aliases such as `/wordx/src/index.ts` no longer get intercepted as old engine files. Added middleware regression coverage; the production package contract remains incomplete because engine runtime assets and state are still legacy/global.
- 2026-11-14: The typed direct-host bridge accepts explicit classic-script exclusions and records which ordered scripts it loads. PPTX now consumes this seam to avoid loading its package-owned Ribbon definition; production and workspace tests cover the package registration and exclusion. Broader engine assets/modules still load from the public compatibility bundles, so both runtime-migration acceptance items remain open.

- 2026-11-12: The packages now expose a typed same-document direct-engine mount bridge and browser coverage confirms clean unmounts for all three editors. The legacy engines are still loaded from their public HTML/script bundles and share mutable global state, so the acceptance items remain unchecked until those engine interfaces and lifecycle boundaries are genuinely isolated.
- 2026-11-12: Updated the independent host fixture to select and mount one editor at a time, matching the current single-engine-per-document boundary. Chromium verified Wordx → Excelx → PPTX → Wordx switching with exactly one mounted engine root at each step and no console errors. The fixture wraps its controls in the shared `VibeOfficeProvider`; full engine isolation and moving the legacy runtime into package source remain outstanding.
- 2026-11-12: The Vite React suite and standalone packages now expose new-brand engine routes. Added a production browser regression which serves each package's built `standalone/` directory independently and confirms its React shell plus corresponding document engine mount without iframe or external requests (3/3). Suite package/browser checks and standalone builds pass; legacy source modules still need migration into the package trees.
- 2026-11-17 follow-up: The Vite plugin now generates per-app runtime manifests for suite and standalone outputs; direct React hosts consume the normalized manifest URL even when the engine URL has launch query parameters. Production builds, strict typecheck, external-host checks for all three packages, full quick (12/12 groups), and diff validation pass. This improves asset packaging but does not replace the classic compatibility modules or global engine namespace, so this ticket remains in progress.
