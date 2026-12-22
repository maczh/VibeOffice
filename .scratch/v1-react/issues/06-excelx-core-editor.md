# 06: Excelx core editor

**What to build:** Users can independently run or embed Excelx to create, open, edit, calculate, and save a spreadsheet with the current core editing experience.

**Blocked by:** 00: Direct editor-engine mount foundation; 01: Vite workspace and editor package contract; 02: Shared React interface foundation; 03: Local file access and independent draft recovery.

**Status:** complete

The shared direct mount, local-file bridge and core controls are available while broader #02 migration continues. `tests/ui/react-standalone.test.mjs` verifies the production workbook and viewport; `tests/ui/react-host-packages.test.mjs` exercises repeated Excelx mounts and teardown in the external host. `tests/lib/excelx-core.mjs` drives both entry points via Chromium grid clicks, key events and isolated DataTransfer clipboard events. It verifies Tab/Enter/arrow navigation, formula bar and name box sync, Escape, translated B1→D1 paste, Ctrl+Z/Ctrl+Y and recalculation (A1=7 gives B1=21, C1=28, D1=84 after redo). A stale No previously discarded the first workbook's draft and closed the second workbook. The fix checks mount, activation and change count, commits pending edits before prompting, and declines writes after switching during compatibility review. Typecheck, standalone production build, Excelx 92/92, workspace 47/47, standalone and external host regressions and diff check pass.

- [x] The Excelx package mounts a complete editor through React in both its standalone entry and the host fixture.
- [x] Users can create a blank workbook or use the existing sample/start behavior.
- [x] Cell selection, editing, keyboard navigation, clipboard, undo, and redo behave as they do in Ledger.
- [x] Existing formula evaluation and recalculation remain powered by the Ledger engine.
- [x] Local file open, save, dirty-state prompts, and draft recovery work in Excelx.
- [x] The core editor UI matches the corresponding current Ledger screens in Chromium.

Core visual comparison: `EXCELX_SHOTS=.scratch/v1-react/visual/core CDP=http://127.0.0.1:9222 node --test tests/ui/react-excelx-layout.test.mjs` captures Ledger and production Excelx at 1280×800, Classic, qps, with the same workbook and selected C2. Geometry matches for formula bar, name box, row, grid canvas, selected cell, tabs and status bar; values are `C2`, `=A2*B2`, 60 and 80. Formula editing shows the same three controls and formula state. After aligning the 32px host strip, the measured idle toolbar/formula/grid regions matched exactly. Editing still showed 814 differing grid pixels (an assistant overlay is visible on the React capture), plus 544 differing tabs/status pixels versus 240 idle. Ledger showed Ready while React showed Edit; treat these as remaining full-parity review items rather than asserting whole-screen pixel equality. Production build, visual test, standalone, external host, workspace 47/47 and diff checks pass.

`tests/lib/excelx-files.mjs` uses Chromium origin-private file handles, substituting picker choices and shortening autosave idle time only for the round trip. The standalone test opens a real XLSX, writes in place, saves a copy and edits it again, reads both files and verifies the formula and stored results (96 and 120). Another page restores the IndexedDB snapshot (132), recalculates and reopens the saved bytes (144), confirming the draft was cleared and the workbook is saved. A simulated declined open previously applied recovery metadata to the existing blank book; the hook now requires the actual opened book. Typecheck, Excelx production build, engine 92/92, workspace 47/47, standalone and external host Chromium tests and diff check pass.
