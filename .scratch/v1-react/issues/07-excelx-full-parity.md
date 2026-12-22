# 07: Excelx full feature and format parity

**What to build:** Excelx supports Ledger's remaining spreadsheet, formatting, data, chart, print, and file workflows with existing Office compatibility.

**Blocked by:** 00: Direct editor-engine mount foundation; 06: Excelx core editor; 18: Excelx full module migration and naming.

**Status:** in-progress

- [ ] Existing cell formats, tables, filters, charts, pivots, slicers, drawings, page setup, and other spreadsheet features remain available.
- [ ] Existing formulas and supported calculation behavior remain available.
- [ ] Existing supported input and output formats remain available with their current behavior.
- [ ] Existing templates and creation flows remain available.
- [ ] Saved files retain the existing preservation and loss-reporting behavior.
- [ ] Existing Excelx-visible workflows operate through the React package in standalone and embedded use.

## Comments

- `public/ledger/js/dialogs.js` marks the clicked Find All hit `on` before jumping to the cell. The React port jumped but lost selection on pointer exit (expected `$B$1`, got no selected row). `excelx/src/find-dialog.tsx` now tracks result identity and `find-dialog.css` applies the theme selection colors. `tests/lib/excelx-core.mjs` verifies real pointer hits on B1 then D1, corresponding grid selection, a single highlighted row with a distinct background away from hover and reset on another Find All. Standalone and external host Chromium tests pass.

- 2026-11-13: Added production React-suite coverage that creates a real XLSX from the mounted Excelx workbook, reopens it through the local-file API, and verifies sheet ordering plus two formula/result pairs survive. The React suite passes. This is a focused file-workflow check only; the full parity criteria remain open behind tickets 00, 06, and 18.
