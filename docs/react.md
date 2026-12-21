# React packages

The React migration is split into four workspaces:

- `rshared/` contains the framework-neutral React package boundary: `OfficeApi`, online source/target types, browser file transfer helpers, the error boundary and shared Office-style chrome.
- `rword/` exports `RWord`, the Quire React entry point and its Vite library configuration.
- `rexcel/` exports `RExcel`, the Ledger React entry point and its Vite library configuration.
- `rpptx/` exports `RPptx`, the Lectern React entry point and its Vite library configuration.

Each package also exposes `./engine`, which contains its self-contained OOXML model/read/write/render primitives. The React engines and shared online/core services no longer depend on Vue packages.

Each editor accepts `src?: File | Blob | string | OnlineSource`. `string` is an HTTP GET source. `OnlineSource` supports WebDAV, S3-compatible endpoints, presigned GET/PUT URLs and authenticated HTTP GET. `saveTo()` additionally accepts an HTTP multipart POST target. Local saves are delivered through `onSave` and `saveAs()` downloads a browser file.

The React chrome includes Office-style File/Edit/View/Insert/Format/Tools/Help menus, toolbars, Ribbon tabs, status bars, context menus, online-file dialogs, About dialogs, keyboard shortcuts and bounded undo/redo history. Quire includes Find/Replace; Ledger includes formula recalculation, sheet/row/column insertion; Lectern includes multi-slide text modeling, New Slide and a browser Slide Show preview.

```tsx
import { RWord, type OfficeApi } from '@voffice/rword'
import '@voffice/rword/styles'

const ref = useRef<OfficeApi>(null)
return <RWord ref={ref} fileName="Letter.docx" onSave={(blob, name) => { /* persist */ }} />
```

Run a package with `npm run dev -w rword`, `npm run dev -w rexcel` or `npm run dev -w rpptx`. Run the integrated host with `npm run dev:react`. Build libraries with `npm run build -w rword` (and the matching package). `npm run build` builds all React workspaces, including the integrated host; `npm run build:react` is an alias.

`npm run typecheck` checks the React sources. `npm run test:react` builds all five workspaces and runs eighteen tests: public exports, online connector request fixtures, DOCX/XLSX/PPTX round trips, Lectern image media, selected DOCX properties, numbering definitions and worksheet reference shifts. Export checks do not exercise component refs or editor commands.

## Replication progress (2026-12-20)

The reference is the classic implementation under `public/`. A matching command ID or toolbar icon is not evidence of equivalent editing behavior. For each task check real input, the resulting model, and save/reopen where applicable.

- [x] Quire: make each document column the editing host, retain the caret when typing, store the previous snapshot with its action label (100 steps), and synchronize undo/redo buttons, menus and shortcuts. Verify redo invalidation and newest-first multi-step undo. Show view, document map, marks and revision toggles.
- [x] Restore the Quire `OfficeApi` ref. Manually verified opening a generated DOCX through the integrated host file input, then creating a blank Quire document from Start Center.
- [x] Quire input: tested splitting/joining paragraphs, deleting cell text and retaining adjacent runs through DOCX save/reopen. Replace and Replace All now edit text spans instead of rebuilding a plain-text document. List actions update the model and write missing numbering definitions.
- [x] Quire chrome: bind selection, table, basic character formatting, alignment and list predicates to menu/toolbar state. Test changing selection between the heading and a table cell.
- [x] Host: React 19.2 Activity preserves inactive editors while suspending shortcuts. Route opens after mounting the target, prompt before replacing dirty documents from Start Center, and reselect local recent files rather than storing their bytes. Verified all three downloads and cross-editor file routing.
- [x] Ledger: canvas grid, formula input, sheet tabs, selection, navigation, undo/redo and styled cells. A downloaded two-sheet XLSX retained the second sheet, merged region, neighboring styled cells and formula. CSV/TSV imports save as XLSX. The initial viewport supports at least 200 columns and 2,000 rows, extending to populated cells.
- [x] Lectern: per-slide and per-text-shape editing with model snapshots, SVG layout preview, selection, dragging and inserting text boxes. Verified downloaded slide coordinates and mixed run formatting, a connector and a second slide. F5/Shift+F5 and arrow keys drive a slide-at-a-time preview; raw unsupported shapes remain placeholders.
- [ ] P1 — Quire: complex tables remain. Header/footer now has a simplified editable mode, read-only command parity is tightened across mutations, and plain-text clipboard paste has a browser regression with undo. Image selection tracks the clicked picture and contrast, brightness, rotation and reset commands update only that model image; DOCX transform preservation is still open. Validate editing across page boundaries and list continuation. Check cross-run replacements with hyperlinks and mixed formatting.
- [x] Ledger: row/column insertion updates supported A1 formulas, ranges, mixed absolute markers and references on other sheets. Unsupported formulas or an overflow cancel the operation without committing the clone.
- [ ] P1 — Ledger: frozen pane model round-trip and Canvas overlay rendering for frozen rows/columns are covered; name-box and Ctrl+boundary navigation now jump across large sheets, while structured references remain.
- [x] Lectern: Chromium tests drag and resize a title, insert and resize a picture, rotate it 90°, undo/redo, resize again with a fixed opposite corner, and reopen the download. Delete edits text in the textarea and removes a selected object from the canvas or shape selector.
- [x] Lectern: placeholder type/index and whole transforms inherited from layout or master are covered by package tests. Text edits keep inherited bounds, geometry edits override them, and exports without the source package materialize the resolved bounds.
- [x] Lectern: empty title, subtitle, body and object placeholders offer editor-only prompts. Chromium exercises a title without a text body, slide show, input, undo/redo and save/reopen.
- [x] Lectern text: master text groups, master/layout placeholder lists, shape list levels, paragraph defaults and direct runs cascade into the editor, slide show and static preview. Supports alignment, basic bullets, size, bold, italic, underline, Latin theme fonts and scheme colors. Same-package saves retain inherited styles and direct theme references.
- [x] Lectern backgrounds: slide, layout and master solid fills resolve theme color maps and solid background style references. Same-package saves preserve the original background XML; standalone exports use resolved RGB.
- [x] Lectern Picture Format: flip horizontally/vertically, reset orientation, adjust brightness/contrast, toggle grayscale and reset corrections. Browser tests cover undo, CSS previews, downloaded DrawingML and unchanged image bytes. CSS filters approximate Office corrections.
- [ ] P1 — Lectern: partial transforms, complex list numbering, East Asian theme fonts, gradient and picture backgrounds, crop editing and external Office validation remain.
- [x] P2 — Add local-fixture request tests for HTTP, WebDAV, presigned PUT, multipart POST and S3 SigV4/list. Large-document history costs and bundle splitting remain open.

After `npm run test:react`, run `node tools/react-ui.mjs` with `agent-browser` installed. It starts local Vite servers on ports 5194–5197 and runs seven Chromium tests for Quire, Ledger, Lectern and the integrated host. Set `AGENT_BROWSER_EXECUTABLE_PATH` to the local Chrome executable when needed. These tests reopen downloads with the React engines; they do not certify acceptance by external Office applications.

The three React packages now own their DOCX/XLSX/PPTX readers and writers for real file open/save. The component API accepts complete WebDAV/S3/presigned/HTTP source objects, including credentials and S3 region; `OnlineSourceDialog` covers interactive WebDAV/S3/presigned/HTTP POST configuration. The original `public/` implementation remains the reference implementation; this branch contains only React component workspaces.
