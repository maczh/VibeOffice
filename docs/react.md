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

`npm run typecheck` checks the React sources. `npm run test:react` builds all five workspaces and runs 39 tests: ordered writes, GET-only saves, public exports, online connector request fixtures, DOCX/XLSX/PPTX round trips, Lectern image media, selected DOCX properties, numbering definitions and worksheet reference shifts. Export checks do not exercise component refs or editor commands.

## Replication backlog (2026-12-22)

Compare the same input and gestures in the classic app and the React host. For each workflow record command availability, cancellation, rendered result, model and history, saved package contents and reopened state. Test the previous behavior before changing it. A check below applies only to the named scenarios, not the entire module. Function similarity is a search aid, not a completion percentage.

| Priority | Reference → target | Remaining acceptance work |
|---|---|---|
| P0 | Three `public/*/js/app.js` file flows → shared file session, three editors, Start Center | Protect unsaved changes from replacement; test cancellation, failure, overlapping opens and saves, edits during I/O, read-only sources, recent files and recovery. Distinguish an export from saving the original. |
| P0 | Classic package writers → React engines | Compare same-format saves part by part. Preserve unknown content, relationships, styles and IDs across insert/delete/reorder, undo and second save. Check real files in Office and LibreOffice before sign-off. |
| P1 | Quire commands → RWord | Verify style names and selection, multi-table row/column operations and drawing, page boundaries, list continuation, mixed runs, headers and picture transforms. |
| P1 | Ledger commands → RExcel | Verify format toggles on normal and frozen cells, range edits, manual calculation, structural changes, charts and formula behavior after reopen. |
| P1 | Lectern commands and slideshow → RPptx | Verify presentation navigation and blank screens, selection-aware character formatting, shape fill, duplicate slides with dependent parts, notes, transitions and media. |
| P2 | Suite and secondary formats → integrated host | Inventory import/export formats, template and recent-file behavior, offline availability, accessibility, localization, performance and shortcuts. Expose unsupported commands as unavailable until implemented. |

## Verified scenarios and known limitations

- [x] Ordinary saves serialize writes per editor session and skip stale queued versions. Replacement invalidates pending results and prevents stale Save As downloads but cannot retract a write already sent. GET-only presigned sources use the host save callback or download. Explicit exports are separate.
- [x] Lectern supports bold, italic and underline from Format, Home and Ctrl+B/I/U. Chromium checks continuous typing, a cross-paragraph selection, mixed styles, undo/redo and PPTX reopening. Shape Fill supports solid colors and No Fill on editable text shapes; solid fill, cancellation and undo are tested.
- [x] Ledger F9 and Shift+F9 both recalculate the workbook, matching the classic commands rather than providing sheet-only calculation. Range formatting keeps each cell’s other style attributes; the current implementation limits one operation to 100,000 cells.

- [x] All three editors await `onSave`. Returning `false` cancels; rejection reports an error and keeps unsaved changes. Edits made during a save stay dirty. A slower earlier open cannot replace the latest open. Internal New asks before discarding changes. Imperative replacement remains the host’s responsibility; this is not the classic multi-document window manager or its three-way Save/Discard/Cancel prompt.
- [x] Quire's Heading 2 dropdown writes `Heading2` rather than `Normal`; undo restores the previous DOCX paragraph style. Ledger Ctrl+U changes grid pixels, undo restores them and Ribbon underline survives XLSX reopening alongside bold.
- [x] Lectern B/period and W/comma toggle black and white screens; stepping while blank restores the same slide. Ctrl+M inserts after the active slide. Insert → Duplicate Slide supports modeled shapes and images with layout inheritance and independent editing. Raw objects and relationships other than images and layouts (including notes) block duplication.
- [x] Lectern insertion and reordering preserve existing slide identities, presentation-level settings, unrelated relationships and layout links in tested packages. Removing orphaned parts, copying dependent notes/charts and comprehensive preservation of slide XML remain outstanding.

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
- [x] Lectern text: resolve major/minor East Asian theme fonts via Hans, Hant, Jpan and Hang, retain language and theme references, and export resolved faces. Actual glyphs depend on installed fonts. Custom bullet characters and basic decimal, alphabetic and Roman numbering support start values and nested levels within a text box.
- [x] Lectern backgrounds: linear gradients with theme stops and alpha, plus stretched embedded pictures from slide, layout, master or theme relationships. Same-package saves keep inherited backgrounds; detached exports write resolved stops or copy image bytes and rebind relationships.
- [x] Lectern Picture Format: Crop and Reset Crop edit source percentages on four sides within the existing frame. Chromium covers invalid totals, preview, reset, undo and downloaded pictures with rotation, flips and corrections.
- [x] Lectern placeholder transforms: merge position, size, rotation and flips independently across master, layout and slide. Explicit zero and false override inherited values. Same-package edits write only direct and changed components; detached saves materialize bounds.
- [x] Lectern paragraphs: inherit margins, first-line and hanging indents, justification, line spacing and before/after spacing. Point and percentage values survive save/reopen; percentage layout uses browser line metrics, not exact PowerPoint typography.
- [x] Lectern Design: preview, crop and reset stretched picture backgrounds. An edit overrides only the active slide, reuses embedded media and leaves layout, master and theme backgrounds unchanged. Undo/redo, download and reopening are covered.
- [x] Lectern tabs and fixed spacing: Tab inserts a literal tab in the text editor. Custom left, center, right and decimal stops and default intervals survive PPTX round trips. Chromium checks a 192px stop and a 15pt line containing 28pt text. Tab fields use grid positioning. Browser Canvas measures each styled run and skips conflicting left, right, center and decimal stops. Percentage line heights use maximum font ascent and descent. Without a browser, static HTML uses nominal stops and estimated percentage heights.
- [x] Lectern path gradients: circle, rectangle and shape backgrounds resolve theme stops, alpha and fill-to rectangle centers. Shape paths use the rectangular slide boundary; extended focus regions are approximated by their centers.
- [x] Lectern background tiles: use explicit fill DPI, then PNG pHYs or JPEG EXIF (falling back to JFIF) resolution per axis, otherwise 96 dpi. Source crop, scaling, offsets, anchoring and alternating flips apply after sizing. Stretched backgrounds compose positive and negative fillRect offsets with source cropping.
- [x] Picture Format and Design provide transparency steps and a black-and-white toggle. Existing DrawingML thresholds are retained; new binary effects use 50%. Reset Corrections leaves opacity intact. CSS filters approximate Office effects.
- [x] Lectern tab fields wrap inside the available text box and move subsequent fields to a new grid row when necessary. Decimal alignment uses the run language, with German, English and Arabic fixtures. With no language, the last separator is a heuristic.
- [x] JPEG tiles use EXIF resolution in inches or centimeters ahead of JFIF when fill DPI is absent. Cropping tiled backgrounds updates the repeat period and preserves offsets, flips, opacity and source media. Browser checks include reset, undo, slide show and download.
- [x] Picture Format and Design offer Blue Duotone. The sRGB preview maps luminance between two colors. Same-package saves retain unchanged supported theme references; detached exports use resolved colors.
- [x] Lectern wraps Ribbon commands and supports custom shadow and highlight colors on pictures and backgrounds. Chromium checks button visibility, cancellation, apply, undo/redo and downloaded background colors.
- [x] Lectern resolves ordered luminance and saturation values, offsets and multipliers on scheme, RGB and system colors. Tests compare retained gradient XML and standalone RGB exports.
- [x] Picture saves bind media per slide without writing into history snapshots. Repeated saves of a shared picture reuse the media part and slide relationships.
- [x] Lectern numbering covers full-width, Thai and Devanagari digits and circled numbers 1–50. Chromium checks the circled 21 prefix in editing and slide show views; glyph availability depends on installed fonts.
- [x] Lectern matches the classic color engine on nine fixtures for hue, complement, inversion, grayscale and linear-light shade/tint. HSL and scRGB gradient stops support ordered alpha, alphaMod and alphaOff. Tests verify source XML retention, detached colors and a Chromium gradient sample.
- [x] Lectern resolves solid shape and outline colors independently. Changing a fill or outline width keeps untouched theme references in the source package; detached saves use RGB. Chromium checks the generated SVG in editor and slide show views.
- [x] Lectern preserves single, double and explicit no-strike values across two saves. Editor, slide show and static HTML combine strike with underline. Like the classic renderer, previews show double strike as a single line.
- [ ] P1 — Lectern: additional numbering schemes, embedded fonts, remaining color transforms and external Office validation remain.
- [x] P2 — Add local-fixture request tests for HTTP, WebDAV, presigned PUT, multipart POST and S3 SigV4/list. Large-document history costs and bundle splitting remain open.

After `npm run test:react`, run `node tools/react-ui.mjs` with `agent-browser` installed. It starts local Vite servers on ports 5194–5198 and runs ten Chromium tests for Quire, Ledger, Lectern and the integrated host. Set `AGENT_BROWSER_EXECUTABLE_PATH` to the local Chrome executable when needed. These tests reopen downloads with the React engines; they do not certify acceptance by external Office applications.

The three React packages now own their DOCX/XLSX/PPTX readers and writers for real file open/save. The component API accepts complete WebDAV/S3/presigned/HTTP source objects, including credentials and S3 region; `OnlineSourceDialog` covers interactive WebDAV/S3/presigned/HTTP POST configuration. The original `public/` implementation remains the reference implementation; this branch contains only React component workspaces.
