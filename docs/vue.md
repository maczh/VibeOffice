# VibeOffice — Vue 3 component rewrite

This branch (`v1-vue`) carries a second front end for the suite: the three apps rebuilt as
**Vite + Vue 3 + TypeScript** components, in `vword/`, `vexcel/` and `vpptx/`. The original
classic-script apps under `public/` are untouched and keep working as before; nothing here is
loaded by them. The desktop (Tauri) code is not part of this rewrite — these components are
pure browser front ends.

The rewrite reuses the suite's *design* (Office-2003 chrome, the three looks, the OOXML
preservation rules) but the code is new: TypeScript engines, Vue components, Composition API
with `<script setup>`. The shared chrome CSS (`looks.css`, `ui.css`) is carried over unchanged
so the components look like the original apps.

## Directory layout

| Directory | Responsibility |
|---|---|
| `voffice-shared/` | Everything the three components share: the ZIP/XML/OPC engines, the online-file connectors (WebDAV, S3, HTTP), the Office-2003 UI kit (menus, toolbars, dialogs, ribbon, status bar, task pane), the looks, icons, i18n `t()`, and the common component contract (`api.ts`). Published as `@voffice/shared`. |
| `vword/` | **VWord** — the word processor (Quire). Document model, DOCX read/write, paginated layout, editing. Published as `@voffice/vword`. |
| `vexcel/` | **VExcel** — the spreadsheet (Ledger). Workbook model, canvas grid, formula engine, XLSX/CSV read/write. Published as `@voffice/vexcel`. |
| `vpptx/` | **VPptx** — the presentation editor (Lectern). Slide model, PPTX read/write, shape rendering/editing, slideshow. Published as `@voffice/vpptx`. |
| `playground/` | A host app that runs all three components together on one page (tabbed), demonstrating integration, the shared look switch, and host-side open/save handling. Not published. |

Each app package has the same shape:

```
vword/
  src/
    VWord.vue          # the root component (chrome + editing surface)
    index.ts           # public entry: exports the component + a Vue plugin
    engine/            # TypeScript engines (model, read, write, layout, …)
    styles/app.css     # the app's own chrome CSS (from the original index.html)
  dev/                 # standalone dev harness (main.ts + App.vue)
  index.html           # standalone dev entry
  vite.config.ts       # library build + dev server
  tsconfig.json        # typecheck (includes shared sources)
  tsconfig.build.json  # declaration emit for the published types
```

## The component contract

Every office component implements the same interface, defined in
[`voffice-shared/src/api.ts`](../voffice-shared/src/api.ts). A host drives a component through
**props in, events out, methods on a template ref**.

### Props (`OfficeProps`)

| Prop | Type | Meaning |
|---|---|---|
| `src` | `string \| File \| Blob \| OnlineSource` | A file to open on mount: a local `File`/`Blob`, an `http(s)` URL, or a typed online source. Omit for a blank document. |
| `fileName` | `string` | Name to show/save as when `src` carries none. |
| `look` | `'classic' \| 'paper' \| 'paper2016'` | The chrome look. Defaults to the stored suite setting. |
| `readonly` | `boolean` | Open for viewing only. |

### Events (`OfficeEmits`)

| Event | Payload | When |
|---|---|---|
| `ready` | — | The component mounted and its first document is loaded. |
| `change` | `dirty: boolean` | The document's dirty state changed. |
| `save` | `blob: Blob, name: string` | The user saved and the component produced the file; the host keeps it (e.g. downloads it). |
| `error` | `err: Error` | An open/save/edit failure the host should surface. |
| `open-request` | — | The user chose *File ▸ Open*; the host should show its own picker and call `open()`. |
| `save-request` | — | The user chose *Save As* with no writable source; the host should call `saveAs()`/`saveTo()`. |

### Methods (`OfficeApi`, via `defineExpose` / template ref)

| Method | Returns | Meaning |
|---|---|---|
| `open(input, name?)` | `Promise<void>` | Open a `File`/`Blob`, a URL string, or an `OnlineSource`. |
| `newDocument()` | `void` | Start a blank document. |
| `getBlob()` | `Promise<Blob>` | The current document as a file, in the format it was opened in. |
| `save()` | `Promise<void>` | Write back to the source it came from when writable; otherwise emit `save`/`save-request`. |
| `saveAs(name?)` | `Promise<Blob>` | Produce the file (and download it in the standalone harness). |
| `saveTo(target, name?)` | `Promise<void>` | Save to an explicit online `SaveTarget`. |
| `name` / `dirty` | `string` / `boolean` | Read-only state. |

## Online files

Opening and saving remote files is a first-class feature, handled by shared connectors in
[`voffice-shared/src/online/`](../voffice-shared/src/online/). All requests run in the browser;
the remote server must allow the page's origin via CORS. Credentials never leave the page.

| Source / target `kind` | Open | Save | Notes |
|---|---|---|---|
| `webdav` | `GET` | `PUT` | Basic (`username`/`password`) or `token` (Bearer). `listOnline` does `PROPFIND`. |
| `s3` | `GET` | `PUT` | AWS Signature V4 signed in-browser with Web Crypto (`accessKeyId`/`secretAccessKey`, optional `sessionToken`). Works with AWS S3, MinIO, etc.; `forcePathStyle` for path-style addressing. `listOnline` does ListObjectsV2. |
| `presigned` | `GET url` | `PUT putUrl` | No credentials in the front end; the host's backend mints the URLs. Read-only without `putUrl`. |
| `http` | `GET` | — | Plain download; honours `Content-Disposition` filename. |
| `post` | — | `POST` | Multipart upload to an endpoint (`field`, extra `fields`). |

Helpers: `fetchOnline(source)`, `saveOnline(target, blob, name)`, `listOnline(source, pathOrPrefix)`.
The shared `VoOnlineDialog` component collects these fields from the user and emits a typed
source/target; each app's *File ▸ Open from Online… / Save to Online…* uses it.

## Running

Install once at the repo root (npm workspaces):

```bash
npm install
```

### Each component on its own

```bash
npm run dev:word     # vword standalone  (vite dev server)
npm run dev:excel    # vexcel standalone
npm run dev:pptx     # vpptx standalone
```

Each serves its `index.html` → `dev/main.ts`, which mounts the component full-viewport and wires
`save` to a download and `open-request` to a file picker.

### All three together

```bash
npm run dev          # playground: tabbed host running VWord + VExcel + VPptx
```

### As a component package in another app

Build the libraries (each emits an ES module, a single stylesheet, and `.d.ts` types):

```bash
npm run build        # builds shared, vword, vexcel, vpptx, playground
```

Then in a host Vue 3 app:

```ts
import { createApp } from 'vue'
import { VWord } from '@voffice/vword'
import '@voffice/vword/styles'        // the chrome + app CSS (looks included)

createApp(App).component('VWord', VWord).mount('#app')
```

```vue
<template>
  <VWord ref="word" :src="file" look="paper2016"
         @save="onSave" @error="onError"
         @open-request="pickAndOpen" @save-request="saveAs" />
</template>

<script setup lang="ts">
import { ref } from 'vue'
import type { OfficeApi } from '@voffice/shared'
const word = ref<OfficeApi | null>(null)
function onSave(blob: Blob, name: string) { /* keep the file */ }
function onError(err: Error) { /* surface it */ }
async function pickAndOpen() { /* show a picker, then */ await word.value?.open(pickedFile) }
async function saveAs() { await word.value?.saveAs() }
</script>
```

Or install the whole plugin: `import VWordPlugin from '@voffice/vword'; app.use(VWordPlugin)`.
The same pattern applies to `VExcel` (`@voffice/vexcel`) and `VPptx` (`@voffice/vpptx`). Only
`vue` is a peer dependency; the shared core is bundled into each library.

Each package also exports its engines headlessly (no Vue, no DOM) under `./engine` — e.g.
`import { readDocx, writeDocx } from '@voffice/vword/engine'` — for server-side or test use.

Give the component a sized container (it fills `height: 100%`). Several components can share a
page — each keeps its own state and scopes its keyboard handling to its own root.

## Tests

```bash
npm run build                        # the tests import the built libraries
node --test voffice-shared/test/*.test.mjs   # core engines + online connectors
node --test tests/vue/engines.test.mjs       # headless app engines (via @voffice/*/engine)
node --test tests/vue/playground.test.mjs    # Chromium keyboard edits and three actual downloads
npm run typecheck                     # vue-tsc across the workspace
```

The online tests run the connectors against a local mock server; the S3 Signature V4 output is
cross-checked against an independent `node:crypto` implementation. The engine tests import each
app's headless `./engine` subpath export (no DOM): formula precedence/recalc, number formats,
XLSX/CSV/DOCX/PPTX round trips, and preservation of untouched parts.

A manual two-save check reopened nine outputs with independent readers: four XLSX files
(the two issue-22 workbooks, a filtered sheet and an XlsxWriter pivot), two DOCX files
(paragraph comments and revision decisions) and three PPTX files (charts, tables and notes).
All nine passed ZIP integrity, XML parsing and internal relationship target checks. openpyxl
matched values, merges, hidden rows and pivot counts; python-docx matched paragraphs, comment
authors, text and reference counts; python-pptx matched shape names, geometry and text frames.
Chart, embedded workbook, pivot, spreadsheet style and Word comment parts stayed byte-identical
across these extra saves. This checks package interoperability, not Office application acceptance.

A second run used nine edited fixtures, saving, reopening and saving again. All 18 outputs passed
ZIP, XML and relationship checks. Independent readers verified four spreadsheets (thread XML,
PivotTable aggregation, formula caches and chart ranges), three documents (simple field results,
revision markup and selection comment anchors) and two presentations (master background and
chart values matching the embedded XLSX). Changing a chart value alone changed only the chart
part and its embedded workbook. The formula fixture was calculated in America/Los_Angeles;
2020-01-01 produced serial 43831 and the formatted noon value was `2020-01-01 12:00:00`.

A further ten fixtures passed two save/reopen cycles (20 outputs). ZIP integrity, XML parsing
and internal relationship targets were checked on every output. Independent readers checked
native pivot records and the item visibility of a synthetic tabular slicer, paragraph mark
revisions, multi-paragraph comments, split field instructions, duplicated click effects,
layout and master placeholder geometry and reordered chart series with and without numeric edits.
Reordering alone changed only the chart XML. These checks do not exercise Excel refresh or
PowerPoint playback in the desktop applications.

The separate classic UI suite can fail `tests/ui/hyperlinks.test.mjs` in Lectern when the slide
show runs outside fullscreen: `.show` (z-index 5000) covers the body-level dialog (2000).
Chromium hit testing at the Close button returned `.sl-bg`; a tab-only `.show:not(:fullscreen)`
override to 900 let the test pass, including the context menu and Escape checks.

## Relationship to the original apps

The original `public/quire`, `public/ledger`, `public/lectern` remain the reference for behaviour
and format fidelity, and their compatibility corpora and tests still apply to them. This rewrite
reimplements the engines in TypeScript. It is a **working functional subset**, not a line-for-line
port: the core open/edit/save loop, the Office-2003 chrome and the three looks are reproduced, while
the originals' long tail of advanced features is not (yet) present. Coverage and gaps per app:

### VWord (`vword/`)

Implemented: DOCX read/write (paragraphs, runs with bold/italic/underline/strike/font/size/color/
highlight, hyperlinks, inline pictures, tables with merges/shading, lists, page size/margins, page
breaks, named styles); paginated Print Layout + Web Layout; contenteditable editing with
formatting (font and point-size controls apply to selected runs or subsequent typing; Font Color
opens preset swatches and a custom color picker below its toolbar button); find/replace; insert table/picture/hyperlink/symbol/date; undo/redo; word
count; zoom; print; the full menu/toolbar/ribbon chrome. Untouched source parts (numbering, media,
headers, …) are written back byte-for-byte. Insert → Header and Footer edits plain text in the
default header and footer. Complex and multi-section headers and footers are read-only. Print
Layout previews default text, not fields or separate first/even-page content. Pagination measures
blocks at the editing width with the same line height and list markers as the page. Body content
ends above both the bottom margin and the wrapped footer; a different first page omits that footer.
Section properties
and references survive body edits; exports use a fork of the original package.

Insert → Paragraph Comment anchors a multiline comment to the current nonempty body paragraph.
With ordinary body text selected, Ctrl+Alt+M or the same command anchors only the selection,
including text spanning differently formatted runs and multiple paragraphs.
Tools → Comments and Changes lists new and imported comments and inline insertions/deletions.
Simple text revisions can be accepted or rejected individually or together in one undo step. Simple fields show stored text;
field instructions, bookmarks and comment markers remain XML when editing the surrounding text.

Tools → Track Text Changes (Ctrl+Shift+E) records typing, deletion and replacements inside simple
body paragraphs. Local insertions are underlined; review deletions in Comments and Changes. Deleting
newly typed text cancels it. Review local changes before editing that paragraph with tracking off.
The toggle applies to the current editing session. Imported revisions must be resolved before tracking
more edits in their paragraph. Enter tracks a new paragraph mark. Backspace or Delete at a
boundary between matching simple paragraphs tracks its removal; the two paragraphs remain
visible until accepted. Deleting a locally inserted break cancels it. Review the ¶ entries
individually or together with text revisions. Formatting and tables are outside this tracking mode.

Tools → Update Fields (F9) refreshes unlocked, single-run results for PAGE, NUMPAGES
and FILENAME in body paragraphs using current print pagination and the document name. Only plain
codes and the MERGEFORMAT switch are supported. Both `fldSimple` and same-paragraph complex
fields with split instructions are supported. Nested fields retain their saved results.
Page numbers use sequential physical pages.

Gaps vs Quire: no general field calculation/mail-merge/RTF/Markdown/HTML I/O, no table or section change tracking, no
footnotes/endnotes/TOC, no rich header/footer editing, no spelling/grammar, no rulers, no SmartArt/
WordArt/charts, no mid-paragraph page splitting (paragraphs/tables stay whole on a page), no
multi-window. Complex unmodelable runs are kept as raw XML and shown as `[object]`.

### VExcel (`vexcel/`)

Implemented: XLSX read/write (cells, formulas, shared strings, styles: font/fill/border/alignment/
number-format, merges, column widths/row heights, freeze panes, conditional formatting (including
colour scales, data bars and icon sets), data
validation), cell comments/notes and hyperlinks with XLSX round-trip, embedded bar/line chart previews;
CSV/TSV import/export; canvas grid
with headers, selection, styled cells; cell + formula-bar editing; keyboard navigation; copy/cut/
paste (internal with relative-ref translation, and TSV); a formula engine (Pratt parser) with ~90
functions (SUM/AVERAGE/IF/VLOOKUP/INDEX/MATCH/SUMIF/COUNTIF/text/date/math/logic), dependency-ordered
recalc and circular-ref detection; number formats; conditional formatting (cell value, text, duplicates,
top/bottom, above/below average, a formula, colour scales, data bars and icon sets);
data validation (whole number, decimal, list with a drop-down, date, text length, a custom formula,
checked as the cell is entered, an Excel 2010 rule written back as one); defined names (workbook and
sheet scope, used by formulas, a relative reference taken from the cell that uses it); AutoSum; sort; insert/delete
rows/cols/sheets; undo/redo; zoom; gridlines toggle; print area, margins, orientation, scale,
centering, gridline/headings print options. Data → Filter (Ctrl+Shift+L) uses the selected header
and rows. Header buttons reopen a searchable list with blanks or a pair of AND/OR comparisons.
Show More displays another 200 values. Select All Search Results affects all matching values,
including those beyond the current page, and keeps other selections. Custom filters and the
conditional aggregates (COUNTIF/S, SUMIF/S, AVERAGEIF/S, MINIFS and MAXIFS) support `*`, `?`
and `~` escapes. Columns intersect. Reapply after changing values. Removing the filter restores manually hidden
rows; on import, XLSX's single hidden flag makes overlapping manual and filter hiding ambiguous.
Unsupported criteria stay read-only. Insert → Chart creates a clustered column or line chart
using the first row for series names and first column for categories. Double-click to edit the
title or set a new rectangular data range on the current sheet. Imported single-group charts with
string category and name references and numeric value references keep their series count and styles;
the new range updates their references and cached values. Change type/delete before reopening.
Existing drawing objects are retained when adding
charts. Insert → New Threaded Comment starts a conversation on a cell without a note. New threads
use native threaded comment and person parts without a legacy note fallback. Shift+F2 displays existing threaded comments, adds plain-text replies as a local author,
and resolves or reopens conversations. Editing another note preserves rich text in untouched notes.
Existing worksheet table definitions and table relationships are also preserved when the workbook is
edited and saved; worksheet protection settings are retained as well.
Worksheet properties, selections, split/frozen pane definitions, headers/footers, row and column
page breaks, and untouched advanced filter criteria and sort state survive same-package saves.
The grid uses each sheet's zoom, gridline and heading visibility, and skips hidden rows and columns
in hit testing and arrow navigation. Internal hyperlinks navigate within the grid; external addresses
are displayed for copying. Name Manager (Ctrl+F3) creates workbook or sheet names from a selection,
edits references and comments, and renames or deletes names. Renaming updates matching cell
formulas, other definitions, modeled conditional and validation formulas and internal links.
Choose a new spelling unused in any scope. Formula references accept quoted sheet names.
Shared A1 formulas expand into independent formulas when opened. Styled empty cells retain their
style. Sheet edits retain source part identities; saves use a fork of the original package so that
undo can restore a deleted sheet. Sheet renames update cell formulas, defined names and internal
hyperlinks and recognized chart series references; table definitions are not rewritten.
Formula results are cached in XLSX. External `[1]Sheet!A1` references use the workbook's embedded
sheet caches offline. When a referenced sheet cache is missing, a stored formula result can still
be displayed. External workbooks are never fetched.
The two issue-22 workbooks were saved and opened in openpyxl 3.1.5: both matched the original
cell values and dimensions, and all 41 merged ranges matched. Saving unchanged styles keeps
`styles.xml` byte-for-byte. After adding a formatted cell to each workbook, openpyxl found no
differences in the original cells' fonts, borders, fills, alignment, number formats or values.

Data → PivotTables and Slicers lists the current sheet's imported reports, fields, source ranges,
slicers and timelines. Select a report range to navigate to its saved results. Renaming the source
sheet updates local worksheet cache references. For refreshable local ranges, choose a new range
with the same headers to update all views sharing the cache and request a refresh on open in Excel.
Edit slicer and timeline captions without changing their cache names. A tabular slicer linked to
one local PivotTable row field with up to 500 text items can change its selection when both
stored item lists match. This updates the slicer and pivot item flags and requests refresh on
open. The saved grid stays unchanged. Simple single-row-field,
single-value PivotTables can change their calculation and preview an unfiltered local summary (sum,
count, numeric count, average, minimum or maximum). This leaves cached records and saved grid
values intact; the preview does not apply slicer selections or filters. For compatible two-column
caches, optionally save up to 100,000 nonblank text/number pairs without formulas as native cache
records. This keeps existing label indexes and requests a refresh on open; it does not regenerate
the saved PivotTable grid.

XLOOKUP and XMATCH support single-row or single-column data with forward and reverse linear searches,
exact or nearest matches and escaped wildcard patterns. XLOOKUP returns one scalar and supports
a fallback. XLSX exports include the `_xlfn.` prefix. TEXT uses the grid's format subset. Dates use
the 1900 serial system, including the fictitious day 60 when formatting dates.

Gaps vs Ledger: no full chart designer, no pivot layout or OLAP/timeline selection editing, no name updates in opaque parts,
no comment shape positioning, no external-workbook refresh,
limited array/formula edge cases. ROW/COLUMN support reference arguments; OFFSET accepts positive
sizes and INDIRECT accepts A1 or R1C1 ranges, including relative coordinates and quoted sheets.
Dynamic references recalculate on demand;
the evaluator limits materialized ranges to 1,048,576 cells. Print uses the browser's default sheet print.

### VPptx (`vpptx/`)

Implemented: PPTX read/write (slide size, shapes with EMU geometry/rotation, preset geometry, fill/
line, text paragraphs/runs, pictures, notes); ~20 preset shapes rendered as SVG; select/move/resize
with handles; double-click text editing; insert text box/shape/picture; slide add/duplicate/delete/
reorder; slide background; slideshow (F5, arrow/space/click, Esc); undo/redo; zoom; thumbnails; the
menu/toolbar/drawing-bar/ribbon chrome. A brand-new deck writes a minimal Office-valid master/
layout/theme/presentation part set. Format → Slide Layout switches imported layouts. Existing text
placeholders inherit positions and sizes by index from the layout and its master. A drag or a
missing destination placeholder makes the displayed bounds explicit; text edits alone do not.
Format → Slide Background can replace the imported master's background with a solid RGB color.
Format → Placeholder Dimensions changes the position and size of a selected placeholder at its
source (layout or master). Inheriting slides reflect the edit; explicit slide bounds take priority.
Explicit slide and layout backgrounds take priority. Other background fills are preserved but not rendered.
Speaker notes use the body placeholder and survive multiline
edits. Slide reordering keeps original slide IDs, parts and picture relationships. Duplicate
slides have separate notes. Slide Show → Slide Transition supports fade, push and wipe with
optional timed advance. Unchanged slide XML is retained, including unsupported timing data.

Slide Show → Hide Slide toggles visibility. F5, timed advance and forward/back navigation skip
hidden slides. From Current Slide can explicitly start on a hidden slide.
For imported sequences of whole-object Appear and Fade entrances triggered on click, step forward
to reveal one object at a time or back to hide it. Both effects appear instantly. Timed slide advance
starts after the last reveal. Mixed or unsupported sequences show all objects from the start.
Slide Show → Object Animation assigns Appear or Fade and a click position to a selected object.
Choose None to remove it. Sequences created here can be edited again after reopening. Other
imported timing structures are preserved and cannot be edited.

Insert → Table creates a native table with up to 50 rows and 50 columns. Double-click a cell to
replace its text. Previews use simplified colors; untouched cells keep their formatting on save.
Tables containing fields or merged cells are preview-only for text edits.

Imported clustered columns and standard line charts preview cached values in the editor, thumbnails
and slideshow (up to 12 series and 200 points). Moving and resizing updates the frame, retaining
the original chart and embedded workbook. Double-click to edit complete numeric series linked to
vertical ranges in a single-sheet embedded XLSX. This updates matching cache points and workbook
cells together. Move series left or right for matching categories and unambiguous series order;
the source columns, series IDs and formatting follow their original series. Slides sharing the
same chart reflect the same edits. External sources, formulas,
shared workbooks, missing points and inconsistent caches remain preview-only. Colors and axes are approximate.

Gaps vs Lectern: no SmartArt/diagrams, no adding or deleting chart series, no table structure or style editing, no
advanced animation or transition editing, no general master shape or layout designer, no comments, no designer/ideas, limited theme
inheritance (layouts/masters kept but not applied for placeholder styling), no print handouts.

### Fidelity note

Saved files round-trip through the same reader with content preserved (verified against the
`tests/quire/lines/linecases.docx` corpus file for VWord, and via save→reopen for VExcel/VPptx).
Because the engines are a subset, files that use features outside the subset keep those parts
unchanged where possible, but editing such content is not supported. For full-fidelity work the
original `public/` apps remain the reference implementation.
