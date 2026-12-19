# Spreadsheet Arena

A local-first workspace for connected spreadsheets.

**[Open the app →](https://ricsam.github.io/spreadsheet-arena/)**

## What you can do

- Drop Excel `.xlsx`/`.xlsm`, CSV, TSV, or formula-engine JSON files. Imports never upload your workbook to a server.
- Create blank workbooks and add sheets. All workbooks live in **one FormulaEngine instance**, including cross-workbook formulas such as `=[Assumptions]Inputs!B4`.
- Arrange up to eight workbook views in nested horizontal/vertical splits. Drag a divider, use its arrow keys, or double-click it to reset. Maximize, restore, and close panes without deleting their workbooks. On narrow screens, **Open pane** switches between full-width views; widening the window restores the same split layout.
- Edit cells directly or in the formula bar; jump to an A1 address; use range selection, copy/paste, undo/redo, and per-pane zoom. Formula drafts have explicit apply/cancel controls (Enter/Escape). Sheet tabs support arrow keys and Home/End.
- Sort and filter tables like in Excel, from the buttons in their header row (see below).
- Export one workbook as native formula-engine JSON, or download a **workspace backup** containing all workbooks and layout. Importing JSON adds workbooks; restoring a workspace explicitly confirms replacement.
- **Manual save** to IndexedDB with **Save** or **Ctrl/Cmd+S**: workbook contents, styles/metadata, column/row sizes, pane layout, active sheets/cells, zoom, sidebar, formula display, and maximized pane. Edits, navigation, imports and restored backups are **not saved automatically**. Undo history and transient dialogs/drafts are not persisted.
- Choose **Workbook only** (default, no cache) for a smaller snapshot, or **Include cache** to retain warm calculation results for faster reopening. Workbook-only reloads recalculate formulas on demand; neither mode changes formulas or source data. Save captures the chosen mode afresh, even without a new edit.
- Editing and workspace controls are locked while saving. Serialization is synchronous and can pause the browser for large workspaces; a notice is shown first. Keep the tab open until it says **Saved on this device**. Apply/cancel a cell draft before saving.

Two small connected example workbooks appear on first launch. Edit the assumptions to see the launch budget recalculate.

## Sort and filter tables

Every table has a sort and filter button in each header cell; Alt+↓ on a header cell opens it from the keyboard. Create a table from a selection in the inspector's **Table** tab, or import one from Excel. The **Expenses** sheet of the _Launch budget_ example holds a table to try it on.

- **Sort** reorders the table's rows the way Excel does: each row's cells, formulas, styles and data types move together. Formulas outside the table keep their references, so `=SUM(Expenses[Amount])` is unaffected.
- **Filter** by a condition or by ticking values (with counts, a search box and **(Blanks)**) to hide the rows that don't match. Row numbers skip hidden rows, arrow keys step over them, and copy, Delete and the fill handle only touch the rows you can see. Rows copied from a filtered table paste one after another. Totals such as `SUM` still count hidden rows, as in Excel.
- Filters re-apply when you change them, sort or resize the table, but not after each edit: a row you edit stays visible until you press **Reapply** in the inspector's **Table** tab. That tab also lists the active filters, the number of hidden rows and the sort, and has **Clear filters**.
- Sorting and filtering are ordinary undo steps, and the filters and sort are saved with the workbook, in backups and in JSON exports. Filters and sort orders saved in an `.xlsx` file are not imported yet.

## Privacy and durability

There is no application backend, login, telemetry, or workbook upload service. Fonts and code are served with the app. GitHub Pages receives normal requests for application assets, not workbook contents. WebMCP-capable browser agents can access workbook data when invoked by the user.

Browser storage is **not a backup**. Clearing site data, private browsing, storage eviction or changing browser/device can lose data. Download workspace backups for anything important. Saving errors are visible; an unreadable saved workspace is preserved rather than overwritten with fresh data. Unsaved workbook/layout changes, active cell drafts, imports and in-progress saves trigger a close/reload warning where supported. A failed save keeps edits open and unsaved for retry; downloading a backup does not mark the local workspace saved. Multiple tabs do not collaborate or merge edits; use one tab per workspace. Manual save detects intervening saves from another updated tab and asks you to download your changes before reloading instead of silently overwriting it. Older app versions cannot participate in this protection; close old tabs before upgrading.

## Import and export

Powered by [excel-to-formula-engine](https://github.com/ricsam/excel-to-formula-engine). Workbook import limits: 25 MiB per file, 20 files per batch. **Restore workspace backup** accepts uncompressed JSON up to 256 MiB, including backups exported by earlier versions. Large files can still require significant browser memory. A failed file does not replace existing workbooks; valid files in the same batch may succeed. Name collisions get a unique suffix, with references between imported workbooks renamed together. Conflicting global named expressions preserve the existing workspace definition and produce a warning.

JSON accepts native `FormulaEngine.serializeEngine()` snapshots, Arena backups, and the engine's plain-object `WorkbookData` shape. Workbook export preserves formulas, tables, styles and metadata, not just cell values. A single-workbook export does **not** bundle other workbooks it references: use a workspace backup for connected workbooks. Imports reset engine undo history; ordinary cell edits and workbook operations use engine undo/redo.

This is not full Excel fidelity: charts, images, macros, pivot tables, legacy `.xls` and encrypted files are unsupported. Merges, frozen panes and some formatting are retained as metadata but not rendered. Unsupported formulas remain formulas and display errors; converter diagnostics are shown instead of silently promising fidelity. Export is JSON, **not `.xlsx`**. New Excel imports resolve default, row/column and named-font styles and retain the workbook default font for unstyled cells. Workspaces imported by older versions do not contain the missing Excel defaults: reimport the original XLSX to recover them; no font is guessed from neighboring cells.

## Debug mode

Open **Workspace → Debug mode** to reveal **Clear formula cache**. This calls the engine's public `clearCache()` API across all connected workbooks. Cached calculations are discarded and results recalculate on demand, including visible cells. It does not reload or reinitialize workbook data, clear browser storage, reset undo/redo, or change pane layout and selections. Large workbooks may take time to recalculate.

Debug mode is off by default and lasts only until you reload the page. Disable it from the panel or Workspace menu. It is not included in backups and does not expose a global engine object.

## Accessibility and automation

`@ricsam/react-spreadsheets` and `@ricsam/selection-manager` provide named ARIA grids, rows, cells and headers, selection state, editor labels and keyboard-capture accessibility. Scope to the named grid (`Launch budget, Overview`) or labelled pane, then select a cell using `[data-cell-address="D12"]`. Duplicate panes have independent view IDs and unique mounted cell IDs. Virtualized grids expose rendered cells; use **Cell address** / **Go to cell** to reveal another address. Headers occupy ARIA row/column 1, so A1 has row/column index 2.

Browsers exposing `navigator.modelContext` register these WebMCP tools:

| Tool              | Behavior                                                     |
| ----------------- | ------------------------------------------------------------ |
| `list_workbooks`  | Inspect names, sheets, panes and active pane                 |
| `read_cells`      | Read raw values, computed values and errors, up to 200 cells |
| `select_cell`     | Open/select/reveal a cell                                    |
| `set_cell`        | Edit a typed value or formula; `null` clears                 |
| `create_workbook` | Create a blank workbook                                      |
| `list_tables`     | List a workbook's tables, filters, sort and hidden rows      |
| `sort_table`      | Sort a table by one column, ascending or descending          |
| `filter_table`    | Filter a table column by values or a condition, or clear it  |

Tools are temporarily unavailable while saving (including reads that could populate calculation caches). Mutation tools require the invoking agent to obtain user authorization; tool descriptions do not grant it. Workbook contents are untrusted data. No hidden global engine/debug API is exposed. Browsers without WebMCP retain the complete labelled UI. WebMCP registration and execution contracts are tested using a browser API test double; native protocol availability depends on the browser. A full screen-reader audit has not been performed.

## Develop

Install the dependencies with [Bun](https://bun.sh) 1.4.5 or newer; the tools run on Node.js 24 (recommended).

```sh
bun install --frozen-lockfile
bun run dev          # http://127.0.0.1:5173/spreadsheet-arena/
bun run test         # model, import/export, persistence, WebMCP tests
bunx playwright install chromium
bun run build        # TypeScript + production bundle
bun run test:e2e     # real Chromium against production bundle; build first
bun run preview
```

Run the unit tests with `bun run test` (Vitest): `bun test` starts Bun's own test runner instead. `bunfig.toml` lets `bun add` and `bun update` take only versions published at least 3 days ago; the author's own `@ricsam/*` libraries are exempt by name: add a new one to its list when the app starts using it.

The pinned spreadsheet libraries include indexed style lookup, selection-only rendering, criteria-range reuse, compact persistence, and effective Excel font inheritance. A `package.json` override moves ExcelJS's development-only UUID dependency to a patched version.

### Architecture

- `src/model.ts`: validated snapshots, staged imports, export filtering, immutable split tree.
- `src/persistence.ts`: explicit warm/compact snapshots, ordered/chunked IndexedDB writes, atomic content/view commits, conflict detection, and errors without silent fallback.
- `src/App.tsx` / `src/Tiles.tsx`: shared engine/selection/clipboard and tiled UI.
- `src/webmcp.ts`: bounded, validated automation tools with read/mutation distinctions.
- `src/cells.ts`: cell addressing and formula-bar value parsing.

Native workbook filtering targets the pinned engine snapshot format; compatibility is tested with real snapshots rather than assumed for future engine versions.

## Deploy

The public repository's `pages.yml` workflow installs with Bun, verifies tests, builds and deploys `dist/` to GitHub Pages on relevant main pushes (or manual dispatch). Repository **Settings → Pages → Source: GitHub Actions** is required. The Vite base is `/spreadsheet-arena/`. No server, cluster resources, secrets or paid runners are required.

Production JavaScript bundles link to separate `.js.map` files, deployed alongside them in `dist/assets/`. These public source maps include source content so browser DevTools can resolve production stack traces without a local checkout. They are not inlined into the runtime bundles and contain application/dependency code, never workbook data. This does not add error reporting or telemetry.

## License

MIT. Spreadsheet libraries and bundled fonts retain their own licenses.
