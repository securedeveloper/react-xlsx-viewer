# react-xlsx-viewer

## 1.0.2

### Patch Changes

- 032af99: Dates in CSV and TSV files show as dates (XLV-38). Before, an ISO date such as `2024-01-02`, which javascript-excel's CSV reader types as a `Date`, showed as its serial number (`45293`) in the grid and in copied text.
  
  - A date alone shows as the locale's short date (built-in format 14, as an .xlsx date with that format), a date with a time as date and time (format 22). Copy gives the same text.
  - The viewer reads CSV dates with `dateZone: 'utc'` and stores them as serial numbers, as it reads .xlsx dates, so a date shows as written in every time zone, including days on which local midnight is skipped by a daylight-saving change.
  - A value with an explicit offset (`2024-01-02T13:45Z`, `…+05:00`) shows as its UTC time, not converted to the local zone.
  - In the workbook the viewer builds (`getWorkbook()`), CSV date cells hold the serial number and one of two shared, frozen style objects instead of a `Date`.
  - The formula bar shows a `Date` value without `0:00` when it has no time of day, as it already did for .xlsx dates.
  
  Numbers, text and CSV text the reader does not type as a date look the same as before. No API change.
- a643bd9: CSV and TSV files are now read under the same limits as workbooks (XLV-34). Before, a CSV or TSV file ignored `readOptions.limits` and javascript-excel's defaults, so a large or hostile text file was read whole and could exhaust the tab's memory.
  
  - `readOptions.limits`, over javascript-excel's `DEFAULT_READ_LIMITS`, now bound CSV/TSV: `maxInputBytes` (checked from the input's size before anything is read, for every format), `maxCells` (a blank line counts as one cell; counted before any cell is built), `maxColumns`, `maxCellTextLength`, `maxWarnings` and `maxTotalTextLength`. A file over one is refused with `LimitError` (`LIMIT_EXCEEDED`, `details.limit` names it) and the viewer's usual "larger than this viewer is set to open" message.
  - Binary content in a `.csv`/`.tsv`/`.txt` file is refused with `FormatError` `CSV_BINARY_INPUT`; it and `CSV_INVALID_ENCODING` show "This doesn't look like a workbook or a CSV file."
  - Turning parsed rows into cells yields to the event loop every 65,536 cells and stops when the read is aborted.
  
  Behaviour change: a CSV wider than 16,384 columns (`maxColumns`), with more than 10,000,000 cells (`maxCells`) or larger than 256 MiB (`maxInputBytes`) no longer opens at the default limits; raise the limit in `readOptions.limits` for files you trust. Any input over `maxInputBytes` is now refused before format detection, so an oversized `.xls`/`.xlsb`/`.ods` file reports `LIMIT_EXCEEDED` instead of `UNSUPPORTED_FORMAT`. Valid CSV files within the limits look the same as before.
- f441fa9: A `Worker` passed in the `worker` prop is now shared safely across loads. The viewer keeps one client per worker instead of creating one for every load, so switching files quickly (or the first load under React StrictMode) no longer shows the previous file's workbook or fails with an `AbortError` from a cancelled load, and the worker no longer collects two new listeners per load. The viewer never terminates a worker the app passed in. Worker factories are unchanged: one worker per load, terminated after it. Requires javascript-excel ^2.7.3 (was ^2.7.1), whose worker clients take request ids from one counter per page.

## 1.0.1

### Patch Changes

- 37f3de7: Require javascript-excel ^2.7.1 (was ^2.0.0). The viewer reads with formulas on, and 2.7.1 charges the formula text of every cell that shares a formula to `maxTotalTextLength`, so a small file whose shared formula is taken by many cells is refused with `LIMIT_EXCEEDED` instead of filling memory. Files with relationships to targets outside the package now also list that in the "not shown" notice. Apps whose lockfile holds an older javascript-excel get 2.7.1 when they update the viewer; formula-heavy workbooks above the 256 Mi budget can raise it through `readOptions.limits.maxTotalTextLength`.

## 1.0.0

The first stable release: a read-only `.xlsx` viewer for React 18 and 19, built on javascript-excel `^2.0.0` (`/read`, `/format`, `/render`). `<XlsxViewer>` and `useWorkbook` show cell styles, merged cells, frozen panes, hidden rows and columns, number formats, sheet tabs, a formula bar and hyperlinks, in a virtualised grid with keyboard navigation and copy. It doesn't edit or calculate workbooks.

Upgrading from 0.0.1: that version only reserved the package name and had no API, so there is nothing to migrate.

Accessibility: axe reports 0 violations in the browser tests, and an automated pre-pass checks what Chromium exposes to screen readers. The manual screen-reader passes (NVDA, JAWS, VoiceOver, TalkBack) were not done for 1.0.0; see docs/a11y-manual-check.md.

The prereleases `1.0.0-alpha.0` to `1.0.0-beta.0` stay on the `next` dist-tag; their entries are folded into this section.

### Major Changes

- 818bedc: The first viewer API: `<XlsxViewer source>` with a virtualised, accessible grid, plus `useWorkbook` and `react-xlsx-viewer/styles.css`. The grid is a `role="grid"` with a roving tab stop, Excel's keyboard map, frozen panes, merges, styles and number formats from javascript-excel's `/render` and `/format`, zoom and selection. Around it:
  - **formula bar:** formula text with the cached result;
  - **sheet tabs and a status bar** with a selection summary;
  - **copy** as TSV and HTML;
  - **a hyperlink chip** that shows the real target before opening;
  - **an error message per code,** and a notice for content not shown.

### Minor Changes

- f09a9b6: Rows without a stored height now auto-fit to their content as they come into view (#14): wrapped text, larger fonts, rotated and stacked text. Rows only grow, merged cells are skipped as in Excel, and the row at the top of the view stays in place while rows above it grow. Rotated text turns about the cell's centre and is no longer clipped to the column first. Needs javascript-excel 2.0.0-alpha.5 (`setRowHeights`).

### Patch Changes

- 04cbd5c: Require javascript-excel `^2.0.0`, the stable release (was a 2.0.0 prerelease range).
- README: drop the prerelease notice; install from `latest`.
- c5d466b: Screen-reader fixes found by an automated pass over Chromium's accessibility tree:
  - Grid cells are exposed as read-only. Chromium doesn't pass the grid's `aria-readonly` down to its cells, so each cell now says it too.
  - An internal link names its sheet: "Link to Second sheet, A1" in the cell's description, and "Go to Second sheet, A1" in the link chip.
  - A link that won't open (a `javascript:` address, for example) is described as "Link not opened: unsupported address", as in the chip, instead of "Link to javascript:…".
- 38d9800: Autofilter buttons are shown (#19): a sheet with an autofilter range gets a dropdown button at the bottom-right of each header cell of the range, as in Excel. The viewer is read-only, so the buttons are disabled, out of the tab order and named by the new `labels.filterButton` ("Filter (not available in this viewer)"); a click selects the cell.
- b34c1a0: Accessibility fixes found by an axe audit: the corner header ("Select all cells") now has its name as visually hidden text instead of `aria-label`, so screen readers in browse mode find it too; and the loading, error and empty states sit on the chrome background, so their text keeps its contrast in the dark theme.
- ab683b9: Depends on javascript-excel `^2.0.0-beta.1` (was `^2.0.0-alpha.5`).
- 85b08d8: Numbers no longer show `####` just because Calibri or Carlito isn't installed (#16). Whether a number fits its column is decided with the file font's digit and separator widths (Calibri, Arial, Times New Roman, Courier New), so a number that fits in the file's font is drawn slightly smaller in a wider fallback font instead of `####`. `DEFAULT_FONT_MAP` also lists Arimo, Tinos and Cousine, the metric-compatible fonts common on ChromeOS and Linux.
- cbd7592: Small sheets fill the viewer (#17). The empty rows and columns after the used range now number at least 50 rows and 30 columns, and enough to fill the viewport at the current zoom. They grow when the viewer grows or zooms out, keeping the selection, scroll position and auto-fitted rows.
- 8fa2e95: Shrink to fit is applied (#15): text in a cell with `shrinkToFit` is drawn smaller so it fits the column width, numbers shrink instead of showing `####`, and the text no longer spills into neighbours. Where text can't be measured (no `OffscreenCanvas`), it still clips.
- d1b6bdc: Borders: 1px edges (thin, hair, dotted, dashed, dashDot) were clipped away by the cell, and thicker ones lost a pixel; edges are now drawn inside the cell box. Diagonal borders (up, down, both) are drawn.
- 76d0694: - **Corner header:** it is announced as "Select all cells" (new label `selectAll`), not "All sheets".
  - **Link cells:** they show the file's tooltip, or else the link target, on hover, with a pointer cursor.
  - **Frozen panes:** a divider line (`--xv-frozen-line`) separates them from the scrolling part.
- cfd5b97: Pattern fills: each of the 18 patterns now looks like itself: horizontal, vertical and diagonal stripes, grids, trellises, and dot densities for the gray patterns. Before, all showed the same hatch. They are still CSS gradients with no `url()`.
- 3f3e61e: Text rendering fixes:
  - Long text spills into empty neighbours again. It was squeezed back into its cell as a flex item, in left-to-right and right-to-left sheets alike.
  - In a right-to-left sheet, general-aligned text starts at the cell's right edge and spills left.
  - Superscript and subscript cells and rich-text runs are raised or lowered, and smaller.
  - `fill` alignment repeats the text across the cell.
  - Text with right-to-left reading order aligns right and doesn't spill rightwards.

## 1.0.0-beta.0

The first beta. Phase 1, the read-only viewer, is feature-complete for 1.0, and from here until 1.0.0 only fixes go in. It runs on javascript-excel 2.0.0-beta.1 and has:
- an axe audit at 0 violations in light and dark themes;
- an automated pre-pass over Chromium's accessibility tree;
- real-file, hostile-file and visual-regression tests;
- a Performance budget that gates CI.

The manual screen-reader passes are still open: NVDA, VoiceOver on macOS and iOS, TalkBack, and JAWS before 1.0 (`docs/a11y-manual-check.md`).

### Patch Changes

- c5d466b: Screen-reader fixes found by an automated pass over Chromium's accessibility tree:
  - Grid cells are exposed as read-only. Chromium doesn't pass the grid's `aria-readonly` down to its cells, so each cell now says it too.
  - An internal link names its sheet: "Link to Second sheet, A1" in the cell's description, and "Go to Second sheet, A1" in the link chip.
  - A link that won't open (a `javascript:` address, for example) is described as "Link not opened: unsupported address", as in the chip, instead of "Link to javascript:…".
- b34c1a0: Accessibility fixes found by an axe audit: the corner header ("Select all cells") now has its name as visually hidden text instead of `aria-label`, so screen readers in browse mode find it too; and the loading, error and empty states sit on the chrome background, so their text keeps its contrast in the dark theme.
- 44dde94: Depends on javascript-excel `^2.0.0-beta.1` (was `^2.0.0-alpha.5`).

## 1.0.0-alpha.2

### Patch Changes

- 38d9800: Autofilter buttons are shown (#19): a sheet with an autofilter range gets a dropdown button at the bottom-right of each header cell of the range, as in Excel. The viewer is read-only, so the buttons are disabled, out of the tab order and named by the new `labels.filterButton` ("Filter (not available in this viewer)"); a click selects the cell.
- 85b08d8: Numbers no longer show `####` just because Calibri or Carlito isn't installed (#16). Whether a number fits its column is decided with the file font's digit and separator widths (Calibri, Arial, Times New Roman, Courier New), so a number that fits in the file's font is drawn slightly smaller in a wider fallback font instead of `####`. `DEFAULT_FONT_MAP` also lists Arimo, Tinos and Cousine, the metric-compatible fonts common on ChromeOS and Linux.

## 1.0.0-alpha.1

### Minor Changes

- f09a9b6: Rows without a stored height now auto-fit to their content as they come into view (#14): wrapped text, larger fonts, rotated and stacked text. Rows only grow, merged cells are skipped as in Excel, and the row at the top of the view stays in place while rows above it grow. Rotated text turns about the cell's centre and is no longer clipped to the column first. Needs javascript-excel 2.0.0-alpha.5 (`setRowHeights`).

### Patch Changes

- cbd7592: Small sheets fill the viewer (#17). The empty rows and columns after the used range now number at least 50 rows and 30 columns, and enough to fill the viewport at the current zoom. They grow when the viewer grows or zooms out, keeping the selection, scroll position and auto-fitted rows.
- 8fa2e95: Shrink to fit is applied (#15): text in a cell with `shrinkToFit` is drawn smaller so it fits the column width, numbers shrink instead of showing `####`, and the text no longer spills into neighbours. Where text can't be measured (no `OffscreenCanvas`), it still clips.

## 1.0.0-alpha.0

### Major Changes

- 818bedc: The first viewer API: `<XlsxViewer source>` with a virtualised, accessible grid, plus `useWorkbook` and `react-xlsx-viewer/styles.css`. The grid is a `role="grid"` with a roving tab stop, Excel's keyboard map, frozen panes, merges, styles and number formats from javascript-excel's `/render` and `/format`, zoom and selection. Around it:
  - **formula bar:** formula text with the cached result;
  - **sheet tabs and a status bar** with a selection summary;
  - **copy** as TSV and HTML;
  - **a hyperlink chip** that shows the real target before opening;
  - **an error message per code,** and a notice for content not shown.

### Patch Changes

- d1b6bdc: Borders: 1px edges (thin, hair, dotted, dashed, dashDot) were clipped away by the cell, and thicker ones lost a pixel; edges are now drawn inside the cell box. Diagonal borders (up, down, both) are drawn.
- 76d0694: - **Corner header:** it is announced as "Select all cells" (new label `selectAll`), not "All sheets".
  - **Link cells:** they show the file's tooltip, or else the link target, on hover, with a pointer cursor.
  - **Frozen panes:** a divider line (`--xv-frozen-line`) separates them from the scrolling part.
- cfd5b97: Pattern fills: each of the 18 patterns now looks like itself: horizontal, vertical and diagonal stripes, grids, trellises, and dot densities for the gray patterns. Before, all showed the same hatch. They are still CSS gradients with no `url()`.
- 3f3e61e: Text rendering fixes:
  - Long text spills into empty neighbours again. It was squeezed back into its cell as a flex item, in left-to-right and right-to-left sheets alike.
  - In a right-to-left sheet, general-aligned text starts at the cell's right edge and spills left.
  - Superscript and subscript cells and rich-text runs are raised or lowered, and smaller.
  - `fill` alignment repeats the text across the cell.
  - Text with right-to-left reading order aligns right and doesn't spill rightwards.
