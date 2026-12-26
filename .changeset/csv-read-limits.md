---
'react-xlsx-viewer': patch
---

CSV and TSV files are now read under the same limits as workbooks (XLV-34). Before, a CSV or TSV file ignored `readOptions.limits` and javascript-excel's defaults, so a large or hostile text file was read whole and could exhaust the tab's memory.

- `readOptions.limits`, over javascript-excel's `DEFAULT_READ_LIMITS`, now bound CSV/TSV: `maxInputBytes` (checked from the input's size before anything is read, for every format), `maxCells` (a blank line counts as one cell; counted before any cell is built), `maxColumns`, `maxCellTextLength`, `maxWarnings` and `maxTotalTextLength`. A file over one is refused with `LimitError` (`LIMIT_EXCEEDED`, `details.limit` names it) and the viewer's usual "larger than this viewer is set to open" message.
- Binary content in a `.csv`/`.tsv`/`.txt` file is refused with `FormatError` `CSV_BINARY_INPUT`; it and `CSV_INVALID_ENCODING` show "This doesn't look like a workbook or a CSV file."
- Turning parsed rows into cells yields to the event loop every 65,536 cells and stops when the read is aborted.

Behaviour change: a CSV wider than 16,384 columns (`maxColumns`), with more than 10,000,000 cells (`maxCells`) or larger than 256 MiB (`maxInputBytes`) no longer opens at the default limits; raise the limit in `readOptions.limits` for files you trust. Any input over `maxInputBytes` is now refused before format detection, so an oversized `.xls`/`.xlsb`/`.ods` file reports `LIMIT_EXCEEDED` instead of `UNSUPPORTED_FORMAT`. Valid CSV files within the limits look the same as before.
