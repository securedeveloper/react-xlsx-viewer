---
'react-xlsx-viewer': patch
---

Links land on their target, never open a sheet the viewer doesn't show, and always ask `onHyperlink` (XLV-40).

- An internal link to another sheet (Alt+Enter or the chip's "Go to" button) now selects its target cell on that sheet. Before, the target sheet showed its previous or starting selection, and the target cell was stored as the sheet the link came from. `scrollTo("'Sheet 2'!B4")` had the same fault and is fixed the same way; with `{ select: false }` the other sheet keeps its own selection.
- A link to a sheet that is not shown (`veryHidden`, or `hidden` without `showHiddenSheets`), directly or through a defined name, is blocked like an unsupported address: the chip and the cell's description say "Link not opened: unsupported address", and neither they nor the cell's hover text name that sheet. Before, they named it, and Alt+Enter or the chip called `onHyperlink` and `onSheetChange` with its index and announced it. `scrollTo` to such a sheet does nothing.
- When the app passes `onHyperlink`, the external link chip's "Open" is a `<button>` with no `href`, so a middle click, the browser's context menu or dragging can't open the link without asking `onHyperlink`. Without `onHyperlink` it stays a link, and a middle click now goes through the same open as a click.
- An internal link cell's hover text names its sheet ("Second sheet, A1"), as the chip does, unless the file gives the link its own tooltip.

Behaviour change:

- `onSheetChange`, `onSelectionChange` and `onZoomChange` are no longer called when a workbook loads (or a new one replaces it) and the viewer sets its starting sheet, selection and zoom. They report changes only. An app that learned the starting sheet from that call can read the workbook's `activeSheet` in `onLoad`, or pass `defaultSheet` or `sheet`.
- `onHyperlink` and `onSheetChange` are no longer called for links to sheets that are not shown.
- With `onHyperlink` set, the external link chip's "Open" control is a button, not a link: screen readers announce it as a button, and it carries no URL.

No new prop, label or export.
