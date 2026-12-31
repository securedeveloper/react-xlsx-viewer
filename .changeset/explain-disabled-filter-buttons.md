---
'react-xlsx-viewer': patch
---

Autofilter buttons explain themselves (XLV-37). The dropdown buttons on an autofilter's header cells looked clickable but did nothing.

- The buttons are drawn muted (`--xv-filter-bg`, `--xv-filter-fg` and `--xv-filter-border` have lighter defaults), so they read as inactive. They stay disabled, out of the tab order, and a click still selects the cell.
- Hovering a header cell of the range, or making it the active cell with the keyboard or a click, shows a tooltip below it with the label text.
- The default English text of `labels.filterButton` changes from "Filter (not available in this viewer)" to "Sorting and filtering are not available in this viewer yet". Apps that set their own `filterButton` text keep it.
- Screen readers hear the text once, as the description of the active header cell (after a formula or link description, if any); the button itself is now hidden from the accessibility tree.

No new props or exports.
