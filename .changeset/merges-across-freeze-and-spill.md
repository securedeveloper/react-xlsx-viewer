---
'react-xlsx-viewer': patch
---

Merged cells across a freeze line, the active cell over overflowing text, and text overflow (XLV-41). These are drawing changes only.

- A merged cell that crosses a freeze line is cut at the line. The frozen part shows the content. The part past the line shows the merge's fill and borders and scrolls with the rest of the sheet. Before, a merge from a frozen column made its row wider than the others, so the cells to its right were out of line with their column headers once the sheet was scrolled. A merge from a frozen row also covered the rows scrolled under it. The part past the line does not repeat diagonal borders, and a gradient fill starts again in it. A selected merge still looks like one cell: both parts are tinted and the outline goes around the whole merge. Autofilter buttons of header cells in the part past the line are drawn there, hidden from assistive technology.
- A merge in a frozen row or column that starts before the rendered window no longer goes blank once the sheet is scrolled past its start.
- Text that overflows from a neighbouring cell stays visible when the cell it covers is the active cell. Before, the active cell hid it. The active outline is now drawn on the cell's `::after` and stays above the overflowing text. A scrolled active cell now passes under the frozen panes instead of being drawn over them.
- Long text keeps overflowing when its own cell has scrolled out of the rendered window, as long as that cell is at most 64 columns left of it. Before, the text disappeared once its cell was scrolled more than three columns past the left edge of the view. Text that starts further left is cut at the window, and only left-aligned (or general) text is drawn into the window this way: centred or right-aligned text whose cell is left of the window is not.
- Text in the last frozen column overflows into the scrolling part and scrolls under the frozen pane. Before, it was cut at the freeze line.
- Overflowing text passes over hidden columns. Before, it stopped at them.

Text in a merged cell still never overflows, as in Excel. No API change.
