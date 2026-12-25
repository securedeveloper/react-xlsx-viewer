---
"react-xlsx-viewer": patch
---

Require javascript-excel ^2.7.1 (was ^2.0.0). The viewer reads with formulas on, and 2.7.1 charges the formula text of every cell that shares a formula to `maxTotalTextLength`, so a small file whose shared formula is taken by many cells is refused with `LIMIT_EXCEEDED` instead of filling memory. Files with relationships to targets outside the package now also list that in the "not shown" notice. Apps whose lockfile holds an older javascript-excel get 2.7.1 when they update the viewer; formula-heavy workbooks above the 256 Mi budget can raise it through `readOptions.limits.maxTotalTextLength`.
