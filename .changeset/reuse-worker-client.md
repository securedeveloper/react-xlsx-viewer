---
"react-xlsx-viewer": patch
---

A `Worker` passed in the `worker` prop is now shared safely across loads. The viewer keeps one client per worker instead of creating one for every load, so switching files quickly (or the first load under React StrictMode) no longer shows the previous file's workbook or fails with an `AbortError` from a cancelled load, and the worker no longer collects two new listeners per load. The viewer never terminates a worker the app passed in. Worker factories are unchanged: one worker per load, terminated after it. Requires javascript-excel ^2.7.3 (was ^2.7.1), whose worker clients take request ids from one counter per page.
