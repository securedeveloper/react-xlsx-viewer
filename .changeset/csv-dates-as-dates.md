---
'react-xlsx-viewer': patch
---

Dates in CSV and TSV files show as dates (XLV-38). Before, an ISO date such as `2024-01-02`, which javascript-excel's CSV reader types as a `Date`, showed as its serial number (`45293`) in the grid and in copied text.

- A date alone shows as the locale's short date (built-in format 14, as an .xlsx date with that format), a date with a time as date and time (format 22). Copy gives the same text.
- The viewer reads CSV dates with `dateZone: 'utc'` and stores them as serial numbers, as it reads .xlsx dates, so a date shows as written in every time zone, including days on which local midnight is skipped by a daylight-saving change.
- A value with an explicit offset (`2024-01-02T13:45Z`, `…+05:00`) shows as its UTC time, not converted to the local zone.
- In the workbook the viewer builds (`getWorkbook()`), CSV date cells hold the serial number and one of two shared, frozen style objects instead of a `Date`.
- The formula bar shows a `Date` value without `0:00` when it has no time of day, as it already did for .xlsx dates.

Numbers, text and CSV text the reader does not type as a date look the same as before. No API change.
