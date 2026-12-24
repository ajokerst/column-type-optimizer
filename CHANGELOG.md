# Changelog

## 1.0.2 - 2026-12-23

- `text` and `ntext` columns can be analysed. Before, the analysis stopped with an error and gave no suggestion.
- Columns with very long values can be analysed. Before, one long value could stop the analysis of that column.
- Lengths of `text` columns are no longer counted double.
- Added tests that run the analysis and Apply Changes on a real SQL Server.

## 1.0.1 - 2026-12-23

- Buttons that are turned off are readable.
- The line under the title is no longer cut off.

## 1.0.0 - 2026-12-23 - First public version

Fixes:

- A failed change could be followed by a restore that emptied the table. Apply Changes now runs in one transaction and rolls back on any failure; the delete-and-reload restore is removed.
- Changes are refused if any value in any row would be altered (leading zeros, signs, spaces, rounding, dropped time or offset, lost Unicode, truncation).
- ALTER COLUMN keeps the column's collation.
- Recreated foreign keys keep ON DELETE/UPDATE actions; recreated indexes keep filters and options; unique constraints, default constraints, table-level checks and user statistics are handled; unsupported dependencies are refused up front.
- Changing text/ntext columns to a shorter type now goes through (n)varchar(max) as SQL Server requires.
- Bracketed and quoted names are escaped; custom type names are validated.
- One or zero candidate columns or pending changes no longer miscounts or raises a StrictMode error.
- Changing server or database clears the old column grid.
- New optional -TenantId parameter.
- With only one subscription, server or database, the next list never loaded. You now pick each one.
