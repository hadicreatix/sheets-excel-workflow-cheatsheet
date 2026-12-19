# Cross-Platform Formula Compatibility Guide

This guide outlines behavioral and syntax distinctions between Microsoft Excel (Desktop / 365) and Google Sheets.

| Function | Microsoft 365 | Google Sheets | Legacy Excel (<=2019) | Notes |
| :--- | :--- | :--- | :--- | :--- |
| `XLOOKUP` | Supported | Supported | Not Available | Use `INDEX(..., MATCH(...))` for backwards compatibility. |
| `FILTER` | Supported | Supported | Not Available | Dynamic array function; requires empty spill areas. |
| `UNIQUE` | Supported | Supported | Not Available | Generates dynamic lists without manual deduplication. |
| `REGEXREPLACE` | Available in 365 Beta | Fully Supported | Not Available | Sheets has had native regex support for over a decade. |
| `LAMBDA` / `MAP` | Supported | Supported | Not Available | Enables functional loops and custom helper logic. |
| `IMPORTRANGE` | Not Available | Supported | Not Available | Sheets-specific function for cross-workbook data pulling. |

## Critical Formatting Traps

1. **Locale Delimiters**: North American setups use `,` to separate arguments. European locales often use `;` because `,` acts as a decimal separator.
2. **Date Storage**: Excel stores dates as integer counts since January 1, 1900. When calculating date deltas, format output cells as general numbers, not dates.
3. **Array Spill Conflicts**: The `#SPILL!` error in Excel occurs when existing data blocks the cells where dynamic formula outputs need to display.
