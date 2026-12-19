# Sheets & Excel Workflow Cheatsheet

![License](https://img.shields.io/badge/license-MIT-green.svg) ![Compatibility](https://img.shields.io/badge/works%20with-Excel%20%7C%20Sheets-brightgreen.svg) ![Format](https://img.shields.io/badge/syntax-modern-blue.svg)

A battle-tested reference guide containing production-grade formulas, text cleanup pipelines, array mechanics, and lookup structures for business analysts, operations managers, and data specialists working across Google Sheets and modern Microsoft Excel.

---

## Table of Contents
- [Modern Lookup & Retrieval](#modern-lookup--retrieval)
- [Data Normalization & Cleaning](#data-normalization--cleaning)
- [Conditional Aggregations](#conditional-aggregations)
- [Dynamic Arrays & Filtering](#dynamic-arrays--filtering)
- [Date & Timestamp Arithmetic](#date--timestamp-arithmetic)
- [Defensive Error Trapping](#defensive-error-trapping)
- [How to Use](#how-to-use)
- [Contributing](#contributing)

---

## Modern Lookup & Retrieval

Replace legacy nested lookup chains with direct, high-performance lookup formulas that do not break when column arrangements shift.

### 1. Robust Bi-Directional Match (`XLOOKUP`)
Retrieves matching records without requiring search columns to reside on the left edge of the dataset.
```excel
=XLOOKUP(F2, A2:A500, D2:D500, "Record Missing", 0)
```
*Searches for value in `F2` within `A2:A500` and returns the corresponding entry from `D2:D500`. Returns "Record Missing" on zero matches.*

### 2. Multi-Criteria Lookup Matching
Performs indexed multi-field lookup operations without requiring concatenated helper columns.
```excel
=XLOOKUP(1, (A2:A200 = "Operations") * (B2:B200 = "Active") * (C2:C200 = "Senior"), D2:D200, "Not Found")
```
*Evaluates multiple condition vectors concurrently and returns the match where all conditions resolve to true.*

### 3. Classic Index & Match (Universal Compatibility)
Universally functional across older spreadsheet software editions.
```excel
=INDEX(C2:C500, MATCH(1, (A2:A500 = E2) * (B2:B500 = F2), 0))
```

---

## Data Normalization & Cleaning

Messy customer inputs, mixed casing, erratic whitespaces, and unformatted system exports cause automated analyses to misfire. Use these cleanup expressions.

### 1. Removing Errant Whitespace and Carriage Returns
```excel
=TRIM(CLEAN(SUBSTITUTE(A2, CHAR(160), " ")))
```
*Strips leading, trailing, and internal double-spacing, clears ASCII system control characters, and normalizes non-breaking web spaces into clean spaces.*

### 2. Standardizing Name Formats (Proper Capitalization)
```excel
=PROPER(TRIM(A2))
```

### 3. Parsing Clean Domains from Messy Email Addresses
```excel
=LOWER(MID(A2, FIND("@", A2) + 1, LEN(A2) - FIND("@", A2)))
```
*Extracts everything to the right of the `@` symbol, converts to lowercase, and yields uniform domain classifications.*

### 4. Extracting Digits and Stripping Phone Formatting
In Google Sheets (using native regex engines):
```excel
=REGEXREPLACE(A2, "[^0-9]", "")
```
*Strips parentheses, dashes, plus symbols, and spaces, leaving pure continuous numeric digits.*

---

## Conditional Aggregations

Evaluate transactional volume and financial performance without pivot table rebuild cycles.

### 1. Multi-Condition Revenue Summation (`SUMIFS`)
```excel
=SUMIFS(D2:D1000, A2:A1000, "Enterprise", B2:B1000, ">=2026-01-01", B2:B1000, "<=2026-03-31")
```
*Sums revenue figures from column D where segment equals Enterprise and transaction dates fall strictly within the first quarter.*

### 2. Counting Distinct High-Value Accounts
In modern Excel / Sheets with dynamic arrays:
```excel
=COUNTA(UNIQUE(FILTER(A2:A500, B2:B500 > 10000)))
```
*Filters customer IDs where transaction size exceeds ten thousand dollars, calculates distinct records, and returns total count.*

---

## Dynamic Arrays & Filtering

Dynamic array formulas return live, auto-updating result grids from raw transactional data.

### 1. Live Filtered Sub-Table (`FILTER`)
```excel
=FILTER(A2:E200, (C2:C200 = "Pending") * (D2:D200 > 500), "No Overdue Invoices")
```
*Spills all matching columns for transactions categorized as Pending with an amount over 500.*

### 2. Sorted Distinct Value Listing (`SORT` + `UNIQUE`)
```excel
=SORT(UNIQUE(FILTER(B2:B300, B2:B300 <> "")), 1, TRUE)
```
*Returns an alphabetized, deduplicated list of non-empty categorical values directly into a report column.*

---

## Date & Timestamp Arithmetic

### 1. Calculating Working Business Days (Excluding Weekends & Holidays)
```excel
=NETWORKDAYS(A2, B2, HolidayList!$A$2:$A$20)
```
*Returns precise billable business days between start date `A2` and finish date `B2`, subtracting standard weekends and registered calendar holidays.*

### 2. Identifying Stale Invoices Over Thirty Days
```excel
=IF(TODAY() - A2 > 30, "Overdue", "Current")
```

### 3. Shifting Month End Dates Reliably (`EOMONTH`)
```excel
=EOMONTH(A2, 0)
```
*Finds the exact final day of the current month. Using `1` as the second argument finds the final day of the subsequent month.*

---

## Defensive Error Trapping

Prevent calculation errors from breaking entire management reporting summaries.

```excel
=IFERROR(A2 / B2, 0)
```
*Replaces `#DIV/0!`, `#N/A`, and `#VALUE!` calculation outcomes with a safe numeric zero.*

```excel
=IFNA(XLOOKUP(A2, Catalog!$A$2:$A$100, Catalog!$B$2:$B$100), "Unregistered SKU")
```
*Targets missing data entries specifically without masking structural syntax bugs.*

---

## How to Use

1. Identify your analytical challenge in the categorized navigation.
2. Verify whether your software uses standard comma or European semicolon parameter separation.
3. Replace source range coordinates (`A2:A500`) with your target sheet ranges or structured table headers.
4. Review `cheatsheet/quick-lookup-reference.md` for function compatibility across Microsoft Excel and Google Sheets versions.

---

## Contributing

We encourage pull requests that add performant formulas, benchmark improvements for large datasets, or bridge subtle formula syntax differences between Excel and Sheets.