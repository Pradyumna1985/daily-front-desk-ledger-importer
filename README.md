# Daily Front Desk Ledger Importer

A Windows PowerShell tool for moving daily paid entries from a shared Google Sheet into a macro-enabled Excel ledger. It is designed for a front-desk workflow where payment modes are typed by hand and may use inconsistent spelling or formatting.

## Features

- Downloads the Google Sheet as an Excel file through Chrome and selects rows for a chosen date.
- Finds the matching month tab and recognizes common variations in source column headers.
- Normalizes customer names, dates, and times, then writes the source row and payment mode into the ledger particulars.
- Recognizes Cash, Card, and UPI methods, including common aliases and mixed-payment formats.
- Reads split amounts before or after method names, handles common separators and currency notation, and supports `k` amounts such as `1.5k`.
- Adds repeated amounts for the same method and can assign one missing method the remainder of the source payment total.
- Checks that split amounts equal the source payment total. Ambiguous, incomplete, or mismatched splits are skipped with a reason; unknown payment words and other unresolved row issues stop the import so they can be corrected.
- Shows a confirmation summary, saves a timestamped workbook backup, and writes entries to the first sheet's `A7:G56` area.
- Provides `-PreviewOnly` output with row-level payment diagnostics without writing to the ledger.

## Requirements

- Windows PowerShell 5.1
- Google Chrome with access to the shared Google Sheet
- The macro-enabled Daily Ledger workbook at the configured target path
- The ledger workbook closed before importing

The script uses built-in PowerShell and .NET functionality; it does not require external modules.

## Run from the desktop

Double-click **Import Daily Ledger**. Choose the import date, review the summary, and confirm the import. The date picker defaults to yesterday. If the import reports skipped rows, review their source rows and enter those payments manually in the available ledger rows.

## Command-line examples

Preview a specific date without changing the ledger:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\DailyLedgerImporter.ps1 -Date 2026-12-17 -PreviewOnly
```

Use a previously downloaded Google Sheets export as the source:

```powershell
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\DailyLedgerImporter.ps1 -Date 2026-12-17 -SourceFile 'C:\path\to\source.xlsx' -PreviewOnly
```

When using `-NoGui` without `-Date`, the script selects yesterday. `-TargetPath` can specify a different ledger workbook.

## Ledger layout

The importer writes time to column A, particulars to B, Cash to C, Card to D, UPI to E, and attendee to G. Particulars use the format `Customer Name - SourceRow - PaymentMode`. Existing workbook formulas handle ledger calculations; the importer does not add formulas or calculate totals.

## Scope

The importer handles positive paid sales. Blank or unpaid rows are ignored. Negative amounts, expenses, vendor payouts, and payments that cannot be confidently classified require manual handling. The first-sheet entry area holds up to 50 entries per import date.
