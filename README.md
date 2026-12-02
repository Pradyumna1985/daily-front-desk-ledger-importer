# daily-front-desk-ledger-importer
Daily Front Desk Ledger Importer is a Windows PowerShell tool that downloads dated sales from Google Sheets, normalizes names, dates, times, and payment modes, previews entries, then backs up the macro-enabled Excel ledger and updates its first sheet after approval. It handles positive Cash, Card and UPI sales; expenses remain manual for daily use.
The Daily Front Desk Ledger Importer is a Windows desktop tool that transfers daily paid sales from a shared Google Sheets workbook into the first sheet of a macro-enabled Excel ledger. It reduces repetitive searching and copying while leaving the final import under the user’s control.

A desktop shortcut starts the PowerShell program. It opens the Sheet’s Excel export in Chrome using the existing browser profile and presents a date picker, defaulting to yesterday. The importer selects the matching month tab and detects familiar header variations, including Date, Customer Name, Payment Amount, Mode, Time, and Attendee, instead of relying only on fixed column letters.

For the selected date, it skips blank or unpaid amounts, parses common date, time, and rupee formats, and classifies positive payments as Cash, Card, or UPI/Bank/QR. Customer names are converted to title case. The particulars field combines the customer name, source row number, and payment mode. The attendant field receives the first word of the source name. Unreadable dates, missing names, unclear modes, and negative amounts are flagged for review.

Before changing the ledger, the program shows a preview with the date, source tab, entry count, and payment totals, then asks for confirmation. Choosing No leaves the workbook unchanged. Choosing Yes creates a timestamped backup and updates only rows A7:G56 on the first worksheet. It checks that the ledger is closed, the expected Daily Ledger sheet is first, and the macro-enabled workbook structure is present before replacing the original.

The importer does not calculate totals or add formulas. Excel’s existing formulas recalculate when Calculation Options is set to Automatic. The current version imports positive sales only; vendor payouts and expenses are not written to the expense column. It also cannot expand staff initials into full names without a reliable name mapping. The process is manually started from the desktop shortcut, not scheduled to run unattended. Parsing and workbook writing were checked with test copies; the first live import remains to be confirmed. The preview gives the operator a practical checkpoint, while backups and validation make each import easier to review and recover later.

flowchart TD
    A[Front desk updates Google Sheet] --> B[Close the Excel ledger]
    B --> C[Double-click Import Daily Ledger]
    C --> D[Choose date<br/>Defaults to yesterday]
    D --> E[Chrome downloads the Sheet as an Excel file]
    E --> F[Importer finds that month's tab<br/>and filters for the chosen date]
    F --> G[Normalize and check sales entries]
    G -.-> X[Flag unclear or negative amounts for review]
    G --> H[Preview valid entries and payment totals]
    H --> I{Confirm import?}
    I -- No --> J[Cancel<br/>Ledger stays unchanged]
    I -- Yes --> K[Save a timestamped backup]
    K --> L[Update first-sheet entries A7:G56]
    L --> M[Open the ledger in Excel]
    M --> N[Automatic calculation refreshes the totals]
