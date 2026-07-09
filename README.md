# Bank Statement → Moneydance Converter

A small Windows (WPF) desktop app that converts a raw **ICICI**, **SBI**, or
**HDFC** bank "Detailed Statement" Excel export (`.xls` / `.xlsx`) into a clean
file that [Moneydance](https://moneydance.com/)'s **Text File Importer** can
read.

The bank is **detected automatically** from the statement's own header row, so
you just drop the file in — no need to tell the app which bank it came from.

These raw exports are awkward to import directly:

- Each has a block of metadata rows (name, address, account number, IFSC,
  statement period) sitting **above** the transaction table.
- Each has a summary / legend block sitting **below** the table.
- Dates come in inconsistent formats — ICICI uses commas (`05,06,2026`), HDFC
  uses a 2-digit year (`05/06/26`), SBI uses `02/06/2026`.
- HDFC puts a row of asterisks (`********`) between the header and the first
  real transaction.
- SBI wraps long transaction descriptions across multiple lines inside a single
  cell.
- Amounts can carry Indian-style thousand separators (`1,51,302.40`) that would
  collide with CSV commas.

This app finds the real transaction table by its header, keeps only the
transactions, normalises every date to `dd/MM/yyyy`, strips thousand-separator
commas from amounts, collapses multi-line descriptions onto one line, and writes
the result as **CSV** or **tab-delimited TXT**.

## Output layout (same for every bank)

The output always has these eight columns, in this order:

| S No. | Value Date | Transaction Date | Cheque Number | Transaction Remarks | Withdrawal | Deposit | Balance |

which map in Moneydance to:

> Ignore, **Date**, Ignore, Ignore, **Description**, **Debit Amount**, **Credit Amount**, **Balance**

Because the layout is identical across banks, **one Moneydance column mapping
works for all three**. Each bank simply fills the columns it has and leaves the
rest blank (for example, SBI has no "S No." column, so that cell is empty).

### What maps from where

| Output column | ICICI | SBI | HDFC |
| --- | --- | --- | --- |
| Value Date → **Date** | Value Date | Date | Date |
| Transaction Remarks → **Description** | Transaction Remarks | Details | Narration |
| Withdrawal → **Debit** | Withdrawal | Debit | Withdrawal Amt. |
| Deposit → **Credit** | Deposit | Credit | Deposit Amt. |
| Balance | Balance | Balance | Closing Balance |
| Cheque Number | Cheque Number | Ref No/Cheque No | Chq./Ref.No. |

## Features

- Drag-and-drop **or** Browse to select a file.
- Automatic bank detection (ICICI / SBI / HDFC) by header text.
- Choose CSV or tab-delimited output each time.
- Optional header row (leave off for Moneydance, which imports every row).
- Auto-detects the table, so it keeps working even if the number of
  transactions changes month to month.
- No Excel/Office install required (uses ExcelDataReader).

## A note on password-protected SBI files

SBI (and occasionally other banks) protect statement downloads with a password.
Password-protected files **cannot be read directly** — the app will detect this
and tell you what to do:

1. Open the file in Excel and enter its password.
2. Save a copy **without** a password
   (File → Save As → Tools → General Options → clear the password).
3. Run that unprotected copy through this app.

## Requirements

- Windows 10/11
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) (to build)

## Build & run

```bash
dotnet build
dotnet run --project src/ICICIStatementConverter
```

## Publish a standalone .exe

Produces a single self-contained executable you can double-click — no .NET
install needed on the target machine:

```bash
dotnet publish src/ICICIStatementConverter -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

The `.exe` will be under
`src/ICICIStatementConverter/bin/Release/net8.0-windows/win-x64/publish/`.

## Using it with Moneydance

1. Convert your statement with this app.
2. In Moneydance: **File → Import** (or **Extensions → Text File Importer**).
3. Settings:
   - **Field Delimiter:** Comma (for CSV) or `[tab]` (for TXT)
   - **Date Format:** Day Month Year
   - **Decimal Point:** `.`
4. **Column mapping:** Ignore, Date, Ignore, Ignore, Description,
   Debit Amount, Credit Amount, Balance.
5. Import into a **Test** account first to confirm dates and +/- signs, then
   re-import into your real account.

## Project layout

```
ICICIStatementConverter/
├─ ICICIStatementConverter.sln
├─ README.md · LICENSE · .gitignore
└─ src/ICICIStatementConverter/
   ├─ ICICIStatementConverter.csproj
   ├─ App.xaml(.cs)
   ├─ MainWindow.xaml(.cs)     ← the UI
   └─ StatementConverter.cs    ← bank detection + parsing/cleaning logic
```

### Adding another bank

All bank-specific logic lives in `StatementConverter.cs` as a list of
`BankProfile` entries. Each profile says how to recognise that bank's header row
and which column each output field comes from. To add a bank, add one more
profile — no other code needs to change. Detection is by header text, so it
keeps working as long as the header names are stable.

## Ideas for later

- Built-in decryption so password-protected SBI files can be opened directly
  (currently they must be unprotected in Excel first).
- Emit OFX/QIF directly instead of CSV.
- Remember your last-used output format.
- Batch-convert a whole folder of statements.

## License

MIT — see [LICENSE](LICENSE).

## Note on privacy

Your statements never leave your machine — this app reads the file locally and
writes the output locally. The `.gitignore` is set up to **not** commit any
`.xls` / `.xlsx` files or converted output, so you don't accidentally push your
bank data to GitHub.
