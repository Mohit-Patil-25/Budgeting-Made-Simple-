# Household & Group Financial Management System

A zero-cost, cloud-native **double-entry accounting and group expense management system** built on **Google Sheets** and **Google Apps Script**, featuring a mobile-first 4-tab Web App UI.

## Architecture

```mermaid
flowchart LR
  UI["Web App UI (Form.html)"] -->|google.script.run| API["WebAppApi.gs / Code.gs"]
  Gmail["Bank Email Alerts"] -->|Hourly Trigger| Import["Phase2.gs (Pending Review)"]
  Import -->|Approve| API
  API -->|LockService + Paise Math| Ledger["Append-Only Ledger Sheet"]
  Ledger -->|SUMIFS| Views["Accounts, People, Budgets, Dashboard"]
  API -->|HTML -> PDF Blob| PDF["Monthly PDF Report"]
  API -->|DriveApp| Drive["Finance Receipts Folder"]
```

## Key Features
- **4-Tab Mobile-First Web App (`Form.html`)**:
  - **Add**: Quick-Add templates, Equal/Percent/Ratio/Custom expense splitting, and Google Drive receipt photo upload.
  - **Dashboard**: Live KPIs (Total Balance, Monthly Spend, Left to Collect, Left to Give, Remaining Budget, Net Position), search & filter, and **Download PDF** report.
  - **Pending**: In-app approval/rejection queue for imported bank/email transactions.
  - **Ledgers**: Person-wise net balances, **Smart Settlement Optimizer**, **One-Tap WhatsApp Reminder Copy**, and **Settle Up**.
- **Double-Entry Paise-Level Accounting (`Code.gs`)**:
  - Integer paise math with deterministic largest-remainder rounding.
  - `LockService` concurrency protection and immutable `VOID` reversals (no silent deletes).
- **Simplified Sheet View & Demo Mode (`SetupWizard.gs`)**:
  - `setupSimpleView()` hides internal system tabs (`Ledger`, `Expense Splits`, `Audit Log`, `Categories`, `Monthly Reports`) to keep the spreadsheet clean.
  - `loadDemoData()` and `resetToCleanLedger()` for instant testing.
  - `installWeeklyDigestTrigger()` for automated Sunday email summaries.

## Installation
1. Create a new Google Sheet and open **Extensions → Apps Script**.
2. Copy `Code.gs`, `Phase2.gs`, `Phase3.gs`, `WebAppApi.gs`, `SetupWizard.gs`, and `Form.html` into the project.
3. Reload the spreadsheet and run **Finance → Setup sheets** and **Finance → Setup phase 2-3**.
4. Deploy as a **Web App** (**Deploy → New deployment → Web app**) for mobile access.

## Running Unit Tests
```bash
node test_accounting.js
```
