# Excel VBA Accounting Automation Toolkit

Two Excel VBA projects that automate the repetitive parts of bookkeeping and audit work, built by **Aayush Bhatt** (Accounting & Financial Management, University of Waterloo) in August–September 2026.

## 1. Accounting Automation Toolkit: journal entries to financial statements

Enter journal entries once, run one macro (`RebuildAll`), and the workbook regenerates the full accounting cycle from scratch:

- **General Ledger**: one block per account, transactions sorted by date, with a running balance based on each account's normal balance
- **Trial Balance**: checks that total debits equal total credits and flags any difference
- **Income Statement**: revenue, expenses and net income
- **Balance Sheet**: current and fixed assets, current and long-term liabilities, and equity including net income, with an Assets = Liabilities + Equity check
- **Cash Flow Statement (indirect method)**: net income, non-cash add-backs (e.g. depreciation), working-capital changes, investing and financing activities, reconciled to the ending cash balance
- **Validation Log**: flags journal rows with an invalid date, a missing amount, an account not on the Chart of Accounts, or the same account on both sides

Files: `Accounting_Automation_Toolkit.xlsm` (workbook with macros and sample data), `Accounting_Automation_Toolkit.xlsx` (macro-free template), `RebuildAll.bas` (source code)

## 2. Accounting Toolkit: AP/AR and audit workflow macros

A library of macros for cleaning and checking bookkeeping data:

- **ReconcileTwoLists**: matches two lists (e.g. AP subledger vs. GL, AR invoices vs. deposits) and colour-codes unmatched items on each side
- **HighlightDuplicates / RemoveDuplicateRows**: catches duplicate invoices and entries
- **HighlightMissingData**: flags blank required fields before month-end close or an audit sample pull
- **CleanSelectedData**: trims spaces, strips non-printable characters, standardizes text case and converts numbers stored as text
- **PasteValuesVisibleOnly**: filter-safe paste into visible rows only
- **ConvertFormulasToValues** and **RemoveAllFormatting**
- **Audit Log**: every macro run is recorded with timestamp, user, action and range
- **QuickCleanupPass**: runs cleaning, missing-data and duplicate checks in one click

Files: `Accounting_Toolkit.xlsm` (workbook with macros and sample data), `Accounting_Toolkit.xlsx` (macro-free template), `modAccountingToolkit.bas` (source code)

## How to use

1. Download an `.xlsm` workbook and open it in Excel (desktop).
2. Click **Enable Content** to allow macros.
3. Press **Alt+F8**, choose a macro, and click **Run**.

To add the macros to your own workbook, press **Alt+F11**, choose **File > Import File**, select the `.bas` file, and save as a Macro-Enabled Workbook (`.xlsm`).

All data in these workbooks is sample data for testing.

## Skills

Excel, VBA, double-entry bookkeeping, financial statement preparation, AP/AR reconciliation, data validation, audit trail design
