Project: reconciliation_automation

Purpose:
- Reconcile bank statement (`bank_statement.xlsx`) against internal transactions (`internal_transactions.xlsx`) and persist results to an Access database table `ReconciliationResult`.

How it works:
- Reads Excel files with headers using `ExcelDataReader`.
- Compares `Reference` (bank) to `InvoiceID` (internal).
- Marks matches as "Matched (Gross)" or "Matched (Net)" (net = expected minus `Fee` when `PaymentType` == "Net"), otherwise "Unmatched".
- Persists results into Access table `ReconciliationResult`.

Important files:
- `Program.cs` — reconciliation logic and DB insert.
- `bank_statement.xlsx`, `internal_transactions.xlsx` — input Excel files (place in project folder or update paths).
- `ReconciliationDB.accdb` — Access DB (path set in `accessConnection`).

Database schema (Access):
- Table `ReconciliationResult` with columns:
  - `ID` COUNTER PRIMARY KEY (optional)
  - `[Reference]` TEXT(255)
  - `[Counterparty]` TEXT(255)
  - `[BankAmount]` DOUBLE
  - `[ExpectedAmount]` DOUBLE
  - `[Status]` TEXT(255)

Prerequisites:
- Visual Studio / .NET tooling (project targets .NET 10).
- Install OLE DB provider for Access (Microsoft Access Database Engine).
- NuGet packages: `ExcelDataReader`, `ExcelDataReader.DataSet`.

Run:
1. Ensure `ReconciliationDB.accdb` exists and `ReconciliationResult` table is created.
2. Place Excel files next to the executable or update paths in code.
3. Build and run in Visual Studio or `dotnet run`.

Notes:
- Do not commit large binaries (Access DB, Excel files). Add them to `.gitignore`.
- To push to GitHub using HTTPS, use a Personal Access Token (PAT) when prompted or authenticate via `gh auth login`.

## If you encounter issues with this repository, please download the .zip file. It contains the project folder with all necessary Excel and Access files. ##
