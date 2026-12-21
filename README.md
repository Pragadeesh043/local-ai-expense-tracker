# Local AI Expense Tracker

A Windows expense tracker with an interactive WebView2 dashboard, recurring category budgets, and a local assistant that supports follow-up questions. Log income and expenses in plain language, reconcile bank passbooks, and keep an Excel report up to date. Ollama processes notes locally and SQLite stores the ledger.

## Download for Windows

[Download ExpenseTracker.exe](https://github.com/Pragadeesh043/local-ai-expense-tracker/releases/latest/download/ExpenseTracker.exe) for Windows x64. Open the downloaded file to launch the app. It uses the Microsoft Edge WebView2 Runtime and a local Ollama installation for AI features.

## Screenshots

These screenshots use a sample ledger.

![Dashboard with cash flow and category spending charts](docs/screenshots/dashboard.png)

![Recurring category budgets and spending progress](docs/screenshots/budgets.png)

![Monthly spending comparison and month-end checklist](docs/screenshots/monthly-review.png)

## Windows quick start

Install Python 3.11 or newer, Node.js for the frontend build, the Microsoft Edge WebView2 Runtime, and [Ollama for Windows](https://ollama.com/download/windows). Start Ollama, then run these commands from the project folder in PowerShell.

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
ollama pull qwen3.5:4b
npm --prefix frontend ci
npm --prefix frontend run build
.\.venv\Scripts\python.exe launch_web_desktop.pyw
```

Enter a test note such as `salary 75000 today + cab 490 UPI yesterday + lunch 330 cash yesterday`. The app can save clear notes automatically. If a note needs review, you can edit or remove the extracted entries before saving. Press **Ctrl+Enter** to submit a note.

Use **Settings → Check Ollama** if the model is unavailable. **Manual entry**, browsing the ledger, and common balance and arithmetic questions work with Ollama offline.

## Local agents

The desktop app uses LangGraph to route each request through a supervisor and the relevant expense, income, or ledger analysis specialist. LangChain calls the configured local Ollama model with thinking disabled. The supervisor checks worker results against the original note. Review is required when part of a batch is missing or inconsistent. SQLite writes and ledger calculations stay in Python.

## Desktop features

| Screen | What you can do |
| --- | --- |
| **Dashboard** | Choose a month and currency. View a 12-month cash-flow chart, category spending, month-over-month changes, top merchants, and payment methods. Select a chart point or category to open matching transactions. |
| **Transactions** | Search and filter by month, currency, category, or type. Add, edit, and delete entries. |
| **Log** | Record expenses and income from one note. Review ambiguous entries, switch to manual entry, or undo the most recent saved batch. |
| **Monthly review** | Compare spending against the previous month and a recent average, inspect what drove changes, and track month-end checks. |
| **Budgets** | Set recurring monthly spending limits for each category and currency. See spending, remaining allowance, and any amount over budget. |
| **Ask** | List transactions, compare periods, calculate totals, and ask follow-up questions. Open **View matching transactions** to inspect the rows behind a ledger answer. |
| **Passbook** | Compare a bank PDF with the ledger and import only the rows you approve. |
| **Settings** | Check Ollama, import an existing workbook, retry the Excel export, or enable **Reduce motion**. |

The dashboard shows opening balance, income, spending, closing balance, and savings rate. Each currency has a separate running balance. If October ends at ₹500 and November has ₹125 in spending with no income, November ends at ₹375. Empty months carry the balance forward, and the savings rate uses the selected month’s income and spending.

### Category budgets

A limit starts in the month selected when you save it and repeats in later months. Changing it in a later month preserves earlier limits. Unused allowance expires at the end of each month. Enter 0 to turn off a limit from the selected month onward.

### Monthly review and month-end checklist

Choose **Monthly review** and select a month and currency. Compare spending with the previous month and up to three prior months, then open the transactions behind changes in categories and merchants. The checklist flags expenses in OTHERS, possible duplicates, and budget overruns. Complete the two manual checks and choose **Mark reviewed**. Progress is saved locally per month and currency. Later ledger or budget changes can reopen a completed review.

### Ask follow-ups

1. Ask **How much did I spend on food this month?**
2. Ask **What about last month?** Ask keeps the spending metric, category, and currency while changing the date range.
3. Use **View matching transactions** to inspect the rows in the answer.

A standalone question uses its own filters. **Clear conversation** or closing the app clears the in-memory follow-up context. Ordinary arithmetic and common balance questions also work when Ollama is unavailable.

### WebView2 and the fallback app

The desktop executable bundles a React and TypeScript interface and Apache ECharts. The interface assets load locally, and Python handles ledger calculations, Excel export, Ollama, and passbook processing. To open the Tkinter fallback from the project folder, run `.\.venv\Scripts\python.exe -m expense_tracker.desktop`. Both interfaces use the same ledger and Excel report paths by default.

## Reconcile an e-passbook

Open **Passbook** and choose a PDF using the Date, Particulars, Deposits, Withdrawals, and Balance layout. The app reads embedded text first. For scans, install Tesseract with English language data and make it available on PATH or at its standard Windows installation path.

Compare the extracted rows with the desktop ledger. You can inspect possible matches, pair a statement row with an existing transaction, and edit and approve new transactions individually. Each existing transaction can be paired once. Approve only the transactions you want to add, then choose **Import approved**. The app refreshes the Excel report after saving. A page that cannot be read is flagged in the review screen, and rows from readable pages remain available.

PDFs are processed locally without Ollama. The app leaves the original file in place and saves only the approved transaction fields. It does not retain PDF passwords or original bank narration.

## Ledger and Excel report

| File | Default Windows location |
| --- | --- |
| SQLite ledger | `%LOCALAPPDATA%\Expense Tracker\transactions.sqlite3` |
| Generated Excel report | `%USERPROFILE%\Documents\Expense Tracker\expenses.xlsx` |

- When an `expenses.xlsx` workbook is present in the launch directory, the app can import it once per ledger. Use **Settings → Import existing workbook** or `--import-from PATH` to choose a different source. The import leaves the source file intact.
- Make corrections in **Transactions**. The app regenerates its Excel report with a dashboard, filterable **Expenses** and **Income** sheets, and a **Monthly Summary** with opening balances, net changes, and closing balances by currency.
- When Excel locks the generated report, transactions still save to SQLite. Close the workbook to let the app retry, or use **Settings → Retry Excel update**.

Use `--data DIRECTORY` to choose another ledger folder and `--report PATH` to choose another report file. Keep the import workbook and the report at separate paths.

## Build the Windows executable

From the project folder, run the Python setup in **Windows quick start**, then build the frontend and package the app.

```powershell
npm --prefix frontend ci
npm --prefix frontend run build
.\.venv\Scripts\python.exe -m pip install pyinstaller
.\.venv\Scripts\python.exe -m PyInstaller --onefile --windowed --name ExpenseTracker --add-data "frontend/dist;frontend/dist" --collect-all webview --collect-all pythonnet --collect-all clr_loader --collect-all pypdfium2_raw --hidden-import PIL.Image launch_web_desktop.pyw
```

Open `dist\ExpenseTracker.exe`. The executable uses the installed WebView2 Runtime and connects to your local Ollama model for AI features. When launching the executable outside the project folder, select your existing workbook from **Settings** if you want to import it.

## Command line

The CLI writes directly to its own Excel workbook, independently of the desktop ledger. Use a separate workbook from the report generated by the desktop app.

```powershell
.\.venv\Scripts\python.exe -m expense_tracker check --model qwen3.5:4b
.\.venv\Scripts\python.exe -m expense_tracker add --model qwen3.5:4b "cab 490 UPI yesterday"
.\.venv\Scripts\python.exe -m expense_tracker add-income "salary 75000 today"
.\.venv\Scripts\python.exe -m expense_tracker list -n 5
.\.venv\Scripts\python.exe -m expense_tracker list --income
.\.venv\Scripts\python.exe -m expense_tracker summarize
```

`add` and `add-income` show a preview before saving. Use `-y` to skip confirmation. Use `chat` for interactive entry and start a line with `income ` to record income. The CLI sorts its workbook by date and rebuilds its dashboard after each write. Use `summarize` after editing the workbook by hand.

## Configuration

| Variable | Default | Applies to |
| --- | --- | --- |
| `EXPENSE_MODEL` | Desktop `qwen3.5:4b`, CLI `qwen2.5-coder:1.5b` | Local Ollama model. Use `--model` to override it on commands that accept the flag. |
| `OLLAMA_URL` | `http://localhost:11434` | Ollama endpoint. The desktop app requires a loopback address. |
| `EXPENSE_XLSX` | `expenses.xlsx` | Desktop import source and CLI workbook. The desktop report uses `--report`. |
| `EXPENSE_SHEET` | `Expenses` | Name of the expense sheet for import and CLI writes. |
| `EXPENSE_CURRENCY` | `INR` | Default currency for the desktop app and CLI. |
| `EXPENSE_TIMEOUT` | `120` seconds | Timeout for Ollama requests. |
| `EXPENSE_RETRIES` | `2` | CLI retries for invalid model output. |
| `EXPENSE_SORT` | `desc` | CLI workbook date order. Set `asc` for oldest first. |
| `EXPENSE_TOTALS` | `1` | CLI monthly total rows. Set `0` to omit them. |

## Tests

```powershell
npm --prefix frontend run build
.\.venv\Scripts\python.exe -m pytest -q
```
