# Busy 21 Statement Desk

Convert PDF, Excel, and CSV bank statements into Busy 21 voucher import `.xlsx` files (`Payment`, `Receipt`, `Contra`) using a local desktop UI.

## Setup

```powershell
pip install -r requirements.txt
```

## Run

- **Web UI (local server):**
  ```powershell
  python server.py
  ```
  or double-click `Run_Bank_To_Busy.bat`.
- **Desktop window (Edge WebView2):**
  ```powershell
  python desktop_app.py
  ```

On first run, the app creates local `companies.json`, `name_aliases.json`, `party_accounts.json`, and `workbench_history.db` starting from a blank `"Sample Company"` placeholder. Rename or add your real companies inside the app UI.

## Privacy / Data Safety

All client data files (`companies.json`, `name_aliases.json`, `party_accounts.json`, `workbench_history.db*`, `exports/`, `saved_statements/`, `*.pdf`, `*.xlsx`, `*.csv`, `*.DAT`, `*.exe`, `*.rar`, `*.zip`) are listed in `.gitignore` and must never be committed to GitHub.
