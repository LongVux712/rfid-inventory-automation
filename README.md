# RFID Inventory Automation (PostgreSQL → Scheduled Host ETL → Excel VBA Lookup)

An end-to-end, lightweight manufacturing inventory reconciliation workflow built for shop-floor barcode/RFID scanning teams operating under enterprise IT restrictions.

A **single dedicated Windows host** periodically extracts active RFID-to-order mappings from PostgreSQL into an atomically updated shared CSV, while **inventory operators run a zero-install Excel `.xlsm` client** locally to scan RFID tags, refresh master data in one click, auto-`VLOOKUP` order metadata, and detect duplicate or unmatched scans in real time.

---

## Architecture

```mermaid
flowchart LR
    DB[(PostgreSQL ODS\nRead-Only Session)]
    Host["Dedicated Host PC\nWindows Task Scheduler (every 3h)\nPython + psycopg2 (no pandas)"]
    Share[("Shared SMB Folder\nmaster_data.csv\n(Atomic Temp + os.replace)")]
    Scanner["Barcode / RFID Scanner\n(Keyboard Wedge)"]
    Excel["Operator Desktop\nExcel .xlsm Client\n(Zero Python Install)"]

    DB -->|"CTE Query (<1s)\nconnect & statement timeouts"| Host
    Host -->|"UTF-8 BOM CSV\nRetry-on-lock + Rotating Log"| Share
    Scanner -->|"Continuous scan + Enter\nText-formatted column (@)"| Excel
    Share -->|"One-click ADODB.Stream load\nVLOOKUP + Duplicate & KPI check"| Excel
```

---

## Key Engineering Highlights & Design Decisions

### 1. Sub-Second, Single-Dependency Python ETL (`<1s` for 3,000+ rows)
- **Before:** Depended on `pandas` + `SQLAlchemy` (~100 MB across 15+ transitive packages), configured a 25-connection web-server pool for a one-shot CLI job, and risked silent `int -> float64` coercion (`9001001` → `9001001.0`) whenever nullable numeric columns contained `NULL`, breaking Excel `VLOOKUP`.
- **After:** Uses direct `psycopg2` (1 dependency: `psycopg2-binary`) + Python stdlib `csv.writer`, explicit `COALESCE(schedule::text, '')`, read-only DB sessions (`readonly=True, autocommit=True`), and `connect_timeout` / `statement_timeout` safeguards.

### 2. Crash-Safe Atomic File Replacement over SMB
- Writing directly to a shared network CSV risks truncated or blank files if the network drops or an operator reads mid-write.
- `write_csv_atomic()` writes to a sibling temporary file (`tempfile.mkstemp`), flushes to disk (`os.fsync`), and swaps via `os.replace()` with exponential/fixed retry backoff on Windows SMB sharing locks (`PermissionError` / WinError 5, 32, 33). Temporary files are always cleaned up on failure, and an empty `0`-row result aborts before overwriting the last known good dataset.

### 3. Zero-Install Client Design for Enterprise IT Environments
- **Single-host automation:** Only one host machine needs Python, `psycopg2-binary`, and DB credentials (configured via `.env` / environment variables). Operators' PCs need **no Python, no DB drivers, and no DB passwords**.
- **Local Excel copy + shared CSV:** Running the `.xlsm` locally on each operator's Desktop avoids Microsoft 365 network-share macro blocks and eliminates multi-user workbook edit locks, while every client reads the same fresh `master_data.csv` from the shared folder.
- **Scanner-safe Excel VBA:**
  - Uses `ADODB.Stream` (UTF-8 BOM aware, bulk 2D array write) so reading `master_data.csv` takes milliseconds and never holds a file lock against the host.
  - Pre-formats the scan column as Text (`@`) to prevent Excel scientific-notation corruption (`E+23`) or dropped leading zeros.
  - Automatically flags **`OK`**, **`Duplicate`** (double-scans via running `COUNTIF`), and **`Not Found`**, and repositions the cursor to the next empty row for uninterrupted scanning.

---

## Project Structure

```text
rfid-inventory-automation/
├── src/
│   └── export_master_data.py        # Production ETL script (env-driven, atomic write, retry, logging)
├── scripts/
│   ├── build_excel_template.ps1     # Reproducible Excel .xlsm template generator (sample data)
│   ├── install_host.bat             # 1-click host setup (Python, isolated venv, Task Scheduler)
│   └── run_export.bat               # Manual/CLI runner wrapper
├── excel/
│   └── RfidInventoryLookup.bas      # Importable Excel VBA module for barcode scanning & lookup
├── sample_data/
│   └── master_data.sample.csv       # Synthetic sample dataset for local testing & demos
├── tests/
│   └── test_export_master_data.py   # Unit tests (atomic write, lock retry, empty-guard, SQL safety)
├── .env.example                     # Configuration template (zero hardcoded secrets)
├── .gitignore
├── requirements.txt
└── LICENSE
```

---

## Quick Start

### 1. Host Setup (Run Once on the Dedicated Host PC)
1. Copy `.env.example` to `.env` and fill in your read-only PostgreSQL credentials and target `OUTPUT_CSV_PATH`.
2. Double-click `scripts\install_host.bat` (or set up manually):
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\python.exe -m pip install -r requirements.txt
   .\.venv\Scripts\python.exe src\export_master_data.py
   ```
   `install_host.bat` creates an isolated per-user virtual environment (`%LOCALAPPDATA%\RfidInventoryEnv`), resolves mapped network drives to UNC paths, and registers a silent (`pythonw.exe`) Windows Task Scheduler job running every **3 hours** (configurable via `INTERVAL_MINUTES`).

### 2. Excel Client Setup (Inventory Staff PCs)
1. Run `powershell -ExecutionPolicy Bypass -File scripts\build_excel_template.ps1` to generate a styled `.xlsm` template (`excel\RFID_Inventory_Template.xlsm`) pre-loaded with sample data (or build manually on a sheet named `InventoryScan` with Column `A` formatted as **Text `@`**).
2. Press `Alt + F11` → **File → Import File...** → select `excel/RfidInventoryLookup.bas`.
3. Update `MASTER_CSV_PATH` at the top of `modRfidInventory` to point to your shared `master_data.csv` (or `sample_data\master_data.sample.csv` to try it offline).
4. Insert two buttons on rows `2–3` (frozen pane above row `5`) and assign:
   - **`RefreshAndLookup`** (refresh `MasterData`, run `VLOOKUP`, flag duplicates/missing tags)
   - **`ClearScannedData`** (reset scan rows for a new counting session)
5. Save as `.xlsm` on the operator's local drive (e.g., Desktop) so multiple operators can count concurrently without SMB macro blocks or file lock conflicts.

### 3. Run Unit Tests
```powershell
python -m unittest discover -s tests -v
```

---

## Security & Operational Practices
- **No secrets in version control:** Credentials and server hostnames are injected via `.env` or host OS environment variables (`.env` is gitignored).
- **Least-privilege DB access:** Connects with `readonly=True, autocommit=True` and strict `connect_timeout` / `statement_timeout`.
- **SQL safety:** Configurable schema names are strictly validated against `^[A-Za-z_][A-Za-z0-9_]*$`, and prefix rules / date windows are passed as bound query parameters.
- **Data privacy:** Real production datasets, logs, and populated workbooks are excluded via `.gitignore`; `sample_data/master_data.sample.csv` contains synthetic placeholder records only.
