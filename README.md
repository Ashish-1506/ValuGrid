# ValuGrid

## Autonomous Product Control & Valuation Engine

Trading desks submit internal marks that can drift from independent market consensus. Before financial reporting, Product Control must identify valuation breaks, quantify bid-offer liquidity reserves, and recognize stale-market and model uncertainty. Disconnected spreadsheets and manual review make these controls difficult to apply consistently and leave gaps in the evidence trail.

ValuGrid combines precision-28 Python `Decimal` valuation, normalized SQLite storage with immutable audit triggers, and an Excel VBA control workbench in one deterministic workflow. It calculates Independent Price Verification (IPV), Fair Value Adjustments (FVA), and Prudent Value Adjustments (PVA), classifies exceptions, and produces an auditable control pack.

## Architecture

```mermaid
flowchart LR
    subgraph Inputs
        POS["Front Office Desk Positions<br/>CSV"]
        QUO["Independent Market Quotes<br/>CSV"]
        TOL["Tolerance Rules<br/>JSON"]
    end

    VALID["Loader and Frozen<br/>Pydantic v2 Models"]
    ENGINE["Python Decimal Engine<br/>IPV | Bid-Offer FVA | Stale PVA | Level-3 PVA"]
    STORE["SQLite Control Store<br/>valuation_runs | desk_positions | market_quotes<br/>tolerance_rules | valuation_results"]
    AUDIT["audit_log<br/>BEFORE UPDATE / DELETE triggers"]
    VIEWS["vw_desk_summary<br/>vw_red_amber_exceptions"]
    XLSX["openpyxl Four-Tab Excel Pack"]
    SIDE["JSON Summary<br/>CSV Exception Feed"]
    VBA["ValuGrid_Control_Pack.xlsm<br/>modMainController | modDBBridge | modAuditSignOff"]

    POS --> VALID
    QUO --> VALID
    TOL --> VALID
    VALID --> ENGINE --> STORE
    STORE --> AUDIT
    STORE --> VIEWS
    VIEWS --> XLSX
    VIEWS --> SIDE
    XLSX --> VBA
    SIDE --> VBA
```

Python and SQL are the source of truth for deterministic calculations, persistence, and reconciliation. VBA is the operational control surface: it validates workbook inputs, invokes the CLI, imports outputs, applies RAG formatting, exports a PDF, and records sign-off without duplicating valuation formulas.

## Technology Stack

- **Core Runtime & Precision:** Python `>=3.12`; built-in `decimal.Decimal` with `localcontext(prec=28)`. `pyproject.toml` declares Pydantic `>=2,<3`, pandas `>=2,<4`, and openpyxl `>=3,<4`; pinned runtime versions are Pydantic `2.14.4`, pandas `3.1.2`, and openpyxl `3.1.5`.
- **Data Modeling & Persistence:** Pydantic v2 frozen and strict models; Python `sqlite3`; SQLite foreign keys, exact-Decimal SQL functions, SQL views, and audit triggers. CSV and JSON parsing use the Python standard library.
- **Reporting & VBA Workbench:** openpyxl `3.1.5` creates the four-tab report; modular Excel VBA `.bas` files provide the controller, database bridge, and audit/sign-off workbench. The macro-enabled workbook is `ValuGrid_Control_Pack.xlsm`.
- **Verification & Quality Gates:** pytest `9.2.0`, Hypothesis `6.170.28`, Ruff `0.17.6`, mypy `2.4.1`, and `types-openpyxl` `3.1.5.20261204`; exact pins are maintained in `requirements*.txt`.

## Key Features

### Deterministic Decimal Valuation & Reserve Engine

For each quoted position, ValuGrid calculates Desk MtM and Independent MtM in USD, IPV price variance in basis points and P&L variance in USD, Bid-Offer FVA, Stale-Quote PVA, and Level-3 Model PVA. All monetary, price, spread, and IPV arithmetic runs in a local Decimal context with precision 28; the financial calculations do not use binary floating-point.

### Exception Classification & Graceful Degradation

RAG classification compares absolute IPV basis points with the position's tolerance rule: at or below `green_bps` is GREEN, above green through `amber_bps` is AMBER, and above amber is RED. A quote becomes stale only when its age is strictly greater than `max_quote_age_hours`; a stale quote is at least AMBER and an IPV breach can escalate it to RED. Missing quotes are RED. Batch mode produces a RED valuation record for a missing quote rather than aborting the desk run; `strict_mode=True` raises `MissingMarketDataError`. Because the missing quote also removes its FX rate, the batch fallback uses a documented 1:1 FX assumption, zero Independent MtM, and a full-desk-exposure FVA placeholder with configured PVA where applicable.

### Immutable SQLite Audit Store & Analytical Views

Financial Decimal fields are stored as exact `TEXT`, not SQLite `REAL`, so conversion to binary floating-point is avoided. Each application connection enables foreign keys; `valuation_results` references both the run and its run-scoped position. Triggers `trg_audit_no_update` and `trg_audit_no_delete` abort attempts to modify or delete any `audit_log` row. `vw_desk_summary` aggregates desk MtM, IPV, reserves, and RAG counts; `vw_red_amber_exceptions` exposes RED and AMBER positions ordered by absolute IPV P&L difference.

### Excel VBA Control Workbench

`modMainController` runs the CLI synchronously, refreshes `Desk_Summary` and `Exceptions`, and applies RAG colors. `modDBBridge` validates input files and exports the summary and exception sheets to PDF. `modAuditSignOff` submits a controller comment to the Python sign-off command, updates workbook status, and protects the control sheets. The `Control_Panel` named ranges are `rngPositionsPath`, `rngQuotesPath`, `rngTolerancesPath`, and `rngPythonExe`; `rngRunId` and `rngRunStatus` carry run and sign-off state. VBA handles operational workflow and presentation while valuation math remains in Python.

## Mathematical Formulation

Let $N$ be notional, $P_D$ the desk price, $P_B$, $P_M$, and $P_A$ the independent bid, mid, and ask, and $X$ the quote FX rate to USD.

```text
Desk MtM USD              = N * P_D * X
Independent MtM USD       = N * P_M * X
IPV price difference      = P_D - P_M
IPV P&L difference USD    = Desk MtM USD - Independent MtM USD
IPV difference bps        = (abs(P_D - P_M) / P_M) * 10000
Bid-Offer FVA USD          = 0.5 * abs(N) * (P_A - P_B) * X
Quote age hours           = (as_of_ts - quote_timestamp).total_seconds() / 3600
Stale-Quote PVA USD        = abs(Independent MtM USD) * stale_penalty_bps * 0.0001
                             if quote_age_hours > max_quote_age_hours, otherwise 0
Level-3 Model PVA USD      = abs(Independent MtM USD) * level3_model_bps * 0.0001
                             if fair_value_level == LEVEL_3, otherwise 0
Total adjustment USD       = Bid-Offer FVA + Stale-Quote PVA + Level-3 Model PVA
```

For a missing quote in batch mode, the implementation assumes $X=1$, sets Independent MtM to zero, sets IPV price difference to the desk price and IPV P&L difference to Desk MtM, assigns `10000` IPV bps, and uses the absolute desk exposure as the FVA placeholder. Configured stale and Level-3 penalties are applied to that fallback exposure.

## Repository Layout

```text
ValuGrid/
|-- .github/
|   `-- copilot-instructions.md
|-- .gitignore
|-- ValuGrid_Control_Pack.xlsm
|-- data/raw/
|   |-- .gitkeep
|   |-- desk_positions.csv
|   |-- market_quotes.csv
|   `-- tolerance_rules.json
|-- docs/
|   `-- VBA_ASSESSMENT_PREP.md
|-- outputs/
|   `-- .gitkeep
|   # Generated DB, reports, and sidecars are git-ignored
|-- scripts/
|   |-- check_pins.py
|   `-- generate_sample_data.py
|-- sql/
|   |-- schema.sql
|   `-- views.sql
|-- src/valugrid/
|   |-- __init__.py
|   |-- __main__.py
|   |-- cli.py
|   |-- controls.py
|   |-- db.py
|   |-- db_inputs.py
|   |-- errors.py
|   |-- loader.py
|   |-- models.py
|   |-- reporting.py
|   `-- valuations.py
|-- tests/
|   |-- conftest.py
|   |-- edge/
|   |   |-- __init__.py
|   |   `-- test_adversarial.py
|   |-- property/
|   |   |-- __init__.py
|   |   |-- test_invariants.py
|   |   |-- test_models.py
|   |   `-- test_valuations.py
|   `-- unit/
|       |-- __init__.py
|       |-- test_cli.py
|       |-- test_db.py
|       |-- test_errors.py
|       |-- test_loader.py
|       |-- test_models.py
|       |-- test_sample_data.py
|       `-- test_valuations.py
`-- vba/
    |-- modAuditSignOff.bas
    |-- modDBBridge.bas
    `-- modMainController.bas
```

## Run Locally

Prerequisites: Python 3.12, `uv` or `pip`, and Microsoft Excel desktop on Windows to run the `.xlsm` macros. The Python CLI and generated `.xlsx` report do not require Excel.

From the repository root in PowerShell, create a virtual environment and install the pinned development dependencies plus ValuGrid in editable mode:

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt -e .
```

Or use `uv`:

```powershell
uv venv --python 3.12 .venv
uv pip install --python .venv\Scripts\python.exe -r requirements-dev.txt -e .
```

Generate the reproducible synthetic inputs:

```powershell
.\.venv\Scripts\python.exe scripts\generate_sample_data.py
```

## Reproducible Control & Sign-Off Demonstration

### Step 1: Generate the sample control population

The seeded generator writes 120 positions across Macro Rates, G10 FX, Corporate Credit, and Equity Derivatives. It includes six intentional IPV breaches, four stale quotes, two missing quotes, and Level 3 positions. Seed `42` is the default.

```powershell
.\.venv\Scripts\python.exe scripts\generate_sample_data.py --seed 42
```

### Step 2: Run the control pipeline

```powershell
.\.venv\Scripts\python.exe -m valugrid run `
  --positions data\raw\desk_positions.csv `
  --quotes data\raw\market_quotes.csv `
  --tolerances data\raw\tolerance_rules.json `
  --db outputs\valugrid.db `
  --out outputs\ValuGrid_Control_Report.xlsx `
  --actor demo-controller
```

The CLI prints a run ID. The run writes `outputs/valugrid.db`, the four-tab `outputs/ValuGrid_Control_Report.xlsx`, `outputs/latest_run_summary.json`, and `outputs/exceptions_feed.csv`. The database and exports are generated artifacts and are excluded by `.gitignore`.

### Step 3: Verify reconciliation

Replace `RUN_ID` with the ID printed by the run command. Reconciliation checks SQL desk-summary counts and financial totals, plus exception-feed counts and amounts, against JSON/CSV exports to cents.

```powershell
.\.venv\Scripts\python.exe -m valugrid verify-reconcile `
  --db outputs\valugrid.db `
  --run-id RUN_ID
```

### Step 4: Record sign-off and verify audit immutability

Sign-off changes the run status and appends the controller event in one SQLite transaction:

```powershell
.\.venv\Scripts\python.exe -m valugrid sign-off `
  --db outputs\valugrid.db `
  --run-id RUN_ID `
  --actor controller `
  --comment "Reviewed control pack"
```

An attempted audit update is rejected by the database trigger (the command is expected to exit with an `IntegrityError`):

```powershell
.\.venv\Scripts\python.exe -c "import sqlite3; c=sqlite3.connect('outputs/valugrid.db'); c.execute('UPDATE audit_log SET details=details WHERE run_id=(SELECT run_id FROM valuation_runs ORDER BY run_timestamp DESC LIMIT 1)')"
```

### Step 5: Use the Excel VBA workbench

Open the tracked macro-enabled workbook in desktop Excel and allow macros for this workbook:

```powershell
Start-Process .\ValuGrid_Control_Pack.xlsm
```

On `Control_Panel`, inspect `rngPositionsPath`, `rngQuotesPath`, `rngTolerancesPath`, `rngPythonExe`, `rngRunId`, and `rngRunStatus`. Run `RunValuGridPipeline` to invoke Python and refresh `Desk_Summary`/`Exceptions`; run `ExportExceptionPackPDF` to create `outputs/ValuGrid_SignOff_Pack.pdf`; run `SubmitControllerSignOff` to submit the comment, set `SIGNED OFF`, and protect the control sheets.

## Control Invariants & Verification

| ID | Invariant | Verification Layer |
|---|---|---|
| C1 | Identical position, quote, rule, run ID, and as-of inputs produce an identical valuation record. | Deterministic Hypothesis property: [tests/property/test_invariants.py](tests/property/test_invariants.py) |
| C2 | Reversing notional sign changes signed MtM/IPV P&L but leaves FVA unchanged. | Hypothesis properties: [tests/property/test_invariants.py](tests/property/test_invariants.py), [tests/property/test_valuations.py](tests/property/test_valuations.py) |
| C3 | A fresh zero-spread non-Level-3 position has zero total adjustment. | Hypothesis property: [tests/property/test_invariants.py](tests/property/test_invariants.py) |
| C4 | Desk price equal to independent mid produces zero IPV price and P&L differences. | Hypothesis property: [tests/property/test_invariants.py](tests/property/test_invariants.py) |
| C5 | Increasing ask-bid spread cannot decrease FVA. | Hypothesis property: [tests/property/test_invariants.py](tests/property/test_invariants.py) |
| C6 | RAG classification always returns GREEN, AMBER, or RED. | Hypothesis and threshold tests: [tests/property/test_invariants.py](tests/property/test_invariants.py), [tests/unit/test_valuations.py](tests/unit/test_valuations.py) |
| C7 | Stale PVA applies only beyond the age limit; Level 3 PVA applies only to Level 3 positions. | Unit/edge tests: [tests/unit/test_valuations.py](tests/unit/test_valuations.py), [tests/edge/test_adversarial.py](tests/edge/test_adversarial.py) |
| C8 | Audit rows cannot be updated or deleted. | SQLite trigger tests: [tests/unit/test_db.py](tests/unit/test_db.py) |
| C9 | Controller sign-off updates run status and appends the audit event transactionally. | CLI/database flow: [tests/unit/test_cli.py](tests/unit/test_cli.py) |
| C10 | SQL summary totals reconcile to Excel values to cents; SQL and exception exports reconcile to JSON/CSV. | Edge and CLI tests: [tests/edge/test_adversarial.py](tests/edge/test_adversarial.py), [tests/unit/test_cli.py](tests/unit/test_cli.py) |

Run the full verification set from the repository root:

```powershell
.\.venv\Scripts\pytest.exe
.\.venv\Scripts\ruff.exe check src tests
.\.venv\Scripts\mypy.exe src
.\.venv\Scripts\python.exe scripts\check_pins.py
```

## Design Trade-Offs & Scope Notes

- **Exact storage:** SQLite `REAL` is binary floating-point. Financial decimals are stored as `TEXT` and aggregated through registered Decimal functions to avoid lossy conversion; sorting numeric text lexically is not a numeric ordering operation.
- **Single valuation engine:** VBA coordinates inputs and presentation but does not reimplement formulas. Excel cells use Excel numeric representations and are for operational review; Python Decimal results remain authoritative.
- **Graceful batch mode:** A missing market quote produces a RED record so one feed gap does not abort a desk run; the programmatic `strict_mode=True` path fails fast with `MissingMarketDataError`. Its fallback uses FX `1` because the quote also contains the unavailable FX rate. This is a review placeholder, not a reliable USD conversion for non-USD positions.
- **Concurrency and integrations:** The repository uses SQLite transactions and foreign keys, but does not configure WAL mode or an additional multi-user writer lock. Live market-feed adapters, distributed job orchestration, and production credential management are out of scope.

## Ownership

Designed, built, and maintained by **Ashish**.
