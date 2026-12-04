# ValuGrid: Autonomous Product Control & Valuation Engine

ValuGrid independently verifies trading-desk marks against external market consensus before financial reporting. It calculates Independent Price Verification (IPV), Bid-Offer Fair Value Adjustments (FVA), stale-quote and Level 3 Prudent Value Adjustments (PVA), classifies control exceptions, and preserves run/sign-off evidence in SQLite. An Excel VBA workbench orchestrates control runs, exception review, PDF exports, and controller sign-off.

## Architecture

```text
Desk positions CSV   Market quotes CSV   Tolerance rules JSON
					\                |                    /
					 +---------------+-------------------+
													 |
													 v
								Loader + Pydantic v2 models
													 |
													 v
						 Python Decimal valuation engine
						 IPV | FVA | stale PVA | Level 3 PVA
													 |
													 v
								SQLite normalized control store
						 runs | positions | quotes | rules | results
						 audit_log + immutable triggers + SQL views
													 |
								+----------+-----------+
								|                      |
								v                      v
		 openpyxl control workbook    JSON / CSV sidecars
		 summary / exceptions /       summary / exception feed
		 valuation book / audit                |
								|                          |
								+------------+-------------+
														 v
								 Excel VBA control workbench
					 run pipeline | review RAG | PDF | sign-off
```

## Technology Stack

- Python 3.12, `src/` package layout, Pydantic v2 frozen models
- `Decimal` calculations in a local context at precision 28
- SQLite3 normalized storage, foreign keys, append-only audit triggers, and SQL views
- `openpyxl` Excel reporting; modular VBA `.bas` controller, database bridge, and sign-off modules
- pytest and Hypothesis tests; Ruff linting; strict mypy type checking

## Quickstart

Run these commands from the repository root in PowerShell. Install the pinned development dependencies and the package in editable mode:

```powershell
uv venv --python 3.12 .venv
uv pip install --python .venv\Scripts\python.exe -r requirements-dev.txt -e .
```

Generate the deterministic synthetic desk positions, quotes, and tolerance rules (seed `42` by default):

```powershell
.\.venv\Scripts\python.exe scripts\generate_sample_data.py
```

The sample set contains 120 positions across four desks, six intentional IPV breaches, four stale quotes, two missing quotes, and Level 3 positions.

Run the end-to-end control pipeline and export the Excel report plus JSON/CSV sidecars:

```powershell
.\.venv\Scripts\python.exe -m valugrid run `
	--positions data\raw\desk_positions.csv `
	--quotes data\raw\market_quotes.csv `
	--tolerances data\raw\tolerance_rules.json `
	--db outputs\valugrid.db `
	--out outputs\ValuGrid_Control_Report.xlsx `
	--actor demo-controller
```

The command prints the generated run ID. Use it to reconcile exported totals or record sign-off:

```powershell
.\.venv\Scripts\python.exe -m valugrid verify-reconcile --db outputs\valugrid.db --run-id RUN_ID
.\.venv\Scripts\python.exe -m valugrid sign-off --db outputs\valugrid.db --run-id RUN_ID --actor controller --comment "Reviewed control pack"
```

The macro-enabled workbook is not included in this repository. After creating `ValuGrid_Control_Pack.xlsm` with the expected worksheets and named ranges, import the modules under `vba/` and open it with:

```powershell
Start-Process .\ValuGrid_Control_Pack.xlsm
```

Run all unit, property, edge, and CLI tests with:

```powershell
.\.venv\Scripts\pytest.exe
```

## Control Invariants

- **C1 Determinism:** Identical positions, quotes, rules, run ID, and as-of time produce the same valuation record.
- **C2 Sign symmetry:** Reversing notional sign changes signed MtM/IPV P&L, but not Bid-Offer FVA.
- **C3 Zero-spread collapse:** A fresh, zero-spread quote with a non-Level 3 position produces no valuation adjustment.
- **C4 IPV zero-break identity:** When desk price equals independent mid, IPV price and P&L differences are zero.
- **C5 FVA monotonicity:** Increasing the bid-offer spread cannot decrease FVA.
- **C6 RAG exhaustiveness:** Every classified position is GREEN, AMBER, or RED.
- **C7 Reserve gating:** Stale PVA applies only beyond the configured quote-age limit; Level 3 model PVA applies only to Level 3 positions. Both are nonnegative.
- **C8 Audit immutability:** SQLite `BEFORE UPDATE` and `BEFORE DELETE` triggers abort modifications to `audit_log`.
- **C9 Atomic sign-off:** Updating a run to `SIGNED_OFF` and appending its sign-off audit event occur in one transaction.
- **C10 Reconciliation:** SQL summary and exception-view totals match exported JSON/CSV values to cents; an edge test also reconciles SQL totals to Excel workbook values.

## SQLite Audit Schema

`valuation_runs` stores the run ID, timestamp, valuation date, actor, and status. `desk_positions` stores run-scoped position snapshots; `market_quotes` and `tolerance_rules` store normalized independent inputs. `valuation_results` references both the run and its position snapshot. Decimal-valued fields are stored as exact text, avoiding SQLite floating-point conversion for financial values.

`audit_log` records `log_id`, `run_id`, event timestamp, actor, action, and details. Its run foreign key prevents orphan events. Triggers `trg_audit_no_update` and `trg_audit_no_delete` enforce append-only history. The `vw_desk_summary` view aggregates desk-level MtM, IPV, reserves, and RAG counts; `vw_red_amber_exceptions` exposes prioritized exception rows.