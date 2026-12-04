# ValuGrid Project Instructions

## Project Identity

ValuGrid is a standalone financial engineering project: an autonomous product control and valuation engine for multi-asset trading desks covering Rates, FX, Credit, and Equities. It independently verifies daily internal desk marks against external market consensus before financial reporting. Keep the project brand-neutral: never reference a specific bank or employer in code, comments, or sample data.

## Architecture and Workflow

Implement the system as four stages:

1. **Ingestion and validation:** Load Front Office desk positions from CSV, independent market Bid/Mid/Ask quotes from CSV, and asset-class tolerance thresholds from JSON. Validate them as strict, immutable Pydantic v2 models and persist normalized records in SQLite3 (`valugrid.db`).
2. **Exact valuation and reserve engine:** Compute Desk MtM, Independent MtM, IPV variance in basis points and USD, Bid-Offer Fair Value Adjustments (FVA), Stale-Quote Prudent Value Adjustments (PVA), and Level-3 Model Limitation PVA.
3. **Control classification and SQL views:** Classify every position as GREEN, AMBER, or RED; expose aggregated desk summaries through SQL views; and record each run and sign-off in an append-only `audit_log` table protected by SQLite `BEFORE UPDATE` and `BEFORE DELETE` triggers.
4. **Excel VBA control workbench:** Provide modular `.bas` scripts for import into a macro-enabled `ValuGrid_Control_Pack.xlsm` workbook. Controllers should be able to run the Python/SQL pipeline, highlight RAG breaches, export a PDF control pack, and record digital sign-offs.

## Code and Domain Rules

- Python package: `valugrid`, located under `src/valugrid/`.
- Use `decimal.Decimal` within a local decimal context with precision 28 for all monetary amounts, prices, spreads, FVA, PVA, and IPV calculations. Never use `float` for financial mathematics.
- Use frozen Pydantic v2 models for immutable validated data and pure functions for calculations and transformations where practical.
- Invalid inputs must raise a specific subclass of `ValuGridError`, defined in `src/valugrid/errors.py`. Never return NaN or silently swallow exceptions.
- Keep modules under 250 lines and functions under 40 lines.
- Add pytest unit tests and Hypothesis property tests alongside every module. Derive expected test values from closed-form formulas; do not invent expected numbers.

## Scope Discipline

Do not introduce implementation code until the user asks to begin implementation. Preserve the architecture and financial-control intent above when making future changes.