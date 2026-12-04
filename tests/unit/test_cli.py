"""End-to-end tests for the ValuGrid command-line workflow."""

import json
import sqlite3
from pathlib import Path

from openpyxl import load_workbook

from valugrid.cli import main


def _run_pipeline(raw_data: Path, db_path: Path, workbook_path: Path) -> tuple[str, str]:
    assert main(
        [
            "run",
            "--positions",
            str(raw_data / "desk_positions.csv"),
            "--quotes",
            str(raw_data / "market_quotes.csv"),
            "--tolerances",
            str(raw_data / "tolerance_rules.json"),
            "--db",
            str(db_path),
            "--out",
            str(workbook_path),
            "--actor",
            "cli-test",
        ]
    ) == 0

    with sqlite3.connect(db_path) as connection:
        run_id, status = connection.execute(
            "SELECT run_id, status FROM valuation_runs"
        ).fetchone()
    return str(run_id), str(status)


def _assert_exported_sidecars(tmp_path: Path, run_id: str) -> None:
    assert (tmp_path / "latest_run_summary.json").exists()
    assert (tmp_path / "exceptions_feed.csv").exists()
    summary = json.loads((tmp_path / "latest_run_summary.json").read_text(encoding="utf-8"))
    assert summary["run_id"] == run_id
    assert summary["totals"]["position_count"] == 120


def _assert_workbook_report(workbook_path: Path) -> None:
    assert workbook_path.exists()
    workbook = load_workbook(workbook_path)
    assert workbook.sheetnames == [
        "Executive_Summary",
        "IPV_Exceptions",
        "Full_Valuation_Book",
        "Audit_Trail",
    ]
    summary_sheet = workbook["Executive_Summary"]
    assert summary_sheet["A1"].font.bold
    assert summary_sheet["A1"].fill.fgColor.rgb.endswith("1F2937")
    valuation_sheet = workbook["Full_Valuation_Book"]
    valuation_headers = [cell.value for cell in valuation_sheet[1]]
    assert valuation_sheet.cell(2, valuation_headers.index("mtm_desk_usd") + 1).number_format == (
        "$#,##0.00"
    )
    assert valuation_sheet.cell(2, valuation_headers.index("ipv_diff_bps") + 1).number_format == (
        "0.00"
    )
    rag_column = valuation_headers.index("rag_status") + 1
    rag_fills = {
        valuation_sheet.cell(row, rag_column).value: valuation_sheet.cell(
            row, rag_column
        ).fill.fgColor.rgb
        for row in range(2, valuation_sheet.max_row + 1)
    }
    assert rag_fills["RED"].endswith("FEE2E2")
    assert rag_fills["AMBER"].endswith("FEF3C7")
    assert rag_fills["GREEN"].endswith("DCFCE7")
    workbook.close()


def _assert_sign_off(db_path: Path, run_id: str) -> None:
    with sqlite3.connect(db_path) as connection:
        final_status = connection.execute(
            "SELECT status FROM valuation_runs WHERE run_id = ?", (run_id,)
        ).fetchone()[0]
        sign_off = connection.execute(
            "SELECT actor, action, details FROM audit_log "
            "WHERE run_id = ? AND action = 'SIGN_OFF'",
            (run_id,),
        ).fetchone()
    assert final_status == "SIGNED_OFF"
    assert sign_off == ("controller", "SIGN_OFF", "Reviewed control pack")


def test_cli_run_reconcile_and_sign_off(tmp_path: Path) -> None:
    raw_data = Path(__file__).resolve().parents[2] / "data" / "raw"
    db_path = tmp_path / "valugrid.db"
    workbook_path = tmp_path / "control_report.xlsx"
    run_id, status = _run_pipeline(raw_data, db_path, workbook_path)
    assert status == "COMPLETED"
    _assert_exported_sidecars(tmp_path, run_id)
    _assert_workbook_report(workbook_path)
    assert main(["verify-reconcile", "--db", str(db_path), "--run-id", run_id]) == 0
    assert main(
        [
            "sign-off",
            "--db",
            str(db_path),
            "--run-id",
            run_id,
            "--actor",
            "controller",
            "--comment",
            "Reviewed control pack",
        ]
    ) == 0
    _assert_sign_off(db_path, run_id)


def test_cli_returns_two_on_validation_error(tmp_path: Path) -> None:
    result = main(
        [
            "run",
            "--positions",
            str(tmp_path / "missing_positions.csv"),
            "--quotes",
            str(tmp_path / "missing_quotes.csv"),
            "--tolerances",
            str(tmp_path / "missing_tolerances.json"),
            "--db",
            str(tmp_path / "valugrid.db"),
            "--out",
            str(tmp_path / "report.xlsx"),
        ]
    )

    assert result == 2