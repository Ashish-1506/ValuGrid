"""Export valuation runs as a styled workbook and lightweight sidecars."""

from __future__ import annotations

import csv
import json
import sqlite3
from collections.abc import Sequence
from decimal import Decimal, localcontext
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from valugrid.db import query_view

SUMMARY_COLUMNS = (
	"run_id",
	"desk_name",
	"position_count",
	"total_desk_mtm_usd",
	"total_independent_mtm_usd",
	"net_ipv_pnl_diff_usd",
	"total_bid_offer_fva_usd",
	"total_pva_usd",
	"total_valuation_adjustments_usd",
	"green_count",
	"amber_count",
	"red_count",
)
EXCEPTION_COLUMNS = (
	"run_id",
	"position_id",
	"book_id",
	"desk_name",
	"asset_class",
	"fair_value_level",
	"instrument_id",
	"mtm_desk_usd",
	"mtm_ind_usd",
	"ipv_price_diff",
	"ipv_pnl_diff_usd",
	"ipv_diff_bps",
	"bid_offer_fva_usd",
	"stale_pva_usd",
	"model_pva_usd",
	"total_adjustment_usd",
	"rag_status",
	"exception_reason",
)
VALUATION_COLUMNS = (
	"run_id",
	"position_id",
	"desk_name",
	"book_id",
	"asset_class",
	"fair_value_level",
	"instrument_id",
	"currency",
	"notional",
	"desk_price",
	"valuation_date",
	"mtm_desk_usd",
	"mtm_ind_usd",
	"ipv_price_diff",
	"ipv_pnl_diff_usd",
	"ipv_diff_bps",
	"bid_offer_fva_usd",
	"stale_pva_usd",
	"model_pva_usd",
	"total_adjustment_usd",
	"rag_status",
	"exception_reason",
)
AUDIT_COLUMNS = ("log_id", "run_id", "event_timestamp", "actor", "action", "details")
TOTAL_COLUMNS = (
	"position_count",
	"total_desk_mtm_usd",
	"total_independent_mtm_usd",
	"net_ipv_pnl_diff_usd",
	"total_bid_offer_fva_usd",
	"total_pva_usd",
	"total_valuation_adjustments_usd",
	"green_count",
	"amber_count",
	"red_count",
)
DECIMAL_COLUMNS = frozenset(
	{
		"notional",
		"desk_price",
		"mtm_desk_usd",
		"mtm_ind_usd",
		"ipv_price_diff",
		"ipv_pnl_diff_usd",
		"ipv_diff_bps",
		"bid_offer_fva_usd",
		"stale_pva_usd",
		"model_pva_usd",
		"total_adjustment_usd",
	}
)
RAG_FILLS = {
	"RED": "FEE2E2",
	"AMBER": "FEF3C7",
	"GREEN": "DCFCE7",
}


def _read_rows(db_path: str | Path, sql: str, run_id: str) -> list[dict[str, Any]]:
	with sqlite3.connect(str(db_path)) as connection:
		connection.row_factory = sqlite3.Row
		return [dict(row) for row in connection.execute(sql, (run_id,)).fetchall()]


def _valuation_rows(db_path: str | Path, run_id: str) -> list[dict[str, Any]]:
	sql = """SELECT vr.run_id, vr.position_id, dp.desk_name, dp.book_id,
		dp.asset_class, dp.fair_value_level, dp.instrument_id, dp.currency,
		dp.notional, dp.desk_price, dp.valuation_date, vr.mtm_desk_usd,
		vr.mtm_ind_usd, vr.ipv_price_diff, vr.ipv_pnl_diff_usd,
		vr.ipv_diff_bps, vr.bid_offer_fva_usd, vr.stale_pva_usd,
		vr.model_pva_usd, vr.total_adjustment_usd, vr.rag_status,
		vr.exception_reason
		FROM valuation_results AS vr JOIN desk_positions AS dp
		ON dp.run_id = vr.run_id AND dp.position_id = vr.position_id
		WHERE vr.run_id = ? ORDER BY dp.desk_name, vr.position_id"""
	rows = _read_rows(db_path, sql, run_id)
	for row in rows:
		for column in DECIMAL_COLUMNS:
			if row.get(column) is not None:
				row[column] = Decimal(str(row[column]))
	return rows


def _audit_rows(db_path: str | Path, run_id: str) -> list[dict[str, Any]]:
	return _read_rows(
		db_path,
		"SELECT log_id, run_id, event_timestamp, actor, action, details "
		"FROM audit_log WHERE run_id = ? ORDER BY log_id",
		run_id,
	)


def _run_totals(summaries: list[dict[str, Any]]) -> dict[str, int | Decimal]:
	totals: dict[str, int | Decimal] = {}
	with localcontext() as context:
		context.prec = 28
		for column in TOTAL_COLUMNS:
			if column.endswith("_count") or column == "position_count":
				totals[column] = sum(int(row[column]) for row in summaries)
			else:
				totals[column] = sum(
					(Decimal(str(row[column])) for row in summaries), Decimal(0)
				)
	return totals


def _write_sheet(
	workbook: Workbook,
	name: str,
	columns: Sequence[str],
	records: Sequence[dict[str, Any]],
) -> None:
	worksheet = workbook.create_sheet(name)
	worksheet.append(list(columns))
	for record in records:
		worksheet.append([record.get(column) for column in columns])
	worksheet.freeze_panes = "A2"
	worksheet.auto_filter.ref = worksheet.dimensions
	worksheet.sheet_view.showGridLines = False
	for cell in worksheet[1]:
		cell.fill = PatternFill("solid", fgColor="1F2937")
		cell.font = Font(color="FFFFFF", bold=True)
		cell.alignment = Alignment(vertical="center")
	for column_index, column in enumerate(columns, start=1):
		for row_index in range(2, worksheet.max_row + 1):
			cell = worksheet.cell(row=row_index, column=column_index)
			if column.endswith("_usd"):
				cell.number_format = "$#,##0.00"
			elif column.endswith("_bps"):
				cell.number_format = "0.00"
			if column == "rag_status" and cell.value in RAG_FILLS:
				cell.fill = PatternFill("solid", fgColor=RAG_FILLS[str(cell.value)])
				cell.font = Font(bold=True)
	for column_index, _column in enumerate(columns, start=1):
		values = [
			str(worksheet.cell(row, column_index).value or "")
			for row in range(1, worksheet.max_row + 1)
		]
		column_letter = worksheet.cell(row=1, column=column_index).column_letter
		worksheet.column_dimensions[column_letter].width = min(
			max(max(map(len, values), default=0) + 2, 12), 36
		)


def _write_sidecars(
	artifact_dir: Path,
	run_id: str,
	summaries: list[dict[str, Any]],
	totals: dict[str, int | Decimal],
	exceptions: list[dict[str, Any]],
) -> None:
	artifact_dir.mkdir(parents=True, exist_ok=True)
	summary_path = artifact_dir / "latest_run_summary.json"
	with summary_path.open("w", encoding="utf-8") as output:
		json.dump(
			{
				"run_id": run_id,
				"desk_summaries": summaries,
				"totals": totals,
				"exception_count": len(exceptions),
			},
			output,
			indent=2,
			default=str,
		)
		output.write("\n")
	with (artifact_dir / "exceptions_feed.csv").open(
		"w", encoding="utf-8", newline=""
	) as output:
		writer = csv.DictWriter(output, fieldnames=EXCEPTION_COLUMNS)
		writer.writeheader()
		writer.writerows(exceptions)


def export_control_pack_xlsx(
	db_path: str | Path, run_id: str, output_xlsx_path: str | Path
) -> None:
	"""Write run summaries, IPV exceptions, valuations, and audit history."""
	summaries = query_view(db_path, "vw_desk_summary", run_id)
	exceptions = query_view(db_path, "vw_red_amber_exceptions", run_id)
	valuations = _valuation_rows(db_path, run_id)
	audit = _audit_rows(db_path, run_id)
	totals = _run_totals(summaries)

	workbook = Workbook()
	workbook.remove(workbook.worksheets[0])
	_write_sheet(workbook, "Executive_Summary", SUMMARY_COLUMNS, summaries)
	_write_sheet(workbook, "IPV_Exceptions", EXCEPTION_COLUMNS, exceptions)
	_write_sheet(workbook, "Full_Valuation_Book", VALUATION_COLUMNS, valuations)
	_write_sheet(workbook, "Audit_Trail", AUDIT_COLUMNS, audit)
	output_path = Path(output_xlsx_path)
	output_path.parent.mkdir(parents=True, exist_ok=True)
	workbook.save(output_path)
	_write_sidecars(Path(db_path).parent, run_id, summaries, totals, exceptions)