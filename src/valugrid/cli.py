"""Command-line orchestration for ValuGrid control runs."""

from __future__ import annotations

import argparse
import csv
import getpass
import json
import sqlite3
import sys
import uuid
from collections.abc import Sequence
from datetime import UTC, date, datetime, time
from decimal import Decimal, localcontext
from pathlib import Path

from valugrid.db import (
	append_audit_log,
	init_db,
	insert_run,
	query_view,
	save_market_inputs,
	save_valuations,
	sign_off_run,
	update_run_status,
)
from valugrid.errors import ReconciliationError, ToleranceConfigError, ValuGridError
from valugrid.loader import load_positions_csv, load_quotes_csv, load_tolerances_json
from valugrid.models import (
	AssetClass,
	DeskPosition,
	FairValueLevel,
	MarketQuote,
	ToleranceRule,
	ValuationRecord,
)
from valugrid.reporting import export_control_pack_xlsx
from valugrid.valuations import compute_position_valuation

SUMMARY_DECIMAL_FIELDS = (
	"total_desk_mtm_usd",
	"total_independent_mtm_usd",
	"net_ipv_pnl_diff_usd",
	"total_bid_offer_fva_usd",
	"total_pva_usd",
	"total_valuation_adjustments_usd",
)
SUMMARY_COUNT_FIELDS = ("position_count", "green_count", "amber_count", "red_count")
EXCEPTION_DECIMAL_FIELDS = (
	"mtm_desk_usd",
	"mtm_ind_usd",
	"ipv_price_diff",
	"ipv_pnl_diff_usd",
	"ipv_diff_bps",
	"bid_offer_fva_usd",
	"stale_pva_usd",
	"model_pva_usd",
	"total_adjustment_usd",
)
CENT = Decimal("0.01")


def _build_parser() -> argparse.ArgumentParser:
	parser = argparse.ArgumentParser(prog="valugrid")
	commands = parser.add_subparsers(dest="command", required=True)

	run = commands.add_parser("run", help="ingest data and execute a control run")
	run.add_argument("--positions", required=True)
	run.add_argument("--quotes", required=True)
	run.add_argument("--tolerances", required=True)
	run.add_argument("--db", default="outputs/valugrid.db")
	run.add_argument("--out", default="outputs/ValuGrid_Control_Report.xlsx")
	run.add_argument("--actor", default=getpass.getuser())

	sign_off = commands.add_parser("sign-off", help="record controller sign-off")
	sign_off.add_argument("--db", default="outputs/valugrid.db")
	sign_off.add_argument("--run-id", required=True)
	sign_off.add_argument("--actor", required=True)
	sign_off.add_argument("--comment", required=True)

	verify = commands.add_parser("verify-reconcile", help="reconcile exported run totals")
	verify.add_argument("--db", default="outputs/valugrid.db")
	verify.add_argument("--run-id", required=True)
	return parser


def _latest_quotes(quotes: Sequence[MarketQuote], as_of: datetime) -> dict[str, MarketQuote]:
	latest: dict[str, MarketQuote] = {}
	for quote in quotes:
		if quote.quote_timestamp <= as_of:
			previous = latest.get(quote.instrument_id)
			if previous is None or quote.quote_timestamp > previous.quote_timestamp:
				latest[quote.instrument_id] = quote
	return latest


def _load_run_inputs(
	args: argparse.Namespace,
) -> tuple[list[DeskPosition], list[MarketQuote], list[ToleranceRule]]:
	positions = load_positions_csv(args.positions)
	quotes = load_quotes_csv(args.quotes)
	rules = load_tolerances_json(args.tolerances)
	return positions, quotes, rules


def _validate_run_inputs(
	positions: Sequence[DeskPosition], rules: Sequence[ToleranceRule]
) -> tuple[date, dict[tuple[AssetClass, FairValueLevel], ToleranceRule]]:
	if not positions:
		raise ToleranceConfigError("The positions file contains no positions")
	valuation_date = positions[0].valuation_date
	if any(position.valuation_date != valuation_date for position in positions):
		raise ToleranceConfigError("All positions in a run must share one valuation date")

	rules_by_key = {(rule.asset_class, rule.fair_value_level): rule for rule in rules}
	if len(rules_by_key) != len(rules):
		raise ToleranceConfigError("Duplicate asset-class and fair-value-level tolerance rules")
	missing_rules = {
		(position.asset_class, position.fair_value_level)
		for position in positions
		if (position.asset_class, position.fair_value_level) not in rules_by_key
	}
	if missing_rules:
		raise ToleranceConfigError(f"Missing tolerance rules for: {sorted(missing_rules)}")
	return valuation_date, rules_by_key


def _create_run_valuations(
	positions: Sequence[DeskPosition],
	quote_map: dict[str, MarketQuote],
	rules_by_key: dict[tuple[AssetClass, FairValueLevel], ToleranceRule],
	run_id: str,
	as_of: datetime,
) -> list[ValuationRecord]:
	return [
		compute_position_valuation(
			position,
			quote_map.get(position.instrument_id),
			rules_by_key[(position.asset_class, position.fair_value_level)],
			run_id,
			as_of,
		)
		for position in positions
	]


def _run_control(args: argparse.Namespace) -> str:
	positions, quotes, rules = _load_run_inputs(args)
	valuation_date, rules_by_key = _validate_run_inputs(positions, rules)
	as_of = datetime.combine(valuation_date, time.max, tzinfo=UTC)
	quote_map = _latest_quotes(quotes, as_of)
	run_id = uuid.uuid4().hex
	init_db(args.db)
	insert_run(args.db, run_id, valuation_date, args.actor)
	save_market_inputs(args.db, quotes, rules)
	valuations = _create_run_valuations(positions, quote_map, rules_by_key, run_id, as_of)
	save_valuations(args.db, valuations, positions)
	update_run_status(args.db, run_id, "COMPLETED")
	append_audit_log(
		args.db,
		run_id,
		args.actor,
		"RUN_COMPLETED",
		json.dumps({"position_count": len(positions)}),
	)
	export_control_pack_xlsx(args.db, run_id, args.out)
	return run_id


def _compare_to_cents(name: str, actual: Decimal, exported: Decimal) -> None:
	if actual.quantize(CENT) != exported.quantize(CENT):
		raise ReconciliationError(
			f"{name} does not reconcile: SQL={actual}, exported={exported}"
		)


def _verify_reconciliation(db_path: str, run_id: str) -> None:
	artifact_dir = Path(db_path).parent
	summary_path = artifact_dir / "latest_run_summary.json"
	exceptions_path = artifact_dir / "exceptions_feed.csv"
	try:
		summary_payload = json.loads(summary_path.read_text(encoding="utf-8"))
		with exceptions_path.open(encoding="utf-8", newline="") as source:
			feed_rows = list(csv.DictReader(source))
	except (OSError, json.JSONDecodeError, csv.Error) as exc:
		raise ReconciliationError(f"Unable to read exported run files: {exc}") from exc
	if summary_payload.get("run_id") != run_id:
		raise ReconciliationError("The exported summary belongs to a different run")

	summaries = query_view(db_path, "vw_desk_summary", run_id)
	exceptions = query_view(db_path, "vw_red_amber_exceptions", run_id)
	totals_data = summary_payload.get("totals")
	if not isinstance(totals_data, dict):
		raise ReconciliationError("Exported summary has no totals object")
	totals: dict[str, object] = totals_data
	with localcontext() as context:
		context.prec = 28
		for field in SUMMARY_COUNT_FIELDS:
			actual_count = sum(int(str(row[field])) for row in summaries)
			if actual_count != int(str(totals[field])):
				raise ReconciliationError(f"{field} does not match the exported summary")
		for field in SUMMARY_DECIMAL_FIELDS:
			actual = sum((Decimal(str(row[field])) for row in summaries), Decimal(0))
			exported = Decimal(str(totals[field]))
			_compare_to_cents(field, actual, exported)
		if len(feed_rows) != len(exceptions) or summary_payload.get("exception_count") != len(
			exceptions
		):
			raise ReconciliationError("Exception CSV row count does not match the SQL view")
		for field in EXCEPTION_DECIMAL_FIELDS:
			actual = sum((Decimal(str(row[field])) for row in exceptions), Decimal(0))
			exported = sum((Decimal(row[field]) for row in feed_rows), Decimal(0))
			_compare_to_cents(field, actual, exported)


def main(argv: Sequence[str] | None = None) -> int:
	"""Run the selected CLI command and return its process exit code."""
	args = _build_parser().parse_args(argv)
	try:
		if args.command == "run":
			run_id = _run_control(args)
			print(f"Run {run_id} completed.")
		elif args.command == "sign-off":
			sign_off_run(args.db, args.run_id, args.actor, args.comment)
			print(f"Run {args.run_id} signed off.")
		else:
			_verify_reconciliation(args.db, args.run_id)
			print(f"Run {args.run_id} reconciles to exported totals.")
		return 0
	except (ValuGridError, OSError, sqlite3.Error, ValueError, TypeError, KeyError) as exc:
		print(f"ValuGrid error: {exc}", file=sys.stderr)
		return 2