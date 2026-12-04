"""SQLite persistence helpers with exact Decimal storage and retrieval."""

from __future__ import annotations

import sqlite3
from collections.abc import Iterator, Sequence
from contextlib import contextmanager
from datetime import UTC, date, datetime
from decimal import Decimal, localcontext
from pathlib import Path
from typing import Any

from valugrid.db_inputs import save_market_inputs as _save_market_inputs
from valugrid.errors import DatabaseIntegrityError, InputValidationError
from valugrid.models import DeskPosition, MarketQuote, ToleranceRule, ValuationRecord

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
		"total_desk_mtm_usd",
		"total_independent_mtm_usd",
		"net_ipv_pnl_diff_usd",
		"total_bid_offer_fva_usd",
		"total_pva_usd",
		"total_valuation_adjustments_usd",
	}
)
VIEW_NAMES = frozenset({"vw_desk_summary", "vw_red_amber_exceptions"})


class _DecimalSum:
	"""SQLite aggregate that sums TEXT values using Decimal arithmetic."""

	def __init__(self) -> None:
		self.total = Decimal(0)

	def step(self, value: Any, /) -> None:
		if value is not None:
			with localcontext() as context:
				context.prec = 28
				self.total += Decimal(str(value))

	def finalize(self) -> Any:
		return str(self.total)


@contextmanager
def _connection(db_path: str | Path) -> Iterator[sqlite3.Connection]:
	connection = sqlite3.connect(str(db_path))
	connection.row_factory = sqlite3.Row
	connection.execute("PRAGMA foreign_keys = ON")
	connection.create_aggregate("decimal_sum", 1, _DecimalSum)
	connection.create_function("decimal_add", 2, _decimal_add, deterministic=True)
	try:
		yield connection
		connection.commit()
	except sqlite3.IntegrityError as exc:
		connection.rollback()
		raise DatabaseIntegrityError(str(exc)) from exc
	except Exception:
		connection.rollback()
		raise
	finally:
		connection.close()


def init_db(db_path: str | Path) -> None:
	"""Create the database tables, audit triggers, and summary views."""
	path = Path(db_path)
	path.parent.mkdir(parents=True, exist_ok=True)
	sql_dir = Path(__file__).resolve().parents[2] / "sql"
	with _connection(path) as connection:
		connection.executescript((sql_dir / "schema.sql").read_text(encoding="utf-8"))
		connection.executescript((sql_dir / "views.sql").read_text(encoding="utf-8"))


def _isoformat(value: date | datetime | str) -> str:
	return value if isinstance(value, str) else value.isoformat()


def _decimal_add(first: object, second: object) -> str:
	with localcontext() as context:
		context.prec = 28
		return str(Decimal(str(first)) + Decimal(str(second)))


def insert_run(
	db_path: str | Path,
	run_id: str,
	valuation_date: date | str,
	triggered_by: str,
	status: str = "RUNNING",
	run_timestamp: datetime | str | None = None,
) -> None:
	"""Insert a valuation run, using the current UTC time when not supplied."""
	timestamp = run_timestamp or datetime.now(UTC)
	with _connection(db_path) as connection:
		connection.execute(
			"INSERT INTO valuation_runs "
			"(run_id, run_timestamp, valuation_date, triggered_by, status) "
			"VALUES (?, ?, ?, ?, ?)",
			(run_id, _isoformat(timestamp), _isoformat(valuation_date), triggered_by, status),
		)


def _position_parameters(run_id: str, position: DeskPosition) -> tuple[object, ...]:
	return (
		run_id,
		position.position_id,
		position.book_id,
		position.desk_name,
		position.asset_class.value,
		position.fair_value_level.value,
		position.instrument_id,
		position.currency,
		str(position.notional),
		str(position.desk_price),
		position.valuation_date.isoformat(),
	)


def _valuation_parameters(record: ValuationRecord) -> tuple[object, ...]:
	return (
		record.run_id,
		record.position_id,
		str(record.mtm_desk_usd),
		str(record.mtm_ind_usd),
		str(record.ipv_price_diff),
		str(record.ipv_pnl_diff_usd),
		str(record.ipv_diff_bps),
		str(record.bid_offer_fva_usd),
		str(record.stale_pva_usd),
		str(record.model_pva_usd),
		str(record.total_adjustment_usd),
		record.rag_status.value,
		record.exception_reason,
	)


def save_valuations(
	db_path: str | Path,
	valuations: Sequence[ValuationRecord],
	positions: Sequence[DeskPosition] = (),
) -> None:
	"""Persist positions for each run and their valuation results."""
	position_sql = """INSERT INTO desk_positions VALUES
		(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"""
	result_sql = """INSERT INTO valuation_results VALUES
		(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"""
	run_ids = {record.run_id for record in valuations}
	with _connection(db_path) as connection:
		for run_id in run_ids:
			connection.executemany(
				position_sql, (_position_parameters(run_id, position) for position in positions)
			)
		connection.executemany(result_sql, (_valuation_parameters(record) for record in valuations))


def save_market_inputs(
	db_path: str | Path,
	quotes: Sequence[MarketQuote],
	rules: Sequence[ToleranceRule],
) -> None:
	"""Persist independent quotes and tolerance rules with exact Decimal text."""
	with _connection(db_path) as connection:
		_save_market_inputs(connection, quotes, rules)


def update_run_status(db_path: str | Path, run_id: str, status: str) -> None:
	"""Update a run status, rejecting unknown run identifiers."""
	with _connection(db_path) as connection:
		cursor = connection.execute(
			"UPDATE valuation_runs SET status = ? WHERE run_id = ?", (status, run_id)
		)
		if cursor.rowcount != 1:
			raise DatabaseIntegrityError(f"Unknown valuation run: {run_id}")


def sign_off_run(db_path: str | Path, run_id: str, actor: str, comment: str) -> None:
	"""Atomically mark a run signed off and append its immutable audit event."""
	with _connection(db_path) as connection:
		cursor = connection.execute(
			"UPDATE valuation_runs SET status = 'SIGNED_OFF' WHERE run_id = ?", (run_id,)
		)
		if cursor.rowcount != 1:
			raise DatabaseIntegrityError(f"Unknown valuation run: {run_id}")
		connection.execute(
			"INSERT INTO audit_log "
			"(run_id, event_timestamp, actor, action, details) "
			"VALUES (?, ?, ?, 'SIGN_OFF', ?)",
			(run_id, datetime.now(UTC).isoformat(), actor, comment),
		)


def append_audit_log(
	db_path: str | Path,
	run_id: str,
	actor: str,
	action: str,
	details: str,
	event_timestamp: datetime | str | None = None,
) -> None:
	"""Append one audit event; existing audit records cannot be changed."""
	timestamp = event_timestamp or datetime.now(UTC)
	with _connection(db_path) as connection:
		connection.execute(
			"INSERT INTO audit_log "
			"(run_id, event_timestamp, actor, action, details) "
			"VALUES (?, ?, ?, ?, ?)",
			(run_id, _isoformat(timestamp), actor, action, details),
		)


def query_view(db_path: str | Path, view_name: str, run_id: str) -> list[dict[str, object]]:
	"""Return view rows for one run, parsing every stored Decimal column."""
	if view_name not in VIEW_NAMES:
		raise InputValidationError(f"Unsupported ValuGrid view: {view_name}")
	with _connection(db_path) as connection:
		rows = connection.execute(
			f"SELECT * FROM {view_name} WHERE run_id = ?", (run_id,)
		).fetchall()
	results = []
	for row in rows:
		results.append(
			{
				key: Decimal(str(value)) if key in DECIMAL_COLUMNS and value is not None else value
				for key, value in dict(row).items()
			}
		)
	return results