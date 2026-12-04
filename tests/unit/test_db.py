"""Tests for SQLite persistence and audit immutability invariants."""

import sqlite3
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest

from valugrid.db import (
    append_audit_log,
    init_db,
    insert_run,
    query_view,
    save_valuations,
)
from valugrid.errors import InputValidationError
from valugrid.models import (
    AssetClass,
    DeskPosition,
    FairValueLevel,
    RAGStatus,
    ValuationRecord,
)


def make_position() -> DeskPosition:
    return DeskPosition(
        position_id="POS-1",
        book_id="BOOK-1",
        desk_name="Macro Rates",
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=FairValueLevel.LEVEL_2,
        instrument_id="INS-1",
        currency="USD",
        notional=Decimal("1000000"),
        desk_price=Decimal("99.125"),
        valuation_date=date(2026, 12, 3),
    )


def make_valuation() -> ValuationRecord:
    return ValuationRecord(
        run_id="RUN-1",
        position_id="POS-1",
        mtm_desk_usd=Decimal("123456789012345.123456789"),
        mtm_ind_usd=Decimal("123456789012344.123456789"),
        ipv_price_diff=Decimal("1"),
        ipv_pnl_diff_usd=Decimal("1"),
        ipv_diff_bps=Decimal("0.0001"),
        bid_offer_fva_usd=Decimal("0.01"),
        stale_pva_usd=Decimal("0.02"),
        model_pva_usd=Decimal("0.03"),
        total_adjustment_usd=Decimal("0.06"),
        rag_status=RAGStatus.GREEN,
    )


def setup_database(db_path: Path) -> None:
    init_db(db_path)
    insert_run(db_path, "RUN-1", date(2026, 12, 3), "unit-test")


def test_database_enforces_foreign_keys(tmp_path: Path) -> None:
    db_path = tmp_path / "valugrid.db"
    init_db(db_path)
    with sqlite3.connect(db_path) as connection:
        connection.execute("PRAGMA foreign_keys = ON")
        with pytest.raises(sqlite3.IntegrityError):
            connection.execute(
                """INSERT INTO audit_log
                   (run_id, event_timestamp, actor, action, details)
                   VALUES ('MISSING', '2026-12-03T20:00:00+00:00', 'tester', 'RUN', '{}')"""
            )


@pytest.mark.parametrize(
    "statement",
    ["UPDATE audit_log SET action = 'CHANGED'", "DELETE FROM audit_log"],
)
def test_audit_log_rejects_update_and_delete(tmp_path: Path, statement: str) -> None:
    db_path = tmp_path / "valugrid.db"
    setup_database(db_path)
    append_audit_log(db_path, "RUN-1", "tester", "RUN", "{}")
    with sqlite3.connect(db_path) as connection:
        with pytest.raises(sqlite3.IntegrityError, match="Audit log is immutable"):
            connection.execute(statement)


def test_saving_valuations_preserves_exact_decimal_views(tmp_path: Path) -> None:
    db_path = tmp_path / "valugrid.db"
    setup_database(db_path)
    save_valuations(db_path, [make_valuation()], [make_position()])

    summary = query_view(db_path, "vw_desk_summary", "RUN-1")

    assert len(summary) == 1
    assert summary[0]["total_desk_mtm_usd"] == Decimal("123456789012345.123456789")
    assert summary[0]["total_pva_usd"] == Decimal("0.05")


def test_invalid_view_name_is_rejected(tmp_path: Path) -> None:
    db_path = tmp_path / "valugrid.db"
    init_db(db_path)
    with pytest.raises(InputValidationError, match="Unsupported ValuGrid view"):
        query_view(db_path, "audit_log", "RUN-1")