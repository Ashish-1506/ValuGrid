"""Adversarial and boundary tests for valuation controls and exported reports."""

from datetime import UTC, datetime, timedelta
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from valugrid.db import init_db, insert_run, query_view, save_valuations
from valugrid.errors import InputValidationError, MissingMarketDataError
from valugrid.models import (
    AssetClass,
    DeskPosition,
    FairValueLevel,
    MarketQuote,
    RAGStatus,
    ToleranceRule,
)
from valugrid.reporting import export_control_pack_xlsx
from valugrid.valuations import compute_position_valuation

AS_OF = datetime(2026, 12, 3, 20, tzinfo=UTC)


def make_position(
    notional: Decimal = Decimal("1000"),
    level: FairValueLevel = FairValueLevel.LEVEL_2,
) -> DeskPosition:
    return DeskPosition(
        position_id="EDGE-POSITION",
        book_id="EDGE-BOOK",
        desk_name="Rates Control",
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=level,
        instrument_id="EDGE-INSTRUMENT",
        currency="USD",
        notional=notional,
        desk_price=Decimal("101"),
        valuation_date=AS_OF.date(),
    )


def make_quote(timestamp: datetime = AS_OF - timedelta(hours=1)) -> MarketQuote:
    return MarketQuote(
        instrument_id="EDGE-INSTRUMENT",
        quote_timestamp=timestamp,
        bid_price=Decimal("99"),
        mid_price=Decimal("100"),
        ask_price=Decimal("101"),
        fx_rate_to_usd=Decimal("1.25"),
        source="Adversarial Composite",
    )


def make_rule(level: FairValueLevel = FairValueLevel.LEVEL_2) -> ToleranceRule:
    return ToleranceRule(
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=level,
        green_bps=Decimal("5"),
        amber_bps=Decimal("20"),
        max_quote_age_hours=24,
        stale_penalty_bps=Decimal("25"),
        level3_model_bps=Decimal("20"),
    )


def test_negative_notional_is_valid_short_position() -> None:
    short = make_position(Decimal("-1000"))
    record = compute_position_valuation(short, make_quote(), make_rule(), "EDGE-RUN", AS_OF)

    assert record.mtm_desk_usd == Decimal("-126250")
    assert record.mtm_ind_usd == Decimal("-125000")
    assert record.ipv_pnl_diff_usd == Decimal("-1250")
    assert record.bid_offer_fva_usd == Decimal("1250")


def test_zero_notional_raises_input_validation_error() -> None:
    with pytest.raises(InputValidationError, match="notional must not be zero"):
        make_position(Decimal(0))


def test_bid_above_ask_raises_input_validation_error() -> None:
    with pytest.raises(InputValidationError, match="bid_price <= mid_price <= ask_price"):
        MarketQuote(
            instrument_id="EDGE-INSTRUMENT",
            quote_timestamp=AS_OF,
            bid_price=Decimal("102"),
            mid_price=Decimal("100"),
            ask_price=Decimal("99"),
            fx_rate_to_usd=Decimal("1"),
            source="Invalid Composite",
        )


def test_missing_quote_strict_and_batch_modes() -> None:
    with pytest.raises(MissingMarketDataError):
        compute_position_valuation(make_position(), None, make_rule(), "EDGE-RUN", AS_OF, True)

    record = compute_position_valuation(make_position(), None, make_rule(), "EDGE-RUN", AS_OF)

    assert record.rag_status is RAGStatus.RED
    assert record.exception_reason == "MISSING_MARKET_QUOTE"
    assert record.total_adjustment_usd >= abs(record.mtm_desk_usd)


def test_stale_quote_exact_age_boundary_and_one_second_over() -> None:
    rule = make_rule()
    exact_boundary = make_quote(AS_OF - timedelta(hours=rule.max_quote_age_hours))
    one_second_stale = make_quote(
        AS_OF - timedelta(hours=rule.max_quote_age_hours, seconds=1)
    )

    fresh_boundary_record = compute_position_valuation(
        make_position(), exact_boundary, rule, "EDGE-RUN", AS_OF
    )
    stale_record = compute_position_valuation(
        make_position(), one_second_stale, rule, "EDGE-RUN", AS_OF
    )

    assert fresh_boundary_record.stale_pva_usd == Decimal(0)
    assert stale_record.stale_pva_usd == Decimal("312.500000")


def test_level_three_model_reserve_uses_independent_mtm() -> None:
    level3_rule = make_rule(FairValueLevel.LEVEL_3)
    position = make_position(level=FairValueLevel.LEVEL_3)
    record = compute_position_valuation(position, make_quote(), level3_rule, "EDGE-RUN", AS_OF)

    expected_model_pva = abs(record.mtm_ind_usd) * Decimal("20") * Decimal("0.0001")
    assert record.model_pva_usd == expected_model_pva
    assert record.model_pva_usd == Decimal("250.000000")


def test_c10_sql_summary_reconciles_to_excel_to_cents(tmp_path: Path) -> None:
    db_path = tmp_path / "edge.db"
    workbook_path = tmp_path / "edge_report.xlsx"
    run_id = "C10-RECONCILIATION"
    position = make_position(Decimal("100"))
    quote = make_quote()
    rule = make_rule()
    record = compute_position_valuation(position, quote, rule, run_id, AS_OF)

    init_db(db_path)
    insert_run(db_path, run_id, position.valuation_date, "edge-test")
    save_valuations(db_path, [record], [position])
    export_control_pack_xlsx(db_path, run_id, workbook_path)
    sql_summary = query_view(db_path, "vw_desk_summary", run_id)[0]
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    summary_sheet = workbook["Executive_Summary"]
    headers = [cell.value for cell in summary_sheet[1]]
    totals_to_reconcile = (
        ("total_desk_mtm_usd", "total_desk_mtm_usd"),
        ("total_independent_mtm_usd", "total_independent_mtm_usd"),
        ("net_ipv_pnl_diff_usd", "net_ipv_pnl_diff_usd"),
        ("total_bid_offer_fva_usd", "total_bid_offer_fva_usd"),
        ("total_pva_usd", "total_pva_usd"),
    )
    excel_totals = {
        sql_column: Decimal(
            str(summary_sheet.cell(2, headers.index(excel_column) + 1).value)
        )
        for excel_column, sql_column in totals_to_reconcile
    }
    workbook.close()

    for sql_column, excel_total in excel_totals.items():
        difference = abs(sql_summary[sql_column] - excel_total)
        assert difference.quantize(Decimal("0.01")) == Decimal("0.00")