"""Unit tests for exact valuations, reserves, and control classifications."""

from datetime import UTC, datetime, timedelta
from decimal import Decimal

import pytest

from valugrid.controls import classify_rag
from valugrid.errors import MissingMarketDataError
from valugrid.models import (
    AssetClass,
    DeskPosition,
    FairValueLevel,
    MarketQuote,
    RAGStatus,
    ToleranceRule,
)
from valugrid.valuations import compute_position_valuation

AS_OF = datetime(2026, 12, 3, 20, tzinfo=UTC)


def make_position(
    notional: Decimal = Decimal("1000"),
    level: FairValueLevel = FairValueLevel.LEVEL_3,
) -> DeskPosition:
    return DeskPosition(
        position_id="POS-1",
        book_id="BOOK-1",
        desk_name="Macro Rates",
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=level,
        instrument_id="INS-1",
        currency="USD",
        notional=notional,
        desk_price=Decimal("101"),
        valuation_date=AS_OF.date(),
    )


def make_quote(
    quote_timestamp: datetime = AS_OF - timedelta(hours=48),
) -> MarketQuote:
    return MarketQuote(
        instrument_id="INS-1",
        quote_timestamp=quote_timestamp,
        bid_price=Decimal("98"),
        mid_price=Decimal("100"),
        ask_price=Decimal("102"),
        fx_rate_to_usd=Decimal("1.25"),
        source="Composite",
    )


def make_rule() -> ToleranceRule:
    return ToleranceRule(
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=FairValueLevel.LEVEL_3,
        green_bps=Decimal("5"),
        amber_bps=Decimal("50"),
        max_quote_age_hours=24,
        stale_penalty_bps=Decimal("25"),
        level3_model_bps=Decimal("20"),
    )


def test_computes_all_valuation_and_reserve_formulas() -> None:
    record = compute_position_valuation(
        make_position(), make_quote(), make_rule(), "RUN-1", AS_OF
    )

    assert record.mtm_desk_usd == Decimal("126250")
    assert record.mtm_ind_usd == Decimal("125000")
    assert record.ipv_price_diff == Decimal("1")
    assert record.ipv_pnl_diff_usd == Decimal("1250")
    assert record.ipv_diff_bps == Decimal("100")
    assert record.bid_offer_fva_usd == Decimal("2500")
    assert record.stale_pva_usd == Decimal("312.500000")
    assert record.model_pva_usd == Decimal("250.000000")
    assert record.total_adjustment_usd == Decimal("3062.500000")
    assert record.rag_status is RAGStatus.RED
    assert record.exception_reason == "STALE_MARKET_QUOTE;IPV_RED"


def test_fresh_level_two_quote_has_no_stale_or_model_pva() -> None:
    record = compute_position_valuation(
        make_position(level=FairValueLevel.LEVEL_2),
        make_quote(AS_OF - timedelta(hours=24)),
        make_rule(),
        "RUN-1",
        AS_OF,
    )

    assert record.stale_pva_usd == Decimal("0")
    assert record.model_pva_usd == Decimal("0")
    assert record.total_adjustment_usd == record.bid_offer_fva_usd


def test_missing_quote_strict_mode_raises() -> None:
    with pytest.raises(MissingMarketDataError):
        compute_position_valuation(make_position(), None, make_rule(), "RUN-1", AS_OF, True)


def test_missing_quote_batch_mode_returns_conservative_red_record() -> None:
    record = compute_position_valuation(make_position(), None, make_rule(), "RUN-1", AS_OF)

    assert record.rag_status is RAGStatus.RED
    assert record.exception_reason == "MISSING_MARKET_QUOTE"
    assert record.mtm_ind_usd == Decimal("0")
    assert record.ipv_pnl_diff_usd == record.mtm_desk_usd
    assert record.bid_offer_fva_usd == abs(record.mtm_desk_usd)
    assert record.stale_pva_usd == abs(record.mtm_desk_usd) * Decimal("0.0025")
    assert record.model_pva_usd == abs(record.mtm_desk_usd) * Decimal("0.002")
    assert record.total_adjustment_usd == (
        record.bid_offer_fva_usd + record.stale_pva_usd + record.model_pva_usd
    )


@pytest.mark.parametrize(
    ("difference", "is_stale", "is_missing", "expected"),
    [
        (Decimal("5"), False, False, ("GREEN", "")),
        (Decimal("25"), False, False, ("AMBER", "IPV_AMBER")),
        (Decimal("50"), False, False, ("AMBER", "IPV_AMBER")),
        (Decimal("50.01"), False, False, ("RED", "IPV_RED")),
        (Decimal("0"), True, False, ("AMBER", "STALE_MARKET_QUOTE")),
        (Decimal("0"), False, True, ("RED", "MISSING_MARKET_QUOTE")),
    ],
)
def test_rag_thresholds_and_data_exceptions(
    difference: Decimal,
    is_stale: bool,
    is_missing: bool,
    expected: tuple[str, str],
) -> None:
    assert classify_rag(difference, make_rule(), is_stale, is_missing) == expected