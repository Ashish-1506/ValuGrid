"""Unit tests for ValuGrid's validated Pydantic models."""

from datetime import UTC, date, datetime
from decimal import Decimal

import pytest
from pydantic import ValidationError

from valugrid.errors import InputValidationError
from valugrid.models import (
    AssetClass,
    DeskPosition,
    FairValueLevel,
    MarketQuote,
    RAGStatus,
    ToleranceRule,
    ValuationRecord,
)


def valid_position(**overrides: object) -> DeskPosition:
    """Create a valid desk position with optional field overrides."""
    values: dict[str, object] = {
        "position_id": "POS-1",
        "book_id": "BOOK-1",
        "desk_name": "Macro Rates",
        "asset_class": AssetClass.RATES_SWAP,
        "fair_value_level": FairValueLevel.LEVEL_2,
        "instrument_id": "INS-1",
        "currency": "USD",
        "notional": Decimal("1000000"),
        "desk_price": Decimal("99.125"),
        "valuation_date": date(2026, 12, 3),
    }
    values.update(overrides)
    return DeskPosition.model_validate(values)


def test_desk_position_is_immutable_and_forbids_extra_fields() -> None:
    position = valid_position()
    with pytest.raises(ValidationError):
        position.desk_name = "Changed"
    with pytest.raises(ValidationError):
        valid_position(unexpected="value")


@pytest.mark.parametrize("notional", [Decimal("NaN"), Decimal("Infinity")])
def test_desk_position_rejects_zero_or_nonfinite_notional(notional: Decimal) -> None:
    with pytest.raises(ValidationError):
        valid_position(notional=notional)


def test_desk_position_rejects_zero_notional_with_domain_error() -> None:
    with pytest.raises(InputValidationError, match="notional must not be zero"):
        valid_position(notional=Decimal(0))


@pytest.mark.parametrize("desk_price", [Decimal(0), Decimal(-1)])
def test_desk_position_requires_positive_price(desk_price: Decimal) -> None:
    with pytest.raises(ValidationError):
        valid_position(desk_price=desk_price)


def test_market_quote_accepts_ordered_prices() -> None:
    quote = MarketQuote(
        instrument_id="INS-1",
        quote_timestamp=datetime(2026, 12, 3, 19, tzinfo=UTC),
        bid_price=Decimal("99"),
        mid_price=Decimal("100"),
        ask_price=Decimal("101"),
        fx_rate_to_usd=Decimal("1"),
        source="Composite",
    )
    assert quote.bid_price <= quote.mid_price <= quote.ask_price


def test_market_quote_rejects_prices_out_of_order() -> None:
    with pytest.raises(InputValidationError, match="bid_price <= mid_price <= ask_price"):
        MarketQuote(
            instrument_id="INS-1",
            quote_timestamp=datetime(2026, 12, 3, tzinfo=UTC),
            bid_price=Decimal("101"),
            mid_price=Decimal("100"),
            ask_price=Decimal("99"),
            fx_rate_to_usd=Decimal("1"),
            source="Composite",
        )


def test_tolerance_rule_requires_amber_above_green() -> None:
    with pytest.raises(ValidationError, match="amber_bps must be greater"):
        ToleranceRule(
            asset_class=AssetClass.FX_FORWARD,
            fair_value_level=FairValueLevel.LEVEL_1,
            green_bps=Decimal("5"),
            amber_bps=Decimal("5"),
            max_quote_age_hours=24,
            stale_penalty_bps=Decimal(0),
            level3_model_bps=Decimal(0),
        )


def test_tolerance_rule_rejects_nonpositive_age() -> None:
    with pytest.raises(ValidationError):
        ToleranceRule(
            asset_class=AssetClass.FX_FORWARD,
            fair_value_level=FairValueLevel.LEVEL_1,
            green_bps=Decimal("5"),
            amber_bps=Decimal("10"),
            max_quote_age_hours=0,
            stale_penalty_bps=Decimal(0),
            level3_model_bps=Decimal(0),
        )


def test_valuation_record_uses_typed_control_status() -> None:
    record = ValuationRecord(
        run_id="RUN-1",
        position_id="POS-1",
        mtm_desk_usd=Decimal("100"),
        mtm_ind_usd=Decimal("99"),
        ipv_price_diff=Decimal("1"),
        ipv_pnl_diff_usd=Decimal("1"),
        ipv_diff_bps=Decimal("10"),
        bid_offer_fva_usd=Decimal("0"),
        stale_pva_usd=Decimal("0"),
        model_pva_usd=Decimal("0"),
        total_adjustment_usd=Decimal("0"),
        rag_status=RAGStatus.GREEN,
        exception_reason=None,
    )
    assert record.rag_status is RAGStatus.GREEN