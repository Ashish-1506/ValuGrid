"""Property-based checks for valuation sign and reserve invariants."""

from datetime import UTC, datetime
from decimal import Decimal

from hypothesis import given
from hypothesis import strategies as st

from valugrid.models import (
    AssetClass,
    DeskPosition,
    FairValueLevel,
    MarketQuote,
    ToleranceRule,
)
from valugrid.valuations import compute_position_valuation


@given(st.integers(min_value=1, max_value=1_000_000))
def test_fva_is_sign_invariant_and_mtm_changes_sign(notional: int) -> None:
    position_values = {
        "position_id": "POS-1",
        "book_id": "BOOK-1",
        "desk_name": "Macro Rates",
        "asset_class": AssetClass.RATES_SWAP,
        "fair_value_level": FairValueLevel.LEVEL_2,
        "instrument_id": "INS-1",
        "currency": "USD",
        "desk_price": Decimal("101"),
        "valuation_date": datetime(2026, 12, 3).date(),
    }
    long_position = DeskPosition(notional=Decimal(notional), **position_values)
    short_position = DeskPosition(notional=Decimal(-notional), **position_values)
    quote = MarketQuote(
        instrument_id="INS-1",
        quote_timestamp=datetime(2026, 12, 3, 19, tzinfo=UTC),
        bid_price=Decimal("98"),
        mid_price=Decimal("100"),
        ask_price=Decimal("102"),
        fx_rate_to_usd=Decimal("1.25"),
        source="Composite",
    )
    rule = ToleranceRule(
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=FairValueLevel.LEVEL_2,
        green_bps=Decimal("5"),
        amber_bps=Decimal("50"),
        max_quote_age_hours=24,
        stale_penalty_bps=Decimal("25"),
        level3_model_bps=Decimal("20"),
    )
    as_of = datetime(2026, 12, 3, 20, tzinfo=UTC)
    long_result = compute_position_valuation(long_position, quote, rule, "RUN", as_of)
    short_result = compute_position_valuation(short_position, quote, rule, "RUN", as_of)

    assert long_result.mtm_desk_usd == -short_result.mtm_desk_usd
    assert long_result.ipv_pnl_diff_usd == -short_result.ipv_pnl_diff_usd
    assert long_result.bid_offer_fva_usd == short_result.bid_offer_fva_usd