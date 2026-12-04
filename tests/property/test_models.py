"""Property-based checks for ValuGrid model invariants."""

from datetime import date
from decimal import Decimal

from hypothesis import given
from hypothesis import strategies as st

from valugrid.models import AssetClass, DeskPosition, FairValueLevel


@given(st.integers(min_value=-1_000_000_000, max_value=1_000_000_000).filter(bool))
def test_any_nonzero_integer_notional_is_accepted(notional: int) -> None:
    position = DeskPosition(
        position_id="POS-1",
        book_id="BOOK-1",
        desk_name="Macro Rates",
        asset_class=AssetClass.RATES_SWAP,
        fair_value_level=FairValueLevel.LEVEL_2,
        instrument_id="INS-1",
        currency="USD",
        notional=Decimal(notional),
        desk_price=Decimal("99.125"),
        valuation_date=date(2026, 12, 3),
    )
    assert position.notional != 0