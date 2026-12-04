"""Hypothesis proofs for ValuGrid's core financial and control invariants."""

from datetime import UTC, datetime, timedelta
from decimal import Decimal

from hypothesis import given, settings
from hypothesis import strategies as st

from valugrid.controls import classify_rag
from valugrid.models import (
    AssetClass,
    DeskPosition,
    FairValueLevel,
    MarketQuote,
    RAGStatus,
    ToleranceRule,
)
from valugrid.valuations import compute_position_valuation


@st.composite
def desk_position_strategy(
    draw: st.DrawFn,
    asset_class: AssetClass | None = None,
    fair_value_level: FairValueLevel | None = None,
) -> DeskPosition:
    asset = asset_class or draw(st.sampled_from(list(AssetClass)))
    level = fair_value_level or draw(st.sampled_from(list(FairValueLevel)))
    notional_cents = draw(st.integers(min_value=-100_000_000, max_value=100_000_000).filter(bool))
    price_cents = draw(st.integers(min_value=1, max_value=1_000_000))
    return DeskPosition(
        position_id="PROPERTY-POSITION",
        book_id="PROPERTY-BOOK",
        desk_name="Property Desk",
        asset_class=asset,
        fair_value_level=level,
        instrument_id="PROPERTY-INSTRUMENT",
        currency="USD",
        notional=Decimal(notional_cents) / Decimal(100),
        desk_price=Decimal(price_cents) / Decimal(100),
        valuation_date=datetime(2026, 12, 3).date(),
    )


@st.composite
def market_quote_strategy(draw: st.DrawFn) -> MarketQuote:
    mid_cents = draw(st.integers(min_value=101, max_value=1_000_000))
    max_spread_cents = min(100, mid_cents - 1)
    bid_spread_cents = draw(st.integers(min_value=0, max_value=max_spread_cents))
    ask_spread_cents = draw(st.integers(min_value=0, max_value=100))
    timestamp = draw(
        st.datetimes(
            min_value=datetime(2000, 1, 1),
            max_value=datetime(2090, 1, 1),
            timezones=st.just(UTC),
        )
    )
    return MarketQuote(
        instrument_id="PROPERTY-INSTRUMENT",
        quote_timestamp=timestamp,
        bid_price=Decimal(mid_cents - bid_spread_cents) / Decimal(100),
        mid_price=Decimal(mid_cents) / Decimal(100),
        ask_price=Decimal(mid_cents + ask_spread_cents) / Decimal(100),
        fx_rate_to_usd=Decimal(draw(st.integers(min_value=1, max_value=100_000))) / Decimal(10_000),
        source="Hypothesis Composite",
    )


@st.composite
def tolerance_rule_strategy(
    draw: st.DrawFn,
    asset_class: AssetClass | None = None,
    fair_value_level: FairValueLevel | None = None,
) -> ToleranceRule:
    asset = asset_class or draw(st.sampled_from(list(AssetClass)))
    level = fair_value_level or draw(st.sampled_from(list(FairValueLevel)))
    green_bps = draw(st.integers(min_value=1, max_value=1_000))
    amber_bps = green_bps + draw(st.integers(min_value=1, max_value=1_000))
    return ToleranceRule(
        asset_class=asset,
        fair_value_level=level,
        green_bps=Decimal(green_bps),
        amber_bps=Decimal(amber_bps),
        max_quote_age_hours=draw(st.integers(min_value=1, max_value=72)),
        stale_penalty_bps=Decimal(draw(st.integers(min_value=0, max_value=200))),
        level3_model_bps=Decimal(draw(st.integers(min_value=0, max_value=200))),
    )


@st.composite
def valuation_case_strategy(draw: st.DrawFn):
    asset = draw(st.sampled_from(list(AssetClass)))
    level = draw(st.sampled_from(list(FairValueLevel)))
    position = draw(desk_position_strategy(asset, level))
    quote = draw(market_quote_strategy())
    rule = draw(tolerance_rule_strategy(asset, level))
    age_seconds = draw(st.integers(min_value=0, max_value=172_801))
    as_of = quote.quote_timestamp + timedelta(seconds=age_seconds)
    return position, quote, rule, as_of


@settings(max_examples=200, derandomize=True, deadline=None)
@given(valuation_case_strategy())
def test_c1_identical_inputs_are_deterministic(case: tuple) -> None:
    position, quote, rule, as_of = case
    first = compute_position_valuation(position, quote, rule, "PROPERTY-RUN", as_of)
    second = compute_position_valuation(position, quote, rule, "PROPERTY-RUN", as_of)
    assert first == second


@settings(max_examples=200, derandomize=True, deadline=None)
@given(valuation_case_strategy())
def test_c2_bid_offer_fva_is_symmetric_for_long_and_short(case: tuple) -> None:
    position, quote, rule, as_of = case
    position_data = position.model_dump()
    position_data["notional"] = -position.notional
    short_position = DeskPosition.model_validate(position_data)
    long_result = compute_position_valuation(position, quote, rule, "PROPERTY-RUN", as_of)
    short_result = compute_position_valuation(short_position, quote, rule, "PROPERTY-RUN", as_of)
    assert long_result.bid_offer_fva_usd == short_result.bid_offer_fva_usd


@settings(max_examples=200, derandomize=True, deadline=None)
@given(valuation_case_strategy())
def test_c3_zero_spread_and_fresh_quote_collapse_total_adjustment(case: tuple) -> None:
    position, quote, rule, _ = case
    level = FairValueLevel.LEVEL_2
    position_data = position.model_dump()
    position_data["fair_value_level"] = level
    position = DeskPosition.model_validate(position_data)
    rule_data = rule.model_dump()
    rule_data["fair_value_level"] = level
    rule_data["level3_model_bps"] = Decimal(0)
    rule = ToleranceRule.model_validate(rule_data)
    quote_data = quote.model_dump()
    quote_data.update({"bid_price": quote.mid_price, "ask_price": quote.mid_price})
    zero_spread_quote = MarketQuote.model_validate(quote_data)
    as_of = quote.quote_timestamp + timedelta(hours=rule.max_quote_age_hours)

    record = compute_position_valuation(position, zero_spread_quote, rule, "PROPERTY-RUN", as_of)

    assert record.total_adjustment_usd == Decimal(0)


@settings(max_examples=200, derandomize=True, deadline=None)
@given(valuation_case_strategy())
def test_c4_equal_desk_and_mid_prices_have_zero_ipv_pnl(case: tuple) -> None:
    position, quote, rule, as_of = case
    position_data = position.model_dump()
    position_data["desk_price"] = quote.mid_price
    aligned_position = DeskPosition.model_validate(position_data)

    record = compute_position_valuation(aligned_position, quote, rule, "PROPERTY-RUN", as_of)

    assert record.ipv_price_diff == Decimal(0)
    assert record.ipv_pnl_diff_usd == Decimal(0)


@settings(max_examples=200, derandomize=True, deadline=None)
@given(valuation_case_strategy(), st.integers(min_value=1, max_value=10_000))
def test_c5_wider_ask_spread_never_reduces_fva(case: tuple, extra_cents: int) -> None:
    position, quote, rule, as_of = case
    wider_data = quote.model_dump()
    wider_data["ask_price"] = quote.ask_price + Decimal(extra_cents) / Decimal(100)
    wider_quote = MarketQuote.model_validate(wider_data)
    original = compute_position_valuation(position, quote, rule, "PROPERTY-RUN", as_of)
    wider = compute_position_valuation(position, wider_quote, rule, "PROPERTY-RUN", as_of)

    assert wider.bid_offer_fva_usd >= original.bid_offer_fva_usd


@settings(max_examples=200, derandomize=True, deadline=None)
@given(
    valuation_case_strategy(),
    st.decimals(min_value=Decimal("-10000"), max_value=Decimal("10000"), places=4),
    st.booleans(),
    st.booleans(),
)
def test_c6_rag_status_is_exhaustive(
    case: tuple, ipv_diff_bps: Decimal, is_stale: bool, is_missing: bool
) -> None:
    _, _, rule, _ = case
    status, _ = classify_rag(ipv_diff_bps, rule, is_stale, is_missing)
    assert status in {RAGStatus.GREEN.value, RAGStatus.AMBER.value, RAGStatus.RED.value}