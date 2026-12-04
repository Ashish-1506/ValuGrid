"""SQLite serialization helpers for independent quotes and tolerance rules."""

from __future__ import annotations

import sqlite3
from collections.abc import Iterator, Sequence

from valugrid.models import MarketQuote, ToleranceRule

QUOTE_UPSERT_SQL = """INSERT INTO market_quotes VALUES (?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(instrument_id, quote_timestamp) DO UPDATE SET
    bid_price = excluded.bid_price, mid_price = excluded.mid_price,
    ask_price = excluded.ask_price, fx_rate_to_usd = excluded.fx_rate_to_usd,
    source = excluded.source"""
TOLERANCE_UPSERT_SQL = """INSERT INTO tolerance_rules VALUES (?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(asset_class, fair_value_level) DO UPDATE SET
    green_bps = excluded.green_bps, amber_bps = excluded.amber_bps,
    max_quote_age_hours = excluded.max_quote_age_hours,
    stale_penalty_bps = excluded.stale_penalty_bps,
    level3_model_bps = excluded.level3_model_bps"""


def _quote_parameters(quotes: Sequence[MarketQuote]) -> Iterator[tuple[object, ...]]:
    for quote in quotes:
        yield (
            quote.instrument_id,
            quote.quote_timestamp.isoformat(),
            str(quote.bid_price),
            str(quote.mid_price),
            str(quote.ask_price),
            str(quote.fx_rate_to_usd),
            quote.source,
        )


def _tolerance_parameters(rules: Sequence[ToleranceRule]) -> Iterator[tuple[object, ...]]:
    for rule in rules:
        yield (
            rule.asset_class.value,
            rule.fair_value_level.value,
            str(rule.green_bps),
            str(rule.amber_bps),
            rule.max_quote_age_hours,
            str(rule.stale_penalty_bps),
            str(rule.level3_model_bps),
        )


def save_market_inputs(
    connection: sqlite3.Connection,
    quotes: Sequence[MarketQuote],
    rules: Sequence[ToleranceRule],
) -> None:
    """Upsert quotes and tolerance rules in the caller's transaction."""
    connection.executemany(QUOTE_UPSERT_SQL, _quote_parameters(quotes))
    connection.executemany(TOLERANCE_UPSERT_SQL, _tolerance_parameters(rules))