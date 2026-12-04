"""Unit tests for deterministic sample-data generation."""

import csv
import json
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from scripts.generate_sample_data import generate_sample_data


def _read_sample_files(
    tmp_path: Path,
) -> tuple[list[dict[str, str]], list[dict[str, str]], list[dict]]:
    with (tmp_path / "desk_positions.csv").open(encoding="utf-8", newline="") as source:
        positions = list(csv.DictReader(source))
    with (tmp_path / "market_quotes.csv").open(encoding="utf-8", newline="") as source:
        quotes = list(csv.DictReader(source))
    with (tmp_path / "tolerance_rules.json").open(encoding="utf-8") as source:
        tolerance_rules = json.load(source)
    return positions, quotes, tolerance_rules


def _count_breaches(positions: list[dict[str, str]], quotes: list[dict[str, str]]) -> int:
    quotes_by_instrument = {quote["instrument_id"]: quote for quote in quotes}
    return sum(
        abs(Decimal(position["desk_price"]) - Decimal(quote["mid_price"]))
        * Decimal(10_000)
        / Decimal(quote["mid_price"])
        > Decimal(10)
        for position in positions
        if (quote := quotes_by_instrument.get(position["instrument_id"])) is not None
    )


def test_generator_writes_required_seeded_data_conditions(tmp_path: Path) -> None:
    generate_sample_data(seed=42, output_dir=tmp_path)
    positions, quotes, tolerance_rules = _read_sample_files(tmp_path)
    valuation_date = datetime.fromisoformat(positions[0]["valuation_date"])
    stale_count = sum(
        datetime.fromisoformat(quote["quote_timestamp"]).date()
        < valuation_date.date()
        for quote in quotes
    )

    assert len(positions) == 120
    assert len(quotes) == 118
    assert len(tolerance_rules) == 12
    assert {position["desk_name"] for position in positions} == {
        "Macro Rates",
        "G10 FX",
        "Corporate Credit",
        "Equity Derivatives",
    }
    quoted_instruments = {quote["instrument_id"] for quote in quotes}
    assert sum(position["instrument_id"] not in quoted_instruments for position in positions) == 2
    assert _count_breaches(positions, quotes) == 6
    assert stale_count == 4
    assert any(position["fair_value_level"] == "LEVEL_3" for position in positions)