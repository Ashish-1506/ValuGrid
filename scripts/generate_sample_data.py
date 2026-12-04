"""Generate deterministic sample positions, quotes, and tolerance rules."""

from __future__ import annotations

import argparse
import csv
import json
import random
from datetime import UTC, date, datetime, time, timedelta
from decimal import Decimal, localcontext
from pathlib import Path

type Row = dict[str, str]
VALUATION_DATE = date(2026, 12, 3)
VALUATION_TIME = datetime.combine(VALUATION_DATE, time(20), tzinfo=UTC)
DESKS = ("Macro Rates", "G10 FX", "Corporate Credit", "Equity Derivatives")
ASSET_CLASSES = ("RATES_SWAP", "FX_FORWARD", "CORP_BOND", "EQUITY_OPTION")
FAIR_VALUE_LEVELS = ("LEVEL_1", "LEVEL_2", "LEVEL_3")
CURRENCIES = (
	("USD", "EUR"),
	("USD", "EUR", "GBP", "JPY"),
	("USD", "EUR", "GBP"),
	("USD", "EUR"),
)
FX_RATES = {
	"USD": Decimal("1"),
	"EUR": Decimal("1.08"),
	"GBP": Decimal("1.27"),
	"JPY": Decimal("0.0067"),
}
BREACH_NUMBERS = {5, 22, 44, 67, 93, 115}
STALE_NUMBERS = {8, 36, 64, 92}
MISSING_NUMBERS = {15, 101}
PRICE_QUANTUM = Decimal("0.000001")


def make_position(number: int, rng: random.Random) -> tuple[Row, Decimal]:
	"""Build a seeded position row and its independent midpoint."""
	desk_index = (number - 1) // 30
	desk = DESKS[desk_index]
	fair_value_level = (
		"LEVEL_3"
		if number % 12 == 0
		else "LEVEL_2"
		if number % 2 == 0
		else "LEVEL_1"
	)
	currency = rng.choice(CURRENCIES[desk_index])
	with localcontext() as context:
		context.prec = 28
		mid_price = Decimal(rng.randint(10_000, 250_000)) / Decimal(1000)
		deviation_bps = Decimal(200 if number in BREACH_NUMBERS else rng.randint(-3, 3))
		desk_price = (mid_price * (Decimal(1) + deviation_bps / Decimal(10_000))).quantize(
			PRICE_QUANTUM
		)
	sign = rng.choice((-1, 1))
	notional = Decimal(sign * rng.randint(1, 50) * 100_000)
	row = {
		"position_id": f"VG-POS-{number:03d}",
		"book_id": f"{desk.replace(' ', '').upper()}-{rng.randint(1, 3):02d}",
		"desk_name": desk,
		"asset_class": ASSET_CLASSES[desk_index],
		"fair_value_level": fair_value_level,
		"instrument_id": f"VG-INS-{number:03d}",
		"currency": currency,
		"notional": str(notional),
		"desk_price": str(desk_price),
		"valuation_date": VALUATION_DATE.isoformat(),
	}
	return row, mid_price


def make_quote(number: int, instrument_id: str, currency: str, mid_price: Decimal) -> Row:
	"""Build an independent quote row for one instrument."""
	spread_bps = Decimal(10 + number % 16)
	quote_time = VALUATION_TIME - timedelta(hours=72 if number in STALE_NUMBERS else 1)
	with localcontext() as context:
		context.prec = 28
		spread = mid_price * spread_bps / Decimal(10_000)
		bid_price = (mid_price - spread).quantize(PRICE_QUANTUM)
		ask_price = (mid_price + spread).quantize(PRICE_QUANTUM)
		rounded_mid = mid_price.quantize(PRICE_QUANTUM)
	return {
		"instrument_id": instrument_id,
		"quote_timestamp": quote_time.isoformat(),
		"bid_price": str(bid_price),
		"mid_price": str(rounded_mid),
		"ask_price": str(ask_price),
		"fx_rate_to_usd": str(FX_RATES[currency]),
		"source": "Independent Composite",
	}


def make_tolerance_rules() -> list[Row]:
	"""Build thresholds for every supported asset-class and valuation-level pair."""
	rows = []
	for asset_class in ASSET_CLASSES:
		for fair_value_level in FAIR_VALUE_LEVELS:
			level3 = fair_value_level == "LEVEL_3"
			rows.append(
				{
					"asset_class": asset_class,
					"fair_value_level": fair_value_level,
					"green_bps": "10" if level3 else "5",
					"amber_bps": "30" if level3 else "15",
					"max_quote_age_hours": "24",
					"stale_penalty_bps": "25",
					"level3_model_bps": "20" if level3 else "0",
				}
			)
	return rows


def build_sample_rows(seed: int = 42) -> tuple[list[Row], list[Row], list[Row]]:
	"""Create all sample rows deterministically from the supplied seed."""
	rng = random.Random(seed)
	positions: list[Row] = []
	quotes: list[Row] = []
	for number in range(1, 121):
		position, mid_price = make_position(number, rng)
		positions.append(position)
		if number not in MISSING_NUMBERS:
			quotes.append(
				make_quote(number, position["instrument_id"], position["currency"], mid_price)
			)
	return positions, quotes, make_tolerance_rules()


def write_csv(path: Path, rows: list[Row]) -> None:
	"""Write rows with a stable header and UTF-8 encoding."""
	with path.open("w", newline="", encoding="utf-8") as output:
		writer = csv.DictWriter(output, fieldnames=list(rows[0]))
		writer.writeheader()
		writer.writerows(rows)


def generate_sample_data(seed: int = 42, output_dir: Path | None = None) -> None:
	"""Generate the standard CSV and JSON fixtures under data/raw."""
	target = output_dir or Path(__file__).resolve().parents[1] / "data" / "raw"
	target.mkdir(parents=True, exist_ok=True)
	positions, quotes, rules = build_sample_rows(seed)
	write_csv(target / "desk_positions.csv", positions)
	write_csv(target / "market_quotes.csv", quotes)
	with (target / "tolerance_rules.json").open("w", encoding="utf-8") as output:
		json.dump(rules, output, indent=2)
		output.write("\n")
	print(f"Generated {len(positions)} positions, {len(quotes)} quotes, and {len(rules)} rules.")


def main() -> None:
	"""Parse the optional seed and generate sample data."""
	parser = argparse.ArgumentParser(description=__doc__)
	parser.add_argument("--seed", type=int, default=42)
	args = parser.parse_args()
	generate_sample_data(seed=args.seed)


if __name__ == "__main__":
	main()