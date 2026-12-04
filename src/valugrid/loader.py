"""Load and validate positions, independent quotes, and tolerance rules."""

from __future__ import annotations

import csv
import json
from collections.abc import Sequence
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from pydantic import ValidationError

from valugrid.errors import InputValidationError, ToleranceConfigError
from valugrid.models import AssetClass, DeskPosition, FairValueLevel, MarketQuote, ToleranceRule

POSITION_COLUMNS = frozenset(
	{
		"position_id",
		"book_id",
		"desk_name",
		"asset_class",
		"fair_value_level",
		"instrument_id",
		"currency",
		"notional",
		"desk_price",
		"valuation_date",
	}
)
QUOTE_COLUMNS = frozenset(
	{
		"instrument_id",
		"quote_timestamp",
		"bid_price",
		"mid_price",
		"ask_price",
		"fx_rate_to_usd",
		"source",
	}
)


def _required(row: dict[str, str | None], name: str) -> str:
	value = row.get(name)
	if value is None:
		raise ValueError(f"missing required value: {name}")
	return value


def _validate_headers(
	actual: Sequence[str] | None, expected: frozenset[str], path: str | Path
) -> None:
	if actual is None or len(actual) != len(expected) or set(actual) != expected:
		raise InputValidationError(f"Unexpected CSV columns in {path}: {actual}")


def load_positions_csv(path: str | Path) -> list[DeskPosition]:
	"""Read and validate Front Office positions from CSV."""
	positions = []
	try:
		with Path(path).open(encoding="utf-8-sig", newline="") as source:
			reader = csv.DictReader(source)
			_validate_headers(reader.fieldnames, POSITION_COLUMNS, path)
			for line_number, row in enumerate(reader, start=2):
				if None in row:
					raise InputValidationError(f"Unexpected values at {path}:{line_number}")
				try:
					positions.append(
						DeskPosition(
							position_id=_required(row, "position_id"),
							book_id=_required(row, "book_id"),
							desk_name=_required(row, "desk_name"),
							asset_class=AssetClass(_required(row, "asset_class")),
							fair_value_level=FairValueLevel(_required(row, "fair_value_level")),
							instrument_id=_required(row, "instrument_id"),
							currency=_required(row, "currency"),
							notional=Decimal(_required(row, "notional")),
							desk_price=Decimal(_required(row, "desk_price")),
							valuation_date=date.fromisoformat(_required(row, "valuation_date")),
						)
					)
				except (InvalidOperation, KeyError, TypeError, ValueError, ValidationError) as exc:
					raise InputValidationError(
						f"Invalid desk position at {path}:{line_number}: {exc}"
					) from exc
	except (OSError, csv.Error) as exc:
		raise InputValidationError(f"Unable to read positions CSV {path}: {exc}") from exc
	return positions


def load_quotes_csv(path: str | Path) -> list[MarketQuote]:
	"""Read and validate independent market quotes from CSV."""
	quotes = []
	try:
		with Path(path).open(encoding="utf-8-sig", newline="") as source:
			reader = csv.DictReader(source)
			_validate_headers(reader.fieldnames, QUOTE_COLUMNS, path)
			for line_number, row in enumerate(reader, start=2):
				if None in row:
					raise InputValidationError(f"Unexpected values at {path}:{line_number}")
				try:
					quotes.append(
						MarketQuote(
							instrument_id=_required(row, "instrument_id"),
							quote_timestamp=datetime.fromisoformat(
								_required(row, "quote_timestamp")
							),
							bid_price=Decimal(_required(row, "bid_price")),
							mid_price=Decimal(_required(row, "mid_price")),
							ask_price=Decimal(_required(row, "ask_price")),
							fx_rate_to_usd=Decimal(_required(row, "fx_rate_to_usd")),
							source=_required(row, "source"),
						)
					)
				except (InvalidOperation, KeyError, TypeError, ValueError, ValidationError) as exc:
					raise InputValidationError(
						f"Invalid market quote at {path}:{line_number}: {exc}"
					) from exc
	except (OSError, csv.Error) as exc:
		raise InputValidationError(f"Unable to read market quotes CSV {path}: {exc}") from exc
	return quotes


def _tolerance_rule(data: dict[str, object]) -> ToleranceRule:
	age_value = data["max_quote_age_hours"]
	age_hours = int(str(age_value))
	if str(age_hours) != str(age_value):
		raise ValueError("max_quote_age_hours must be an integer")
	validated_data = {
		**data,
		"asset_class": AssetClass(str(data["asset_class"])),
		"fair_value_level": FairValueLevel(str(data["fair_value_level"])),
		"green_bps": Decimal(str(data["green_bps"])),
		"amber_bps": Decimal(str(data["amber_bps"])),
		"max_quote_age_hours": age_hours,
		"stale_penalty_bps": Decimal(str(data["stale_penalty_bps"])),
		"level3_model_bps": Decimal(str(data["level3_model_bps"])),
	}
	return ToleranceRule.model_validate(validated_data)


def load_tolerances_json(path: str | Path) -> list[ToleranceRule]:
	"""Read and validate tolerance rules from a JSON array."""
	try:
		with Path(path).open(encoding="utf-8") as source:
			data = json.load(source)
		if not isinstance(data, list) or not all(isinstance(item, dict) for item in data):
			raise ValueError("tolerance configuration must be a JSON array of objects")
		return [_tolerance_rule(item) for item in data]
	except (InvalidOperation, KeyError, TypeError, ValueError, OSError, ValidationError) as exc:
		raise ToleranceConfigError(f"Unable to load tolerance rules from {path}: {exc}") from exc