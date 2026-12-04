"""Strict, immutable Pydantic models for ValuGrid inputs and results."""

from datetime import date, datetime
from decimal import Decimal
from enum import StrEnum
from typing import Annotated, Self

from pydantic import BaseModel, ConfigDict, Field, model_validator

from valugrid.errors import InputValidationError

FiniteDecimal = Annotated[Decimal, Field(allow_inf_nan=False)]
PositiveDecimal = Annotated[Decimal, Field(gt=0, allow_inf_nan=False)]
NonNegativeDecimal = Annotated[Decimal, Field(ge=0, allow_inf_nan=False)]


class AssetClass(StrEnum):
	"""Supported ValuGrid asset classes."""

	RATES_SWAP = "RATES_SWAP"
	FX_FORWARD = "FX_FORWARD"
	CORP_BOND = "CORP_BOND"
	EQUITY_OPTION = "EQUITY_OPTION"


class FairValueLevel(StrEnum):
	"""Fair value hierarchy level assigned to a position."""

	LEVEL_1 = "LEVEL_1"
	LEVEL_2 = "LEVEL_2"
	LEVEL_3 = "LEVEL_3"


class RAGStatus(StrEnum):
	"""Control exception tier assigned to a valuation."""

	GREEN = "GREEN"
	AMBER = "AMBER"
	RED = "RED"


class ValuGridModel(BaseModel):
	"""Shared strict and immutable configuration for domain models."""

	model_config = ConfigDict(frozen=True, extra="forbid", strict=True)


class DeskPosition(ValuGridModel):
	"""Validated Front Office position and desk mark."""

	position_id: str
	book_id: str
	desk_name: str
	asset_class: AssetClass
	fair_value_level: FairValueLevel
	instrument_id: str
	currency: str
	notional: FiniteDecimal
	desk_price: PositiveDecimal
	valuation_date: date

	@model_validator(mode="after")
	def validate_nonzero_notional(self) -> Self:
		"""Reject positions with no economic exposure."""
		if self.notional == 0:
			raise InputValidationError("notional must not be zero")
		return self


class MarketQuote(ValuGridModel):
	"""Validated independent market quote and USD conversion rate."""

	instrument_id: str
	quote_timestamp: datetime
	bid_price: PositiveDecimal
	mid_price: PositiveDecimal
	ask_price: PositiveDecimal
	fx_rate_to_usd: PositiveDecimal
	source: str = Field(min_length=1)

	@model_validator(mode="after")
	def validate_price_order(self) -> Self:
		"""Ensure bid, mid, and ask prices are consistently ordered."""
		if not self.bid_price <= self.mid_price <= self.ask_price:
			raise InputValidationError("prices must satisfy bid_price <= mid_price <= ask_price")
		return self


class ToleranceRule(ValuGridModel):
	"""Asset-class and fair-value-level control thresholds."""

	asset_class: AssetClass
	fair_value_level: FairValueLevel
	green_bps: PositiveDecimal
	amber_bps: PositiveDecimal
	max_quote_age_hours: int = Field(gt=0)
	stale_penalty_bps: NonNegativeDecimal
	level3_model_bps: NonNegativeDecimal

	@model_validator(mode="after")
	def validate_amber_threshold(self) -> Self:
		"""Require the amber threshold to exceed the green threshold."""
		if self.amber_bps <= self.green_bps:
			raise ValueError("amber_bps must be greater than green_bps")
		return self


class ValuationRecord(ValuGridModel):
	"""Calculated valuation and control classification for one position."""

	run_id: str
	position_id: str
	mtm_desk_usd: FiniteDecimal
	mtm_ind_usd: FiniteDecimal
	ipv_price_diff: FiniteDecimal
	ipv_pnl_diff_usd: FiniteDecimal
	ipv_diff_bps: FiniteDecimal
	bid_offer_fva_usd: FiniteDecimal
	stale_pva_usd: FiniteDecimal
	model_pva_usd: FiniteDecimal
	total_adjustment_usd: FiniteDecimal
	rag_status: RAGStatus
	exception_reason: str | None = None