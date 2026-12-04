"""Exact Decimal valuation, IPV, and reserve calculations."""

from datetime import datetime
from decimal import Decimal, localcontext

from valugrid.controls import classify_rag
from valugrid.errors import MissingMarketDataError
from valugrid.models import (
	DeskPosition,
	FairValueLevel,
	MarketQuote,
	RAGStatus,
	ToleranceRule,
	ValuationRecord,
)

BPS_MULTIPLIER = Decimal("0.0001")
TEN_THOUSAND = Decimal("10000")
ZERO = Decimal("0")


def _missing_quote_record(
	position: DeskPosition, rule: ToleranceRule, run_id: str
) -> ValuationRecord:
	"""Use a 1:1 FX assumption, zero independent MtM, and full-exposure reserves."""
	mtm_desk_usd = position.notional * position.desk_price
	exposure = abs(mtm_desk_usd)
	stale_pva_usd = exposure * rule.stale_penalty_bps * BPS_MULTIPLIER
	model_pva_usd = (
		exposure * rule.level3_model_bps * BPS_MULTIPLIER
		if position.fair_value_level is FairValueLevel.LEVEL_3
		else ZERO
	)
	total_adjustment_usd = exposure + stale_pva_usd + model_pva_usd
	return ValuationRecord(
		run_id=run_id,
		position_id=position.position_id,
		mtm_desk_usd=mtm_desk_usd,
		mtm_ind_usd=ZERO,
		ipv_price_diff=position.desk_price,
		ipv_pnl_diff_usd=mtm_desk_usd,
		ipv_diff_bps=TEN_THOUSAND,
		bid_offer_fva_usd=exposure,
		stale_pva_usd=stale_pva_usd,
		model_pva_usd=model_pva_usd,
		total_adjustment_usd=total_adjustment_usd,
		rag_status=RAGStatus.RED,
		exception_reason="MISSING_MARKET_QUOTE",
	)


def _quote_age_hours(as_of_ts: datetime, quote_ts: datetime) -> Decimal:
	delta = as_of_ts - quote_ts
	elapsed_seconds = (
		Decimal(delta.days * 86_400 + delta.seconds)
		+ Decimal(delta.microseconds) / Decimal(1_000_000)
	)
	return elapsed_seconds / Decimal(3_600)


def _valuation_marks(
	position: DeskPosition, quote: MarketQuote
) -> tuple[Decimal, Decimal, Decimal, Decimal, Decimal, Decimal]:
	mtm_desk_usd = position.notional * position.desk_price * quote.fx_rate_to_usd
	mtm_ind_usd = position.notional * quote.mid_price * quote.fx_rate_to_usd
	ipv_price_diff = position.desk_price - quote.mid_price
	ipv_pnl_diff_usd = mtm_desk_usd - mtm_ind_usd
	ipv_diff_bps = abs(ipv_price_diff) / quote.mid_price * TEN_THOUSAND
	bid_offer_fva_usd = (
		Decimal("0.5")
		* abs(position.notional)
		* (quote.ask_price - quote.bid_price)
		* quote.fx_rate_to_usd
	)
	return (
		mtm_desk_usd,
		mtm_ind_usd,
		ipv_price_diff,
		ipv_pnl_diff_usd,
		ipv_diff_bps,
		bid_offer_fva_usd,
	)


def _quote_reserves(
	position: DeskPosition,
	quote: MarketQuote,
	rule: ToleranceRule,
	as_of_ts: datetime,
	mtm_ind_usd: Decimal,
	ipv_diff_bps: Decimal,
) -> tuple[Decimal, Decimal, Decimal, bool, str, str]:
	is_stale = _quote_age_hours(as_of_ts, quote.quote_timestamp) > Decimal(
		rule.max_quote_age_hours
	)
	stale_pva_usd = (
		abs(mtm_ind_usd) * rule.stale_penalty_bps * BPS_MULTIPLIER if is_stale else ZERO
	)
	model_pva_usd = (
		abs(mtm_ind_usd) * rule.level3_model_bps * BPS_MULTIPLIER
		if position.fair_value_level is FairValueLevel.LEVEL_3
		else ZERO
	)
	total_adjustment_usd = stale_pva_usd + model_pva_usd
	rag_status, reason = classify_rag(ipv_diff_bps, rule, is_stale, False)
	return stale_pva_usd, model_pva_usd, total_adjustment_usd, is_stale, rag_status, reason


def _build_valuation_record(
	position: DeskPosition,
	run_id: str,
	marks: tuple[Decimal, Decimal, Decimal, Decimal, Decimal, Decimal],
	reserves: tuple[Decimal, Decimal, Decimal, bool, str, str],
) -> ValuationRecord:
	mtm_desk_usd, mtm_ind_usd, price_diff, pnl_diff, diff_bps, fva = marks
	stale_pva, model_pva, _, _, rag_status, reason = reserves
	return ValuationRecord(
		run_id=run_id,
		position_id=position.position_id,
		mtm_desk_usd=mtm_desk_usd,
		mtm_ind_usd=mtm_ind_usd,
		ipv_price_diff=price_diff,
		ipv_pnl_diff_usd=pnl_diff,
		ipv_diff_bps=diff_bps,
		bid_offer_fva_usd=fva,
		stale_pva_usd=stale_pva,
		model_pva_usd=model_pva,
		total_adjustment_usd=fva + stale_pva + model_pva,
		rag_status=RAGStatus(rag_status),
		exception_reason=reason or None,
	)


def _compute_quoted_valuation(
	position: DeskPosition,
	quote: MarketQuote,
	rule: ToleranceRule,
	run_id: str,
	as_of_ts: datetime,
) -> ValuationRecord:
	marks = _valuation_marks(position, quote)
	reserves = _quote_reserves(position, quote, rule, as_of_ts, marks[1], marks[4])
	return _build_valuation_record(position, run_id, marks, reserves)


def compute_position_valuation(
	position: DeskPosition,
	quote: MarketQuote | None,
	rule: ToleranceRule,
	run_id: str,
	as_of_ts: datetime,
	strict_mode: bool = False,
) -> ValuationRecord:
	"""Calculate one position's exact marks, IPV variance, and reserves."""
	with localcontext() as context:
		context.prec = 28
		if quote is None:
			if strict_mode:
				raise MissingMarketDataError(
					f"No market quote for instrument {position.instrument_id}"
				)
			return _missing_quote_record(position, rule, run_id)
		return _compute_quoted_valuation(position, quote, rule, run_id, as_of_ts)