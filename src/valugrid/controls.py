"""Classify valuation exceptions into GREEN, AMBER, and RED tiers."""

from decimal import Decimal, localcontext

from valugrid.models import ToleranceRule


def classify_rag(
	ipv_diff_bps: Decimal,
	rule: ToleranceRule,
	is_stale: bool,
	is_missing: bool,
) -> tuple[str, str]:
	"""Classify tolerance breaches and data-quality exceptions."""
	with localcontext() as context:
		context.prec = 28
		status = "GREEN"
		reasons: list[str] = []
		if is_missing:
			status = "RED"
			reasons.append("MISSING_MARKET_QUOTE")
		if is_stale:
			if status != "RED":
				status = "AMBER"
			reasons.append("STALE_MARKET_QUOTE")

		absolute_bps = abs(ipv_diff_bps)
		if absolute_bps > rule.amber_bps:
			status = "RED"
			reasons.append("IPV_RED")
		elif absolute_bps > rule.green_bps:
			if status == "GREEN":
				status = "AMBER"
			reasons.append("IPV_AMBER")
		return status, ";".join(reasons)