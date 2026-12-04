"""Domain-specific exceptions raised by the ValuGrid pipeline."""


class ValuGridError(Exception):
	"""Base class for expected ValuGrid failures."""


class InputValidationError(ValuGridError):
	"""Raised when input data fails domain validation."""


class MissingMarketDataError(ValuGridError):
	"""Raised when a position has no corresponding market data."""


class StaleQuoteError(ValuGridError):
	"""Raised when a market quote exceeds its permitted age."""


class ToleranceConfigError(ValuGridError):
	"""Raised when tolerance configuration is invalid or incomplete."""


class DatabaseIntegrityError(ValuGridError):
	"""Raised when persisted data violates database integrity rules."""


class ReconciliationError(ValuGridError):
	"""Raised when valuation or control reconciliation cannot complete."""