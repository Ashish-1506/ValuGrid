"""Unit tests for ValuGrid's domain exception hierarchy."""

import pytest

from valugrid.errors import (
    DatabaseIntegrityError,
    InputValidationError,
    MissingMarketDataError,
    ReconciliationError,
    StaleQuoteError,
    ToleranceConfigError,
    ValuGridError,
)


@pytest.mark.parametrize(
    "error_type",
    [
        InputValidationError,
        MissingMarketDataError,
        StaleQuoteError,
        ToleranceConfigError,
        DatabaseIntegrityError,
        ReconciliationError,
    ],
)
def test_domain_errors_inherit_from_base(error_type: type[ValuGridError]) -> None:
    error = error_type("test failure")
    assert isinstance(error, ValuGridError)
    assert str(error) == "test failure"