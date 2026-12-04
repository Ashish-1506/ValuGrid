"""Tests for validated CSV and JSON loaders."""

import json
from pathlib import Path

import pytest

from scripts.generate_sample_data import generate_sample_data
from valugrid.errors import InputValidationError, ToleranceConfigError
from valugrid.loader import load_positions_csv, load_quotes_csv, load_tolerances_json


def test_loaders_validate_generated_files(tmp_path: Path) -> None:
    generate_sample_data(seed=42, output_dir=tmp_path)

    positions = load_positions_csv(tmp_path / "desk_positions.csv")
    quotes = load_quotes_csv(tmp_path / "market_quotes.csv")
    tolerances = load_tolerances_json(tmp_path / "tolerance_rules.json")

    assert len(positions) == 120
    assert len(quotes) == 118
    assert len(tolerances) == 12


def test_loaders_reject_unknown_input_fields(tmp_path: Path) -> None:
    generate_sample_data(seed=42, output_dir=tmp_path)
    positions_path = tmp_path / "desk_positions.csv"
    position_lines = positions_path.read_text(encoding="utf-8").splitlines()
    position_lines[0] += ",unexpected"
    positions_path.write_text("\n".join(position_lines), encoding="utf-8")
    tolerance_path = tmp_path / "tolerance_rules.json"
    tolerance_rules = json.loads(tolerance_path.read_text(encoding="utf-8"))
    tolerance_rules[0]["unexpected"] = "value"
    tolerance_path.write_text(json.dumps(tolerance_rules), encoding="utf-8")

    with pytest.raises(InputValidationError, match="Unexpected CSV columns"):
        load_positions_csv(positions_path)
    with pytest.raises(ToleranceConfigError, match="Extra inputs are not permitted"):
        load_tolerances_json(tolerance_path)