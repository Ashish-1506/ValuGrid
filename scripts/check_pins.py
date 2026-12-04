"""Validate that every declared dependency uses an exact == version pin."""

from __future__ import annotations

import re
import sys
from pathlib import Path

PIN_PATTERN = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]*==[A-Za-z0-9][A-Za-z0-9.!+_-]*$")


def main() -> int:
    """Return a failure status when a dependency is not exactly pinned."""
    root = Path(__file__).resolve().parents[1]
    requirement_files = (root / "requirements.txt", root / "requirements-dev.txt")
    errors: list[str] = []

    for requirement_file in requirement_files:
        for line_number, raw_line in enumerate(requirement_file.read_text().splitlines(), start=1):
            line = raw_line.strip()
            if not line or line.startswith("#") or line.startswith("-r "):
                continue
            if not PIN_PATTERN.fullmatch(line):
                errors.append(
                    f"{requirement_file.name}:{line_number}: expected NAME==VERSION, "
                    f"got {line!r}"
                )

    if errors:
        print("Dependency pin check failed:", file=sys.stderr)
        print("\n".join(errors), file=sys.stderr)
        return 1

    print("All declared dependencies use exact == pins.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())