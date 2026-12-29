"""Checks the formula calculator against results recorded from real Excel.

The fixture is written by scripts/excel_golden.py (Windows and Excel only); this test
needs neither.
"""

import json
from pathlib import Path
from typing import Any

import pytest
from golden_workbook import DEFAULT_TOLERANCE, build_workbook, calculate_cases, same

FIXTURE = Path(__file__).parent / "fixtures" / "formula_golden.json"
SHARDS = 8


@pytest.fixture(scope="module")
def golden() -> dict[str, Any]:
    return json.loads(FIXTURE.read_text(encoding="utf-8"))


@pytest.mark.parametrize("shard", range(SHARDS))
def test_calculator_matches_excel(golden: dict[str, Any], shard: int, tmp_path: Path) -> None:
    all_cases = golden["cases"]
    assert len(all_cases) >= 1_000
    start = len(all_cases) * shard // SHARDS
    stop = len(all_cases) * (shard + 1) // SHARDS
    cases = all_cases[start:stop]

    path = tmp_path / "golden.xlsx"
    build_workbook(
        path,
        golden["inputs"],
        golden["names"],
        [c["formula"] for c in cases],
        golden["hidden_rows"],
        golden["tables"],
        start=start,
    )

    actual = calculate_cases(path, len(cases), start=start)

    wrong = [
        f"{case['formula']}: Excel {case['expected']!r}, calculator {value!r}"
        for case, value in zip(cases, actual, strict=True)
        if value is not None
        and not same(case["expected"], value, case.get("tolerance", DEFAULT_TOLERANCE))
    ]
    assert not wrong, "\n".join(wrong)
    left_out = [start + i for i, value in enumerate(actual) if value is None]
    expected_uncalculated = [i for i in golden["uncalculated"] if start <= i < stop]
    assert left_out == expected_uncalculated
    # Cells loaded on demand calculate the same.
    assert calculate_cases(path, len(cases), lazy=True, start=start) == actual
