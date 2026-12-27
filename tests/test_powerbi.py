"""Compares the numbers that Power BI Desktop gave (scripts/desktop.ps1 saves them) with plain Python."""
import json
import os
from pathlib import Path

import pytest
from expected import largest, numbers

FILE = Path(os.environ.get("DAX_JSON", "out/dax.json"))
pytestmark = pytest.mark.skipif(not FILE.exists(), reason="needs Power BI Desktop, see .github/workflows/desktop.yml")


@pytest.fixture(scope="module")
def model():
    return json.loads(FILE.read_text(encoding="utf-8-sig"))


def test_measures(model):
    for choice in model["choices"]:
        for name, right in numbers(choice["country"], choice["year"]).items():
            assert choice["values"][name] == (pytest.approx(right, rel=1e-6) if right is not None else None), (choice["country"], choice["year"], name)


def test_no_measure_ends_in_an_error(model):
    assert not [v for c in model["choices"] for v in c["values"].values() if str(v).startswith("ERROR")]


def test_ranking(model):
    assert model["largest"] == largest(2025)
    assert model["world"]["Countries that emit half"] == 3
