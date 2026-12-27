"""Chooses countries and years in the Excel file, lets LibreOffice calculate it, and compares every number."""
import subprocess
from concurrent.futures import ThreadPoolExecutor

import openpyxl
import pytest
from expected import ROOT, largest, numbers

FILE = ROOT / "excel" / "co2-emissions.xlsx"
CHOICES = [("India", 2025), ("Germany", 1995), ("United States", 1900), ("Kosovo", 2020)]
CELLS = {"B9": "CO2 (Mt)", "C9": "Rank", "D9": "CO2 per person (t)", "E9": "Share of world CO2", "F9": "Change since 2015", "G9": "Share of all CO2 since 1850"}


def calculate(folder, country, year):
    folder.mkdir()
    book = openpyxl.load_workbook(FILE)
    book["Dashboard"]["C4"], book["Dashboard"]["C5"] = country, year
    book.save(folder / "in.xlsx")
    subprocess.run(["soffice", f"-env:UserInstallation=file://{folder}/profile", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                    "--outdir", folder / "out", folder / "in.xlsx"], check=True, capture_output=True, timeout=110)
    return openpyxl.load_workbook(folder / "out" / "in.xlsx", data_only=True)


@pytest.fixture(scope="module")
def books(tmp_path_factory):
    folder = tmp_path_factory.mktemp("books")
    with ThreadPoolExecutor(2) as pool:
        return dict(zip(CHOICES, pool.map(lambda c: calculate(folder / f"{c[0]}{c[1]}".replace(" ", ""), *c), CHOICES)))


@pytest.mark.parametrize("choice", CHOICES)
def test_dashboard(books, choice):
    sheet, right = books[choice]["Dashboard"], numbers(*choice)
    for cell, name in CELLS.items():
        assert sheet[cell].value == (pytest.approx(right[name], rel=1e-6) if right[name] is not None else None), name
    assert [sheet[f"K{i}"].value for i in range(51, 61)] == largest(choice[1])


def test_no_formula_ends_in_an_error(books):
    for choice, book in books.items():
        for sheet in book:
            for row in sheet.iter_rows():
                for c in row:
                    # The chart lines leave a gap where a country has no number, and #N/A is how a chart in Excel skips a point.
                    assert c.data_type != "e" or (sheet.title == "Dashboard" and c.column_letter in "HI" and c.value == "#N/A"), (choice, sheet.title, c.coordinate, c.value)
