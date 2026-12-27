"""The numbers of the report, worked out from the CSV files in plain Python. The tests compare Excel and Power BI with these."""
import csv
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).parent.parent
TRANSPORT = "INT"


def rows(name):
    with open(ROOT / "data" / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


NAMES = {r["Code"]: r["Country"] for r in rows("countries.csv")}
CODES = {name: code for code, name in NAMES.items()}
CO2, COAL, PEOPLE = defaultdict(float), defaultdict(float), {}
for r in rows("emissions.csv"):
    CO2[r["Code"], int(r["Year"])] += float(r["Mt CO2"])
    if r["Fuel"] == "Coal":
        COAL[r["Code"], int(r["Year"])] += float(r["Mt CO2"])
for r in rows("country_years.csv"):
    if r["Population"]:
        PEOPLE[r["Code"], int(r["Year"])] = int(r["Population"])


def numbers(country, year):
    code = CODES[country]
    own = CO2.get((code, year), 0)
    world = sum(v for (_, y), v in CO2.items() if y == year)
    before = CO2.get((code, 2015), 0)
    return {
        "CO2 (Mt)": own,
        "Rank": 1 + sum(v > own for (c, y), v in CO2.items() if y == year and c != TRANSPORT),
        "CO2 per person (t)": own * 1e6 / PEOPLE[code, year],
        "Share of world CO2": own / world,
        "Change since 2015": own / before - 1 if year > 2015 else None,
        "Share of all CO2 since 1850": sum(v for (c, y), v in CO2.items() if c == code and y <= year) / sum(v for (_, y), v in CO2.items() if y <= year),
        "Coal share": COAL.get((code, year), 0) / own,
    }


def largest(year, count=10):
    order = sorted(((v, NAMES[c]) for (c, y), v in CO2.items() if y == year and c != TRANSPORT), reverse=True)
    return [name for _, name in order[:count]]
