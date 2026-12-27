"""Makes the CSV files in data/ from the CO2 dataset of Our World in Data.

    python scripts/prepare.py            # downloads the source files
    python scripts/prepare.py FOLDER     # uses owid_co2.csv and continents.csv from FOLDER
"""
import csv
import io
import sys
import urllib.request
from pathlib import Path

DATA = Path(__file__).parent.parent / "data"
SOURCES = {
    "owid_co2.csv": "https://catalog.ourworldindata.org/emissions/owid_co2/owid_co2.csv",
    "continents.csv": "https://ourworldindata.org/grapher/continents-according-to-our-world-in-data.csv?v=1&csvType=full",
}
FUELS = {"Coal": "coal_co2", "Oil": "oil_co2", "Gas": "gas_co2", "Cement": "cement_co2",
         "Flaring": "flaring_co2", "Other industry": "other_industry_co2"}
FIRST_YEAR = 1850
TRANSPORT = ("International aviation", "International shipping")


def read(name):
    if len(sys.argv) > 1:
        text = (Path(sys.argv[1]) / name).read_text(encoding="utf-8")
    else:
        request = urllib.request.Request(SOURCES[name], headers={"User-Agent": "Mozilla/5.0"})
        text = urllib.request.urlopen(request, timeout=300).read().decode("utf-8")
    return list(csv.DictReader(io.StringIO(text)))


def country(row):
    """(code, name) of a country, or None for a group of countries such as "Asia" or "OECD"."""
    if row["country"] in TRANSPORT:
        return "INT", "International transport"
    if row["country"] == "Kosovo":
        return "XKX", "Kosovo"
    return (row["iso_code"], row["country"]) if len(row["iso_code"]) == 3 else None


def write(name, header, rows):
    with open(DATA / name, "w", newline="", encoding="utf-8") as f:
        out = csv.writer(f, lineterminator="\n")
        out.writerow(header)
        out.writerows(rows)
    print(name, len(rows), "rows")


def main():
    region = {r["Code"]: r["World region according to OWID"] for r in read("continents.csv")}
    region |= {"XKX": "Europe", "ATA": "Antarctica", "INT": "International transport"}
    names, co2, years, world = {}, {}, {}, []
    for r in read("owid_co2.csv"):
        year = int(r["year"])
        if year < FIRST_YEAR:
            continue
        if r["country"] == "World":
            world.append((year, round(float(r["co2"]), 3), r["population"]))
        if not (who := country(r)):
            continue
        code, name = who
        for fuel, column in FUELS.items():
            if float(r[column] or 0):
                key = code, year, fuel
                co2[key] = co2.get(key, 0) + float(r[column])
        if code != "INT" and (r["population"] or r["gdp"]):
            years[code, year] = (r["population"], round(float(r["gdp"])) if r["gdp"] else "")
        names[code] = name
    co2 = {key: tonnes for key, value in co2.items() if (tonnes := round(value, 3))}
    used = {code for code, *_ in co2}  # leaves out places without any emissions
    DATA.mkdir(exist_ok=True)
    write("countries.csv", ["Code", "Country", "Continent"], sorted((c, names[c], region[c]) for c in used))
    write("emissions.csv", ["Code", "Year", "Fuel", "Mt CO2"], [(*k, v) for k, v in sorted(co2.items())])
    write("country_years.csv", ["Code", "Year", "Population", "GDP"], [(*k, *v) for k, v in sorted(years.items()) if k[0] in used])
    write("world.csv", ["Year", "Mt CO2", "Population"], sorted(world))


if __name__ == "__main__":
    main()
