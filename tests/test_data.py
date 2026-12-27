from collections import Counter

from expected import CO2, NAMES, PEOPLE, rows


def test_countries_add_up_to_the_world():
    for r in rows("world.csv"):
        total = sum(v for (_, y), v in CO2.items() if y == int(r["Year"]))
        assert abs(total - float(r["Mt CO2"])) < max(12, 0.0003 * total), r["Year"]


def test_no_row_is_there_twice():
    for name, key in (("emissions.csv", ("Code", "Year", "Fuel")), ("country_years.csv", ("Code", "Year")), ("countries.csv", ("Code",))):
        assert max(Counter(tuple(r[k] for k in key) for r in rows(name)).values()) == 1, name


def test_every_code_has_a_country():
    assert {code for code, _ in CO2} == set(NAMES)
    assert {code for code, _ in PEOPLE} <= set(NAMES)
    assert all(r["Continent"] for r in rows("countries.csv"))


def test_groups_of_countries_are_left_out():
    assert not {"World", "Asia", "OECD (GCP)", "European Union (27)"} & set(NAMES.values())
