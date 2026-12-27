# CO2 emissions: a Power BI report and an Excel dashboard

Who makes the CO2 of the world, who made it in the past, and how much is it per person? A Power BI report with four pages and an Excel file with one dashboard answer this for 220 countries, from 1850 to 2025.

![First page of the report: the CO2 of the world by source since 1950, and the ten largest emitters of 2025](docs/pictures/world.png)

What the numbers say:

- Three countries make half of the CO2 of the world: China, the United States and India.
- The United States has 4% of the people and made 23% of all CO2 since 1850. India has 18% of the people and made 4%.
- India emits 44% more than in 2015. Per person that is 2.2 tonnes a year. The world average is 4.7.

## Open it

**Power BI** (Windows, free): install [Power BI Desktop](https://www.microsoft.com/power-platform/products/power-bi/desktop), download this repository and open `report/CO2 emissions.pbip`. Press **Refresh**. The report reads its data from this repository, so when Power BI asks how to sign in, leave it on "Anonymous" and press **Connect**.

**Excel**: open `excel/co2-emissions.xlsx`. Choose a country, a year and a second country in the yellow cells.

## What is in the report

| Page | What it shows |
|---|---|
| World | CO2 by source since 1950, and the ten largest emitters of the chosen year |
| Who emits | Share of the people against share of the CO2, income against CO2 per person, and a table of all countries |
| One country | Any country: its sources, its tonnes per person against the world, and its growth since 1990 |
| About the numbers | What is counted, what is not, and where the data comes from |

![Who emits: people and CO2 of the five largest emitters, income against CO2 per person, and a table of all countries](docs/pictures/who-emits.png)

![One country: India, with its sources of CO2, its tonnes per person against the world, and its growth since 1990](docs/pictures/one-country.png)

The model is a star schema with 27 DAX measures, five of which write the headlines. [How the measures work](docs/measures.md) explains the harder ones.

The Excel dashboard uses `SUMIFS`, `COUNTIFS`, `INDEX` and `MATCH` on one data sheet of 22,646 rows. No macros, and no numbers typed in by hand.

## Files

```
data/      four CSV files, made by scripts/prepare.py
report/    the Power BI project as text files (TMDL and PBIR), so changes show up in git
excel/     the workbook, made by scripts/workbook.py
tests/     checks of the data, the Excel file and the Power BI model
```

To get newer data and build the workbook again:

```
python scripts/prepare.py
uv run --with openpyxl scripts/workbook.py
```

To run the tests (LibreOffice has to be installed, it calculates the workbook):

```
uv run --with openpyxl --with pytest pytest tests
```

The Power BI side is tested on GitHub. A Windows machine installs Power BI Desktop, opens the report, loads the data and asks the model for every measure. The main ones are compared with the same sums in plain Python, for five choices of country and year. The pictures above come from that run. The Excel file is calculated with LibreOffice there, not with Excel itself.

## What to know about the numbers

They count CO2 from fossil fuels and industry in the country where it was made. Farming, forest loss, other gases and imported goods are not in them. Ships and planes between countries are in the world total, but belong to no country.

## Data

[CO2 and greenhouse gas emissions](https://ourworldindata.org/datasets/emissions/owid-co2) by Our World in Data, CC BY 4.0. It is based on the [Global Carbon Budget](https://globalcarbonbudget.org/) 2026. GDP is from the Maddison Project Database 2023. I kept only countries, joined aviation and shipping into "International transport", and rounded to 1,000 tonnes.

The code is under the [MIT licence](LICENSE).
