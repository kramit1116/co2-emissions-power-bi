# How the measures work

The model is a star. Two fact tables (`Emissions`: one row for each country, year and fuel; `Country year`: people and GDP) hang on three small tables that the slicers and charts use: `Country`, `Year` and `Fuel`. All measures are in the two fact tables, and columns that nobody should drag into a chart are hidden.

**CO2 (Mt)** is `SUM ( Emissions[Mt CO2] )`. Every other CO2 measure starts from it, so the sum is written in one place only.

**CO2 per person (t)** takes the last selected year, `MAX ( 'Year'[Year] )`, and uses that one year for both the tonnes and the people. Without this, choosing ten years would add up ten years of CO2 and ten years of people.

**Share of world CO2** divides by the same measure with `REMOVEFILTERS ( Country )`. The filter on the country goes away, the filter on the year stays.

**CO2 since 1850 (Gt)** replaces the filter on the year with `'Year'[Year] <= ThisYear`, a running total. `ThisYear` is a variable: it is read before the filter changes.

**Rank** uses `RANKX` over all countries. `ALL ( Country )` is needed, because in a table row the filter leaves only one country, and every country would be number 1. International transport is taken out first.

**Countries that emit half** gives each country the sum of all countries that are larger than it. A country counts if that sum is still below half of the world. In 2025 the answer is 3: China, the United States and India.

**Change since 2015** is empty up to 2015. `IF` without a third argument gives `BLANK ()`, and Power BI leaves blanks out of tables and charts.

**GDP per person** ends in 2022, because the source does. The measure is meant for one country. For the whole world it would be too low: some countries have people but no GDP in the source.

## Why the year slicer does not touch every chart

The lines and areas over time ignore the year slicer ("Edit interactions" in Power BI). With the filter on, they would shrink to a single point. The income chart always shows 2022, the last year with GDP.

## How they are checked

`tests/expected.py` works the same numbers out from the CSV files in plain Python. The tests compare the Excel file and the Power BI model with it.

The first run in Power BI Desktop found a mistake that no other check had seen: three variables were called `Before`, `This` and `Name`. DAX does not accept these words as names, so the measures failed. They are now `In2015`, `OwnCO2` and `CountryName`.
