"""Makes excel/co2-emissions.xlsx from the CSV files in data/.

    uv run --with openpyxl scripts/workbook.py

Every number on the Dashboard and Ranking sheets is a formula. Excel works them out when the file opens.
"""
import csv
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import AreaChart, BarChart, LineChart, Reference
from openpyxl.chart.data_source import NumFmt
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).parent.parent
GROUPS = ["Coal", "Oil", "Gas", "Cement", "Flaring and other"]
COLOURS = ["45509E", "D0661A", "0799B8", "A8447A", "A3ABB5"]
INK, SOFT, LINE, INPUT = "1B2430", "586474", "D5DAE0", "FFF6D6"
FIRST_CHART_YEAR = 1960


def rows(name):
    with open(ROOT / "data" / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def font(size=10, bold=False, colour=INK):
    return Font(name="Arial", size=size, bold=bold, color=colour)


def put(sheet, cell, value, form=None, style=None, align=None):
    c = sheet[cell]
    c.value = value
    c.font = style or font()
    if form:
        c.number_format = form
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    return c


def table_header(sheet, row, column, names):
    for i, name in enumerate(names):
        c = sheet.cell(row, column + i, name)
        c.font = font(9, True, SOFT)
        c.alignment = Alignment(wrap_text=True, vertical="bottom", horizontal="left" if i == 0 else "right")
        c.border = Border(bottom=Side(style="thin", color=LINE))


def tidy(chart, title, width, height):
    big = CharacterProperties(sz=1100, b=True, solidFill=INK)
    small = CharacterProperties(sz=900, b=False, solidFill=SOFT)
    chart.title = title
    for paragraph in chart.title.tx.rich.p:
        paragraph.pPr = ParagraphProperties(defRPr=big)
        paragraph.r = [RegularTextRun(rPr=big, t=run.t) for run in paragraph.r]
    chart.title.overlay = False
    chart.width, chart.height, chart.roundedCorners = width, height, False
    for axis in (chart.x_axis, chart.y_axis):
        axis.delete = False
        axis.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=small), endParaRPr=small)])
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E3E7EC", w=6350))
    if chart.legend:
        chart.legend.position, chart.legend.overlay = "b", False
    return chart


def data_sheet(book):
    """One row for each country and year. The key in column A lets the other sheets look a row up."""
    sheet = book.create_sheet("Data")
    names = {r["Code"]: r for r in rows("countries.csv")}
    co2 = defaultdict(lambda: [0.0] * len(GROUPS))
    for r in rows("emissions.csv"):
        group = r["Fuel"] if r["Fuel"] in GROUPS else "Flaring and other"
        co2[names[r["Code"]]["Country"], int(r["Year"])][GROUPS.index(group)] += float(r["Mt CO2"])
    people = {(names[r["Code"]]["Country"], int(r["Year"])): r for r in rows("country_years.csv")}
    sheet.append(["Key", "Country", "Year", *GROUPS, "CO2, Mt", "Population", "GDP"])
    for i, ((country, year), parts) in enumerate(sorted(co2.items()), start=2):
        more = people.get((country, year), {"Population": "", "GDP": ""})
        sheet.append([f"=B{i}&\"|\"&C{i}", country, year, *(round(p, 3) for p in parts), f"=SUM(D{i}:H{i})",
                      int(more["Population"]) if more["Population"] else None, int(more["GDP"]) if more["GDP"] else None])
    last = sheet.max_row
    for c in sheet[1]:
        c.font = font(10, True)
    for column, width in zip("ABCDEFGHIJK", (26, 24, 8, 11, 11, 11, 11, 17, 11, 15, 18)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes, sheet.auto_filter.ref = "D2", f"A1:K{last}"
    for name, column in {"Key": "A", "Country": "B", "Year": "C", "CO2": "I", "People": "J", "Dollars": "K"}.items():
        book.defined_names[f"d_{name}"] = DefinedName(f"d_{name}", attr_text=f"Data!${column}$2:${column}${last}")
    book.defined_names["d_Fuels"] = DefinedName("d_Fuels", attr_text=f"Data!$D$2:$H${last}")
    return [r["Country"] for r in sorted(names.values(), key=lambda r: r["Country"])], max(y for _, y in co2)


def ranking_sheet(book, countries):
    sheet = book.create_sheet("Ranking")
    put(sheet, "A1", '="All countries in "&Dashboard!$C$5', style=font(14, True))
    put(sheet, "A2", "Follows the year on the Dashboard. International transport has no place in the ranking, because it is not a country.", style=font(9, colour=SOFT))
    table_header(sheet, 4, 1, ["Country", "CO2, Mt", "Rank", "Tonnes per person", "Share of the world", "Since 2015", "Share of all CO2 since 1850"])
    first, last = 5, 4 + len(countries)
    for i, country in enumerate(countries, start=first):
        sheet.cell(i, 1, country)
        sheet.cell(i, 2, f"=SUMIFS(d_CO2,d_Country,A{i},d_Year,Dashboard!$C$5)").number_format = "#,##0.0"
        # The largest first. Countries with the same number get their places one after the other, so that no place is used twice.
        sheet.cell(i, 3, "" if country == "International transport" else
                   f'=IF(B{i}>0,COUNTIFS($B${first}:$B${last},">"&B{i},$A${first}:$A${last},"<>International transport")+COUNTIF($B${first}:B{i},B{i}),"")')
        sheet.cell(i, 4, f'=IFERROR(B{i}*1000000/INDEX(d_People,MATCH(A{i}&"|"&Dashboard!$C$5,d_Key,0)),"")').number_format = "0.0"
        sheet.cell(i, 5, f"=B{i}/SUM($B${first}:$B${last})").number_format = "0.0%"
        sheet.cell(i, 6, f'=IFERROR(IF(Dashboard!$C$5>2015,B{i}/SUMIFS(d_CO2,d_Country,A{i},d_Year,2015)-1,""),"")').number_format = "+0%;-0%;0%"
        sheet.cell(i, 7, f'=SUMIFS(d_CO2,d_Country,A{i},d_Year,"<="&Dashboard!$C$5)/SUMIFS(d_CO2,d_Year,"<="&Dashboard!$C$5)').number_format = "0.0%"
        for c in sheet[i]:
            c.font = font()
    sheet.conditional_formatting.add(f"B{first}:B{last}", DataBarRule(start_type="num", start_value=0, end_type="max", color=COLOURS[0], minLength=0, maxLength=100))
    for column, width in zip("ABCDEFG", (28, 14, 8, 12, 12, 12, 16)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes, sheet.auto_filter.ref = "B5", f"A4:G{last}"
    for name, column in {"Country": "A", "CO2": "B", "Rank": "C", "Person": "D", "Share": "E", "Change": "F", "All": "G"}.items():
        book.defined_names[f"r_{name}"] = DefinedName(f"r_{name}", attr_text=f"Ranking!${column}${first}:${column}${last}")


def dashboard(book, countries, last_year):
    sheet = book.active
    sheet.title = "Dashboard"
    sheet.sheet_view.showGridLines = False
    put(sheet, "B2", '=C4&" emitted "&TEXT(B9,"#,##0")&" million tonnes of CO2 in "&C5', style=font(16, True))
    put(sheet, "B3", "Choose a country, a year and a second country in the yellow cells. Everything else is worked out.", style=font(9, colour=SOFT))
    for row, label, value in ((4, "Country", "India"), (5, "Year", last_year), (6, "Compare with", "United States")):
        put(sheet, f"B{row}", label, style=font(10, True))
        c = put(sheet, f"C{row}", value, style=font(10, colour="0000FF"), align="left")
        c.fill = PatternFill("solid", start_color=INPUT)
        c.border = Border(*[Side(style="thin", color=LINE)] * 4)
    lists = DataValidation(type="list", formula1=f"=Lists!$A$1:$A${len(countries)}", allow_blank=False)
    year = DataValidation(type="whole", operator="between", formula1="1850", formula2=str(last_year), showErrorMessage=True,
                          errorTitle="Year", error=f"Type a year from 1850 to {last_year}.")
    sheet.add_data_validation(lists)
    sheet.add_data_validation(year)
    lists.add("C4"), lists.add("C6"), year.add("C5")

    look = lambda name: f'=IFERROR(INDEX(r_{name},MATCH($C$4,r_Country,0)),"")'
    cards = [("CO2, million tonnes", look("CO2"), "#,##0"), ("Place in the world", look("Rank"), "0"),
             ("Tonnes per person", look("Person"), "0.0"), ("Share of the world", look("Share"), "0.0%"),
             ("Since 2015", look("Change"), "+0%;-0%;0%"), ("Share of all CO2 since 1850", look("All"), "0.0%")]
    for i, (label, formula, form) in enumerate(cards):
        column = get_column_letter(2 + i)
        put(sheet, f"{column}8", label, style=font(9, colour=SOFT), align="left")
        put(sheet, f"{column}9", formula, form, font(16, True), "left")
        sheet[f"{column}9"].border = Border(bottom=Side(style="medium", color=COLOURS[0]))

    top = 50
    put(sheet, f"B{top - 2}", "The numbers behind the charts", style=font(12, True))
    table_header(sheet, top, 2, ["Year", *GROUPS, "Per person", "Per person, second country"])
    sheet[f"H{top}"], sheet[f"I{top}"] = "=C4", "=C6"
    for i, y in enumerate(range(FIRST_CHART_YEAR, last_year + 1), start=top + 1):
        put(sheet, f"B{i}", y, "0", align="left")
        for g in range(len(GROUPS)):
            put(sheet, f"{get_column_letter(3 + g)}{i}", f'=IFERROR(INDEX(d_Fuels,MATCH($C$4&"|"&$B{i},d_Key,0),{g + 1}),0)', "#,##0.0")
        for column, who in (("H", "$C$4"), ("I", "$C$6")):
            put(sheet, f"{column}{i}", f'=IFERROR(INDEX(d_CO2,MATCH({who}&"|"&$B{i},d_Key,0))*1000000/INDEX(d_People,MATCH({who}&"|"&$B{i},d_Key,0)),NA())', "0.0")
    end = top + 1 + last_year - FIRST_CHART_YEAR
    put(sheet, f"K{top - 2}", '="The ten largest in "&C5', style=font(12, True))
    table_header(sheet, top, 11, ["Country", "CO2, Mt", "Tonnes per person"])
    for place in range(1, 11):
        i = top + place
        put(sheet, f"K{i}", f"=INDEX(r_Country,MATCH({place},r_Rank,0))")
        put(sheet, f"L{i}", f"=INDEX(r_CO2,MATCH({place},r_Rank,0))", "#,##0")
        put(sheet, f"M{i}", f"=INDEX(r_Person,MATCH({place},r_Rank,0))", "0.0")

    years = Reference(sheet, min_col=2, min_row=top + 1, max_row=end)
    area = tidy(AreaChart(grouping="stacked"), "CO2 by source, million tonnes a year", 17, 9.5)
    area.add_data(Reference(sheet, min_col=3, max_col=7, min_row=top, max_row=end), titles_from_data=True)
    line = tidy(LineChart(), "Tonnes of CO2 per person", 17, 9.5)
    line.add_data(Reference(sheet, min_col=8, max_col=9, min_row=top, max_row=end), titles_from_data=True)
    for chart in (area, line):
        chart.set_categories(years)
        chart.x_axis.tickLblSkip = chart.x_axis.tickMarkSkip = 10
        chart.x_axis.numFmt = NumFmt("0", sourceLinked=False)
        chart.y_axis.numFmt = NumFmt("#,##0", sourceLinked=False)
    for series, colour in zip(area.series, COLOURS):
        series.graphicalProperties.solidFill = colour
        series.graphicalProperties.line.solidFill = "FFFFFF"
    for series, colour in zip(line.series, (COLOURS[0], COLOURS[1])):
        series.graphicalProperties.line.solidFill, series.graphicalProperties.line.width, series.smooth = colour, 28000, False
    bars = BarChart()
    bars.type, bars.gapWidth = "bar", 45
    bars.legend = None
    tidy(bars, "The ten largest, million tonnes", 34.5, 9)
    bars.add_data(Reference(sheet, min_col=12, min_row=top + 1, max_row=top + 10))
    bars.set_categories(Reference(sheet, min_col=11, min_row=top + 1, max_row=top + 10))
    bars.series[0].graphicalProperties.solidFill = COLOURS[0]
    bars.x_axis.scaling.orientation = "maxMin"
    bars.y_axis.majorGridlines, bars.y_axis.delete = None, True
    bars.dataLabels = DataLabelList(showVal=True, showSerName=False, showCatName=False, showLegendKey=False)
    sheet.add_chart(area, "B11")
    sheet.add_chart(line, "F11")
    sheet.add_chart(bars, "B30")
    for column, width in zip("ABCDEFGHIJKLM", (2, 20, 20, 20, 20, 20, 20, 14, 16, 3, 22, 12, 12)):
        sheet.column_dimensions[column].width = width
    sheet.row_dimensions[8].height, sheet.row_dimensions[9].height, sheet.row_dimensions[top].height = 15, 26, 26


def notes(book):
    sheet = book.create_sheet("Notes")
    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["B"].width = 100
    lines = [
        ("What is counted", "CO2 from coal, oil, gas, cement, flaring and a few other industries, in million tonnes (Mt), in the country where it was made."),
        ("What is not", "Farming, forest loss and other gases such as methane."),
        ("International transport", "Ships and planes between countries. They are in the world total, but not in the ranking."),
        ("Since 2015", "The chosen year against 2015, the year of the Paris Agreement. Empty for years up to 2015."),
        ("Since 1850", "Every year from 1850 to the chosen year, added up."),
        ("Data sheet", "One row for each country and year. Column A joins the country and the year, so that INDEX and MATCH can find a row."),
        ("Source", "Our World in Data, CO2 and greenhouse gas emissions dataset (CC BY 4.0), https://ourworldindata.org/datasets/emissions/owid-co2"),
        ("", "It is based on the Global Carbon Budget 2026 of the Global Carbon Project."),
        ("Made by", "Amit Kumar Verma, https://github.com/kramit1116/co2-emissions-power-bi"),
    ]
    for i, (label, text) in enumerate(lines, start=1):
        put(sheet, f"A{i}", label, style=font(10, True), align="left")
        put(sheet, f"B{i}", text, align="left")


def main():
    book = Workbook()
    countries, last_year = data_sheet(book)
    ranking_sheet(book, countries)
    dashboard(book, countries, last_year)
    notes(book)
    lists = book.create_sheet("Lists")
    for country in countries:
        lists.append([country])
    lists.sheet_state = "hidden"
    book.move_sheet("Data", offset=3)
    (ROOT / "excel").mkdir(exist_ok=True)
    book.save(ROOT / "excel" / "co2-emissions.xlsx")
    print("excel/co2-emissions.xlsx saved")


if __name__ == "__main__":
    main()
