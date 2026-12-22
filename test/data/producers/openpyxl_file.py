# Makes producer_openpyxl.xlsx. See README.md.
import datetime as dt
import sys

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableStyleInfo

out, picture = sys.argv[1:3]
wb = Workbook()
wb.properties.created = wb.properties.modified = dt.datetime(2024, 1, 1)
s = wb.active
s.title = "Data"
rows = [
    ("Kind", "Value"),
    ("text", "plain"),
    ("unicode", "Ünïcödé 日本語 😀"),
    ("spaces", "  both ends  "),
    ("newline", "two\nlines"),
    ("markup", 'a < b & "c"'),
    ("rich", CellRichText(TextBlock(InlineFont(b=True), "bold"), " and plain")),
    ("integer", 42),
    ("float", 3.14159),
    ("large", 1.5e300),
    ("negative", -7),
    ("true", True),
    ("false", False),
    ("date", dt.date(2024, 2, 29)),
    ("datetime", dt.datetime(2024, 2, 29, 13, 45, 30)),
    ("time", dt.time(13, 45, 30)),
    ("error", "#N/A"),
    ("percent", 0.25),
    ("blank", None),
]
for row in rows:
    s.append(row)
s["B14"].number_format = "yyyy-mm-dd"
s["B15"].number_format = "yyyy-mm-dd hh:mm:ss"
s["B16"].number_format = "hh:mm:ss"
s["B18"].number_format = "0.0%"
s["B19"].fill = PatternFill("solid", fgColor="FFFFFF00")
for c in ("A1", "B1"):
    s[c].font = Font(name="Arial", size=14, bold=True, color="FFFF0000")
    s[c].border = Border(bottom=Side(style="thin", color="FF0000FF"))
    s[c].alignment = Alignment(horizontal="center")
s["D1"] = "Formulas"
s["D2"] = "=B8*2"                     # openpyxl never saves a result
s["D3"] = "=B8*3"
s["D4"] = '="x"&"y"'
s["D5"] = "=B8>1"
s["D6"] = "=NA()"
for i in (1, 2, 3):
    s[f"E{6 + i}"] = i
    s[f"D{6 + i}"] = f"=E{6 + i}*10"
s["D10"] = ArrayFormula("D10", "=SUM(E7:E9*E7:E9)")
s["D11"] = ArrayFormula("D11:D13", "=E7:E9*2")
s.column_dimensions["A"].width = 20
s.row_dimensions[1].height = 30

o = wb.create_sheet("Objects")
for row in [("Region", "Units", "Price"), ("North", 3, 1.5), ("South", 6, 2.5), ("East", 9, 3.5)]:
    o.append(row)
t = Table(displayName="Sales", ref="A1:C4")
t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
o.add_table(t)
o["E1"] = "Merged"
o.merge_cells("E1:G2")
o.conditional_formatting.add("B2:B4", CellIsRule(operator="greaterThan", formula=["5"], fill=PatternFill(bgColor="FFFFC7CE")))
o.conditional_formatting.add("C2:C4", ColorScaleRule(start_type="min", start_color="FFFFFFFF", end_type="max", end_color="FF63BE7B"))
dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
o.add_data_validation(dv)
dv.add("E4")
o["E5"] = "noted"
o["E5"].comment = Comment("A note", "Tester")
o["E6"] = "web"
o["E6"].hyperlink = "https://example.com/?a=1&b=2"
o["E7"] = "inside"
o["E7"].hyperlink = Hyperlink(ref="E7", location="Data!A1")
wb.defined_names["Rate"] = DefinedName("Rate", attr_text="Data!$B$18")
o.add_image(Image(picture), "E9")
c = BarChart()
c.title = "Units"
c.add_data(Reference(o, min_col=2, min_row=1, max_row=4), titles_from_data=True)
c.set_categories(Reference(o, min_col=1, min_row=2, max_row=4))
o.add_chart(c, "I2")
o.freeze_panes = "A2"

m = wb.create_sheet("It's & more")
m["A1"] = "=Data!B8"
m["A2"] = "=SUM(Objects!B2:B4)"
wb.save(out)
