# Makes producer_xlsxwriter.xlsx. See README.md.
import datetime as dt
import sys

import xlsxwriter

out, picture = sys.argv[1:3]
wb = xlsxwriter.Workbook(out)
wb.set_properties({"created": dt.datetime(2024, 1, 1)})
f = lambda **k: wb.add_format(k)
s = wb.add_worksheet("Data")
head = f(font_name="Arial", font_size=14, bold=True, font_color="#FF0000", bottom=1, bottom_color="#0000FF", align="center")
s.set_row(0, 30)
s.set_column("A:A", 20)
s.write_row("A1", ["Kind", "Value"], head)
for i, k in enumerate(["text", "unicode", "spaces", "newline", "markup", "rich", "integer", "float", "large", "negative",
                       "true", "false", "date", "datetime", "time", "error", "percent", "blank"]):
    s.write(i + 1, 0, k)
s.write_string("B2", "plain")
s.write_string("B3", "Ünïcödé 日本語 😀")
s.write_string("B4", "  both ends  ")
s.write_string("B5", "two\nlines")
s.write_string("B6", 'a < b & "c"')
s.write_rich_string("B7", f(bold=True), "bold", " and plain")
for c, v in (("B8", 42), ("B9", 3.14159), ("B10", 1.5e300), ("B11", -7)):
    s.write_number(c, v)
s.write_boolean("B12", True)
s.write_boolean("B13", False)
s.write_datetime("B14", dt.date(2024, 2, 29), f(num_format="yyyy-mm-dd"))
s.write_datetime("B15", dt.datetime(2024, 2, 29, 13, 45, 30), f(num_format="yyyy-mm-dd hh:mm:ss"))
s.write_datetime("B16", dt.time(13, 45, 30), f(num_format="hh:mm:ss"))
s.write_formula("B17", "=NA()", None, "#N/A")   # XlsxWriter can't write an error as a constant
s.write_number("B18", 0.25, f(num_format="0.0%"))
s.write_blank("B19", None, f(bg_color="#FFFF00"))
s.write_string("D1", "Formulas")
s.write_formula("D2", "=B8*2", None, 84)
s.write_formula("D3", "=B8*3")                  # without a result XlsxWriter saves 0
s.write_formula("D4", '="x"&"y"', None, "xy")
s.write_formula("D5", "=B8>1", None, True)
s.write_formula("D6", "=NA()", None, "#N/A")
for i in (1, 2, 3):
    s.write_number(5 + i, 4, i)
    s.write_formula(5 + i, 3, f"=E{6 + i}*10", None, 10 * i)
s.write_array_formula("D10:D10", "{=SUM(E7:E9*E7:E9)}", None, 14)
s.write_array_formula("D11:D13", "{=E7:E9*2}", None, 2)
s.write_number("D12", 4)
s.write_number("D13", 6)
s.write_dynamic_array_formula("G2:G4", "=SORT(E7:E9,,-1)", None, 3)   # only XlsxWriter writes these
s.write_number("G3", 2)
s.write_number("G4", 1)

o = wb.add_worksheet("Objects")
o.add_table("A1:C4", {"name": "Sales", "style": "Table Style Medium 2",
                      "columns": [{"header": h} for h in ("Region", "Units", "Price")],
                      "data": [["North", 3, 1.5], ["South", 6, 2.5], ["East", 9, 3.5]]})
o.merge_range("E1:G2", "Merged")
o.conditional_format("B2:B4", {"type": "cell", "criteria": ">", "value": 5, "format": f(bg_color="#FFC7CE")})
o.conditional_format("C2:C4", {"type": "2_color_scale", "min_color": "#FFFFFF", "max_color": "#63BE7B"})
o.data_validation("E4", {"validate": "list", "source": ["Yes", "No"]})
o.write_string("E5", "noted")
o.write_comment("E5", "A note", {"author": "Tester"})
o.write_url("E6", "https://example.com/?a=1&b=2", string="web")
o.write_url("E7", "internal:Data!A1", string="inside")
wb.define_name("Rate", "=Data!$B$18")
o.insert_image("E9", picture)
c = wb.add_chart({"type": "column"})
c.add_series({"name": "=Objects!$B$1", "categories": "=Objects!$A$2:$A$4", "values": "=Objects!$B$2:$B$4"})
c.set_title({"name": "Units"})
o.insert_chart("I2", c)
o.freeze_panes(1, 0)

m = wb.add_worksheet("It's & more")
m.write_formula("A1", "=Data!B8", None, 42)
m.write_formula("A2", "=SUM(Objects!B2:B4)", None, 18)
wb.close()
