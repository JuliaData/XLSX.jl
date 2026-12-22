# Makes producer_libreoffice.xlsx. Run with LibreOffice's own Python: see README.md.
import datetime as dt
import sys
import time

import uno
from com.sun.star.awt import Point, Size
from com.sun.star.awt.FontWeight import BOLD
from com.sun.star.beans import PropertyValue
from com.sun.star.sheet.ConditionOperator import GREATER
from com.sun.star.sheet.ValidationType import LIST
from com.sun.star.table import BorderLine2
from com.sun.star.table.CellHoriJustify import CENTER
from com.sun.star.table import CellAddress

out, picture = (uno.systemPathToFileUrl(a) for a in sys.argv[1:3])
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = resolver.resolve("uno:socket,host=127.0.0.1,port=2002;urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(1)
desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
pv = lambda n, v: PropertyValue(Name=n, Value=v)
doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, ())
sheets = doc.Sheets
s = sheets.getByIndex(0)
s.Name = "Data"
sheets.insertNewByName("Objects", 1)
sheets.insertNewByName("It's & more", 2)
cell = lambda sh, ref: sh.getCellRangeByName(ref)
en = uno.createUnoStruct("com.sun.star.lang.Locale", "en", "US", "")


def number_format(code):
    k = doc.NumberFormats.queryKey(code, en, False)
    return k if k != -1 else doc.NumberFormats.addNew(code, en)


def put(sh, ref, v):
    if isinstance(v, str):
        cell(sh, ref).String = v
    else:
        cell(sh, ref).Value = v


serial = lambda d: (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400
rows = [("Kind", "Value"), ("text", "plain"), ("unicode", "Ünïcödé 日本語 😀"), ("spaces", "  both ends  "),
        ("newline", "two\nlines"), ("markup", 'a < b & "c"'), ("rich", "bold and plain"), ("integer", 42), ("float", 3.14159),
        ("large", 1.5e300), ("negative", -7), ("true", None), ("false", None), ("date", serial(dt.datetime(2024, 2, 29))),
        ("datetime", serial(dt.datetime(2024, 2, 29, 13, 45, 30))), ("time", (13 * 3600 + 45 * 60 + 30) / 86400), ("error", None),
        ("percent", 0.25), ("blank", None)]
for i, (k, v) in enumerate(rows, 1):
    put(s, f"A{i}", k)
    if v is not None:
        put(s, f"B{i}", v)
cur = cell(s, "B7").createTextCursor()
cur.gotoStart(False)
cur.goRight(4, True)
cur.CharWeight = BOLD
for ref, v in (("B12", 1), ("B13", 0)):
    cell(s, ref).Value = v
    cell(s, ref).NumberFormat = number_format("BOOLEAN")
cell(s, "B17").Formula = "=NA()"            # Calc has no error constants
for ref, code in (("B14", "YYYY-MM-DD"), ("B15", "YYYY-MM-DD HH:MM:SS"), ("B16", "HH:MM:SS"), ("B18", "0.0%")):
    cell(s, ref).NumberFormat = number_format(code)
cell(s, "B19").CellBackColor = 0xFFFF00
h = cell(s, "A1:B1")
h.CharFontName, h.CharHeight, h.CharWeight, h.CharColor, h.HoriJustify = "Arial", 14, BOLD, 0xFF0000, CENTER
h.BottomBorder = BorderLine2(Color=0x0000FF, OuterLineWidth=26, LineWidth=26)
s.Columns.getByIndex(0).Width = 4000
s.Rows.getByIndex(0).Height = 1058           # 30 points

put(s, "D1", "Formulas")
for ref, f in (("D2", "=B8*2"), ("D3", "=B8*3"), ("D4", '="x"&"y"'), ("D5", "=B8>1"), ("D6", "=NA()")):
    cell(s, ref).Formula = f                # Calc always saves a result
for i in (1, 2, 3):
    put(s, f"E{6 + i}", i)
    cell(s, f"D{6 + i}").Formula = f"=E{6 + i}*10"
cell(s, "D10:D10").ArrayFormula = "=SUM(E7:E9*E7:E9)"
cell(s, "D11:D13").ArrayFormula = "=E7:E9*2"

o = sheets.getByIndex(1)
for r, row in enumerate([("Region", "Units", "Price"), ("North", 3, 1.5), ("South", 6, 2.5), ("East", 9, 3.5)], 1):
    for c, v in zip("ABC", row):
        put(o, f"{c}{r}", v)
doc.DatabaseRanges.addNewByName("Sales", cell(o, "A1:C4").RangeAddress)
doc.DatabaseRanges.getByName("Sales").AutoFilter = True
put(o, "E1", "Merged")
cell(o, "E1:G2").merge(True)
styles = doc.StyleFamilies.getByName("CellStyles")
pink = doc.createInstance("com.sun.star.style.CellStyle")
styles.insertByName("Pink", pink)
pink.CellBackColor = 0xFFC7CE
cf = cell(o, "B2:B4").ConditionalFormat
cf.addNew((pv("Operator", GREATER), pv("Formula1", "5"), pv("StyleName", "Pink")))
cell(o, "B2:B4").ConditionalFormat = cf
v = cell(o, "E4").Validation
v.Type = LIST
v.setFormula1('"Yes";"No"')
cell(o, "E4").Validation = v
put(o, "E5", "noted")
o.Annotations.insertNew(CellAddress(1, 4, 4), "A note")


def link(ref, text, url):
    f = doc.createInstance("com.sun.star.text.TextField.URL")
    f.Representation, f.URL = text, url
    c = cell(o, ref)
    c.insertTextContent(c.createTextCursor(), f, False)


link("E6", "web", "https://example.com/?a=1&b=2")
link("E7", "inside", "#Data.A1")
doc.NamedRanges.addNewByName("Rate", "$Data.$B$18", CellAddress(0, 0, 0), 0)
provider = ctx.ServiceManager.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
img = doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
img.Graphic = provider.queryGraphic((pv("URL", picture),))
o.DrawPage.add(img)
img.Size = Size(1600, 1060)
p = cell(o, "E9").Position
img.Position = Point(p.X, p.Y)
box = uno.createUnoStruct("com.sun.star.awt.Rectangle", cell(o, "I2").Position.X, 500, 9000, 6000)
o.Charts.addNewByName("Units", box, (cell(o, "A1:B4").RangeAddress,), True, True)
view = doc.CurrentController
view.setActiveSheet(o)
view.freezeAtPosition(0, 1)

m = sheets.getByIndex(2)
cell(m, "A1").Formula = "=$Data.B8"
cell(m, "A2").Formula = "=SUM($Objects.B2:B4)"
doc.calculateAll()
doc.storeToURL(out, (pv("FilterName", "Calc MS Excel 2007 XML"),))
doc.close(True)
desktop.terminate()
