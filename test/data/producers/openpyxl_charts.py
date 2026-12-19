import sys; from openpyxl import Workbook; from openpyxl.chart import *; 
wb=Workbook(); ws=wb.active; ws.title="D"
for r in [["k","v","w"],["a",1,30],["b",2,10],["c",5,20]]: ws.append(r)
def bar(t): c=BarChart(); c.type=t; c.add_data(Reference(ws,min_col=2,min_row=1,max_row=4),titles_from_data=True); c.set_categories(Reference(ws,min_col=1,min_row=2,max_row=4)); return c
s=ScatterChart(); s.series.append(Series(Reference(ws,min_col=3,min_row=2,max_row=4),Reference(ws,min_col=2,min_row=2,max_row=4),title="s"))
l=LineChart(); l.add_data(Reference(ws,min_col=2,min_row=1,max_row=4),titles_from_data=True)
for i,c in enumerate([bar("col"),bar("bar"),s,l]):
    for a in (c.x_axis,c.y_axis): a.delete=False
    ws.add_chart(c,"E%d"%(1+16*i))
wb.save(sys.argv[1])
