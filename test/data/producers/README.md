# Test files made by other programs

The scripts here make the `producer_*.xlsx` files in the folder above, which
`test/test_files/files/other-programs.jl` reads and edits. Each workbook has the same
content, as far as its program allows. The tests don't run the scripts: they are kept so
that the files can be made again.

| File | Made by | Script | Differences |
|---|---|---|---|
| `producer_openpyxl.xlsx` | openpyxl 3.1.5, Python 3.14, without lxml | `openpyxl_file.py` | No formula has a saved result. |
| `producer_xlsxwriter.xlsx` | XlsxWriter 3.3.7, Python 3.14 | `xlsxwriter_file.py` | Also has a spilling formula. A formula with no result given is saved with 0. |
| `producer_exceljs.xlsx` | ExcelJS 4.4.0, Node.js 26.15.1 | `exceljs_file.js` | No chart. The note is on the third sheet: Excel can't open an ExcelJS file with a note and a table on one sheet. |
| `producer_poi.xlsx` | Apache POI 6.0.1, Java 21 | `PoiFile.java` | |
| `producer_libreoffice.xlsx` | LibreOffice 26.8.3.1 | `libreoffice_file.py` | No color scale. |

`charts_openpyxl.xlsx` is separate: column, bar, scatter and line charts whose axes
openpyxl all records as being on the left, for `charts/settings.jl`. It was made by
openpyxl 3.1.5 with `python openpyxl_charts.py charts_openpyxl.xlsx`.

Each script takes the file to write and the picture to put in it:

```
python openpyxl_file.py producer_openpyxl.xlsx picture.png       # needs openpyxl and Pillow
python xlsxwriter_file.py producer_xlsxwriter.xlsx picture.png   # needs XlsxWriter
node exceljs_file.js producer_exceljs.xlsx picture.png           # needs exceljs
java -cp "jars/*" PoiFile.java producer_poi.xlsx picture.png     # needs poi-ooxml and its dependencies
```

Leave lxml out when running the openpyxl script: openpyxl then names some XML
prefixes differently (`ns0:`), which one of the tests relies on.

For LibreOffice, start it listening for the script, with a new profile so that your name
isn't saved in the file, and run the script with the Python that comes with LibreOffice:

```
soffice -env:UserInstallation=file:///tmp/profile --headless --accept="socket,host=127.0.0.1,port=2002;urp;"
/path/to/libreoffice/program/python libreoffice_file.py /full/path/producer_libreoffice.xlsx /full/path/picture.png
```
