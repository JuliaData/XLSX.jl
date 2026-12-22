// Makes producer_exceljs.xlsx. See README.md.
const ExcelJS = require("exceljs");
const [out, picture] = process.argv.slice(2);
const utc = (...a) => new Date(Date.UTC(...a));
const wb = new ExcelJS.Workbook();
wb.creator = "ExcelJS";
wb.created = wb.modified = utc(2024, 0, 1);
const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
const s = wb.addWorksheet("Data");
s.addRows([
  ["Kind", "Value"],
  ["text", "plain"],
  ["unicode", "Ünïcödé 日本語 😀"],
  ["spaces", "  both ends  "],
  ["newline", "two\nlines"],
  ["markup", 'a < b & "c"'],
  ["rich", { richText: [{ font: { bold: true }, text: "bold" }, { text: " and plain" }] }],
  ["integer", 42],
  ["float", 3.14159],
  ["large", 1.5e300],
  ["negative", -7],
  ["true", true],
  ["false", false],
  ["date", utc(2024, 1, 29)],
  ["datetime", utc(2024, 1, 29, 13, 45, 30)],
  ["time", utc(1899, 11, 30, 13, 45, 30)],
  ["error", { error: "#N/A" }],
  ["percent", 0.25],
  ["blank"],
]);
s.getCell("B14").numFmt = "yyyy-mm-dd";
s.getCell("B15").numFmt = "yyyy-mm-dd hh:mm:ss";
s.getCell("B16").numFmt = "hh:mm:ss";
s.getCell("B18").numFmt = "0.0%";
s.getCell("B19").fill = fill("FFFFFF00");
for (const c of ["A1", "B1"]) {
  s.getCell(c).font = { name: "Arial", size: 14, bold: true, color: { argb: "FFFF0000" } };
  s.getCell(c).border = { bottom: { style: "thin", color: { argb: "FF0000FF" } } };
  s.getCell(c).alignment = { horizontal: "center" };
}
s.getColumn(1).width = 20;
s.getRow(1).height = 30;
s.getCell("D1").value = "Formulas";
s.getCell("D2").value = { formula: "B8*2", result: 84 };
s.getCell("D3").value = { formula: "B8*3" };
s.getCell("D4").value = { formula: '"x"&"y"', result: "xy" };
s.getCell("D5").value = { formula: "B8>1", result: true };
s.getCell("D6").value = { formula: "NA()", result: { error: "#N/A" } };
for (const i of [1, 2, 3]) s.getCell(`E${6 + i}`).value = i;
s.fillFormula("D7:D9", "E7*10", [10, 20, 30]);                  // a shared formula
s.getCell("D10").value = { formula: "SUM(E7:E9*E7:E9)", result: 14, shareType: "array", ref: "D10" };
s.fillFormula("D11:D13", "E7:E9*2", [2, 4, 6], "array");

const o = wb.addWorksheet("Objects", { views: [{ state: "frozen", ySplit: 1 }] });
o.addTable({
  name: "Sales",
  ref: "A1",
  headerRow: true,
  style: { theme: "TableStyleMedium2", showRowStripes: true },
  columns: [{ name: "Region" }, { name: "Units" }, { name: "Price" }],
  rows: [["North", 3, 1.5], ["South", 6, 2.5], ["East", 9, 3.5]],
});
o.getCell("E1").value = "Merged";
o.mergeCells("E1:G2");
o.addConditionalFormatting({
  ref: "B2:B4",
  rules: [{ type: "cellIs", operator: "greaterThan", formulae: [5], priority: 1, style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } } } }],
});
o.addConditionalFormatting({
  ref: "C2:C4",
  rules: [{ type: "colorScale", priority: 2, cfvo: [{ type: "min" }, { type: "max" }], color: [{ argb: "FFFFFFFF" }, { argb: "FF63BE7B" }] }],
});
o.getCell("E4").dataValidation = { type: "list", allowBlank: true, formulae: ['"Yes,No"'] };
o.getCell("E5").value = "noted";
o.getCell("E6").value = { text: "web", hyperlink: "https://example.com/?a=1&b=2" };
o.getCell("E7").value = { text: "inside", hyperlink: "#Data!A1" };
wb.definedNames.add("Data!$B$18", "Rate");
o.addImage(wb.addImage({ filename: picture, extension: "png" }), { tl: { col: 4, row: 8 }, ext: { width: 60, height: 40 } });
// ExcelJS can't make charts

const m = wb.addWorksheet("It's & more");
m.getCell("A1").value = { formula: "Data!B8", result: 42 };
m.getCell("A2").value = { formula: "SUM(Objects!B2:B4)", result: 18 };
// Not on the table's sheet, as in the other files: ExcelJS writes a note and a table on one
// sheet in an order Excel refuses to open.
m.getCell("E5").value = "noted";
m.getCell("E5").note = "A note";
wb.xlsx.writeFile(out);
