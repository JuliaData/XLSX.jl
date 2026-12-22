// Makes producer_poi.xlsx. See README.md.
import java.io.FileOutputStream;
import java.nio.file.*;
import java.time.*;
import java.util.*;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.*;
import org.apache.poi.xddf.usermodel.chart.*;
import org.apache.poi.xssf.usermodel.*;

public class PoiFile {
    static XSSFWorkbook wb = new XSSFWorkbook();

    static XSSFCell cell(XSSFSheet s, String ref) {
        CellReference r = new CellReference(ref);
        XSSFRow row = s.getRow(r.getRow());
        if (row == null) row = s.createRow(r.getRow());
        XSSFCell c = row.getCell(r.getCol());
        return c == null ? row.createCell(r.getCol()) : c;
    }

    static XSSFCellStyle format(String code) {
        XSSFCellStyle st = wb.createCellStyle();
        st.setDataFormat(wb.createDataFormat().getFormat(code));
        return st;
    }

    static XSSFColor color(int r, int g, int b) {
        return new XSSFColor(new byte[] {(byte) r, (byte) g, (byte) b}, null);
    }

    public static void main(String[] args) throws Exception {
        wb.getProperties().getCoreProperties().setCreated(Optional.of(Date.from(Instant.parse("2024-01-01T00:00:00Z"))));
        XSSFSheet s = wb.createSheet("Data");
        String[] kinds = {"Kind", "text", "unicode", "spaces", "newline", "markup", "rich", "integer", "float", "large", "negative",
                          "true", "false", "date", "datetime", "time", "error", "percent", "blank"};
        for (int i = 0; i < kinds.length; i++) cell(s, "A" + (i + 1)).setCellValue(kinds[i]);
        cell(s, "B1").setCellValue("Value");
        cell(s, "B2").setCellValue("plain");
        cell(s, "B3").setCellValue("Ünïcödé 日本語 😀");
        cell(s, "B4").setCellValue("  both ends  ");
        cell(s, "B5").setCellValue("two\nlines");
        cell(s, "B6").setCellValue("a < b & \"c\"");
        XSSFRichTextString rich = new XSSFRichTextString();
        XSSFFont bold = wb.createFont();
        bold.setBold(true);
        rich.append("bold", bold);
        rich.append(" and plain");
        cell(s, "B7").setCellValue(rich);
        cell(s, "B8").setCellValue(42);
        cell(s, "B9").setCellValue(3.14159);
        cell(s, "B10").setCellValue(1.5e300);
        cell(s, "B11").setCellValue(-7);
        cell(s, "B12").setCellValue(true);
        cell(s, "B13").setCellValue(false);
        cell(s, "B14").setCellValue(LocalDate.of(2024, 2, 29));
        cell(s, "B14").setCellStyle(format("yyyy-mm-dd"));
        cell(s, "B15").setCellValue(LocalDateTime.of(2024, 2, 29, 13, 45, 30));
        cell(s, "B15").setCellStyle(format("yyyy-mm-dd hh:mm:ss"));
        cell(s, "B16").setCellValue(DateUtil.convertTime("13:45:30"));
        cell(s, "B16").setCellStyle(format("hh:mm:ss"));
        cell(s, "B17").setCellErrorValue(FormulaError.NA);
        cell(s, "B18").setCellValue(0.25);
        cell(s, "B18").setCellStyle(format("0.0%"));
        XSSFCellStyle yellow = wb.createCellStyle();
        yellow.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        yellow.setFillForegroundColor(color(255, 255, 0));
        cell(s, "B19").setCellStyle(yellow);
        XSSFFont big = wb.createFont();
        big.setFontName("Arial");
        big.setFontHeightInPoints((short) 14);
        big.setBold(true);
        big.setColor(color(255, 0, 0));
        XSSFCellStyle head = wb.createCellStyle();
        head.setFont(big);
        head.setBorderBottom(BorderStyle.THIN);
        head.setBottomBorderColor(color(0, 0, 255));
        head.setAlignment(HorizontalAlignment.CENTER);
        cell(s, "A1").setCellStyle(head);
        cell(s, "B1").setCellStyle(head);
        s.setColumnWidth(0, 20 * 256);
        s.getRow(0).setHeightInPoints(30);
        cell(s, "D1").setCellValue("Formulas");
        cell(s, "D2").setCellFormula("B8*2");
        cell(s, "D3").setCellFormula("B8*3");
        cell(s, "D4").setCellFormula("\"x\"&\"y\"");
        cell(s, "D5").setCellFormula("B8>1");
        cell(s, "D6").setCellFormula("NA()");
        for (int i = 1; i <= 3; i++) {
            cell(s, "E" + (6 + i)).setCellValue(i);
            cell(s, "D" + (6 + i)).setCellFormula("E" + (6 + i) + "*10");
        }
        s.setArrayFormula("SUM(E7:E9*E7:E9)", CellRangeAddress.valueOf("D10"));
        s.setArrayFormula("E7:E9*2", CellRangeAddress.valueOf("D11:D13"));

        XSSFSheet o = wb.createSheet("Objects");
        Object[][] data = {{"Region", "Units", "Price"}, {"North", 3, 1.5}, {"South", 6, 2.5}, {"East", 9, 3.5}};
        for (int r = 0; r < 4; r++)
            for (int c = 0; c < 3; c++) {
                XSSFCell x = cell(o, "" + (char) ('A' + c) + (r + 1));
                if (data[r][c] instanceof Number n) x.setCellValue(n.doubleValue());
                else x.setCellValue((String) data[r][c]);
            }
        XSSFTable t = o.createTable(new AreaReference("A1:C4", SpreadsheetVersion()));
        t.setName("Sales");
        t.setDisplayName("Sales");
        t.getCTTable().addNewTableStyleInfo().setName("TableStyleMedium2");
        t.getCTTable().getTableStyleInfo().setShowRowStripes(true);
        t.getCTTable().addNewAutoFilter().setRef("A1:C4");
        cell(o, "E1").setCellValue("Merged");
        o.addMergedRegion(CellRangeAddress.valueOf("E1:G2"));
        XSSFSheetConditionalFormatting cf = o.getSheetConditionalFormatting();
        XSSFConditionalFormattingRule big5 = cf.createConditionalFormattingRule(ComparisonOperator.GT, "5");
        big5.createPatternFormatting().setFillBackgroundColor(color(255, 199, 206));
        cf.addConditionalFormatting(new CellRangeAddress[] {CellRangeAddress.valueOf("B2:B4")}, big5);
        cf.addConditionalFormatting(new CellRangeAddress[] {CellRangeAddress.valueOf("C2:C4")}, cf.createConditionalFormattingColorScaleRule());
        XSSFDataValidationHelper h = new XSSFDataValidationHelper(o);
        o.addValidationData(h.createValidation(h.createExplicitListConstraint(new String[] {"Yes", "No"}), new CellRangeAddressList(3, 3, 4, 4)));
        XSSFCreationHelper ch = wb.getCreationHelper();
        XSSFDrawing d = o.createDrawingPatriarch();
        cell(o, "E5").setCellValue("noted");
        XSSFComment note = d.createCellComment(new XSSFClientAnchor(0, 0, 0, 0, 5, 4, 7, 7));
        note.setString(new XSSFRichTextString("A note"));
        note.setAuthor("Tester");
        cell(o, "E5").setCellComment(note);
        cell(o, "E6").setCellValue("web");
        Hyperlink web = ch.createHyperlink(HyperlinkType.URL);
        web.setAddress("https://example.com/?a=1&b=2");
        cell(o, "E6").setHyperlink(web);
        cell(o, "E7").setCellValue("inside");
        Hyperlink inside = ch.createHyperlink(HyperlinkType.DOCUMENT);
        inside.setAddress("Data!A1");
        cell(o, "E7").setHyperlink(inside);
        XSSFName rate = wb.createName();
        rate.setNameName("Rate");
        rate.setRefersToFormula("Data!$B$18");
        int pic = wb.addPicture(Files.readAllBytes(Path.of(args[1])), Workbook.PICTURE_TYPE_PNG);
        d.createPicture(new XSSFClientAnchor(0, 0, 0, 0, 4, 8, 6, 12), pic);
        XSSFChart chart = d.createChart(new XSSFClientAnchor(0, 0, 0, 0, 8, 1, 15, 16));
        chart.setTitleText("Units");
        XDDFCategoryAxis x = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis y = chart.createValueAxis(AxisPosition.LEFT);
        XDDFChartData bars = chart.createData(ChartTypes.BAR, x, y);
        bars.addSeries(XDDFDataSourcesFactory.fromStringCellRange(o, CellRangeAddress.valueOf("A2:A4")),
                       XDDFDataSourcesFactory.fromNumericCellRange(o, CellRangeAddress.valueOf("B2:B4")))
            .setTitle("Units", new CellReference("Objects!$B$1"));
        ((XDDFBarChartData) bars).setBarDirection(BarDirection.COL);
        chart.plot(bars);
        o.createFreezePane(0, 1);

        XSSFSheet m = wb.createSheet("It's & more");
        cell(m, "A1").setCellFormula("Data!B8");
        cell(m, "A2").setCellFormula("SUM(Objects!B2:B4)");
        XSSFFormulaEvaluator ev = ch.createFormulaEvaluator();
        for (Sheet sh : wb)
            for (Row row : sh)
                for (Cell c : row)
                    if (c.getCellType() == CellType.FORMULA && !(sh == s && c.getAddress().formatAsString().equals("D3")))
                        ev.evaluateFormulaCell(c);                       // D3 keeps no result
        try (FileOutputStream f = new FileOutputStream(args[0])) { wb.write(f); }
    }

    static org.apache.poi.ss.SpreadsheetVersion SpreadsheetVersion() { return org.apache.poi.ss.SpreadsheetVersion.EXCEL2007; }
}
