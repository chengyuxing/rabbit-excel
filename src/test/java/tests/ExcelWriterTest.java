package tests;

import com.github.chengyuxing.common.DataRow;
import com.github.chengyuxing.excel.Excels;
import com.github.chengyuxing.excel.io.ExcelWriter;
import com.github.chengyuxing.excel.type.HeaderConfig;
import com.github.chengyuxing.excel.type.SheetConfig;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.Arrays;
import java.util.Collections;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;
import static org.junit.Assert.fail;

public class ExcelWriterTest {
    @Test
    public void formulasUseTheActualDataRowAndCanBeRepeated() throws Exception {
        HeaderConfig header = HeaderConfig.builder()
                .addColumn("Totals", CellRangeAddress.valueOf("A1:D2"), null)
                .addColumn("Amount", "amount", CellRangeAddress.valueOf("A3"), null)
                .addColumn("Quantity", "quantity", null, null)
                .addColumn("First", "{{[amount]/[quantity]}}", null, null)
                .addColumn("Second", "{{[amount]/[quantity]}}", null, null);
        try (ExcelWriter writer = Excels.writer();
             XSSFWorkbook book = write(writer, SheetConfig.of("data",
                     Arrays.asList(DataRow.of("amount", 12, "quantity", 2),
                             DataRow.of("amount", 15, "quantity", 3)), header))) {
            Sheet sheet = book.getSheetAt(0);
            assertEquals(CellType.FORMULA, sheet.getRow(3).getCell(2).getCellType());
            assertEquals("A4/B4", sheet.getRow(3).getCell(2).getCellFormula());
            assertEquals("A4/B4", sheet.getRow(3).getCell(3).getCellFormula());
            assertEquals("A5/B5", sheet.getRow(4).getCell(2).getCellFormula());
        }
    }

    @Test
    public void duplicateFieldsAreAllowedUntilAFormulaReferencesThem() throws Exception {
        HeaderConfig header = repeatedAmountHeader();
        try (ExcelWriter writer = Excels.writer();
             XSSFWorkbook book = write(writer, SheetConfig.of("data",
                     Collections.singletonList(DataRow.of("amount", 12)), header))) {
            assertEquals(12, book.getSheetAt(0).getRow(1).getCell(0).getNumericCellValue(), 0);
            assertEquals(12, book.getSheetAt(0).getRow(1).getCell(1).getNumericCellValue(), 0);
        }

        header.addColumn("Quantity", "quantity", null, null)
                .addColumn("Formula", "{{[quantity]*2}}", null, null);
        try (ExcelWriter writer = Excels.writer();
             XSSFWorkbook book = write(writer, SheetConfig.of("data",
                     Collections.singletonList(DataRow.of("amount", 12, "quantity", 2)), header))) {
            assertEquals("C2*2", book.getSheetAt(0).getRow(1).getCell(3).getCellFormula());
        }

        header.addColumn("Ambiguous formula", "{{[amount]*2}}", null, null);
        try (ExcelWriter writer = Excels.writer()) {
            writer.add(SheetConfig.of("data", Collections.singletonList(DataRow.of("amount", 12)), header))
                    .writeTo(new ByteArrayOutputStream());
            fail("Expected the formula field to be ambiguous");
        } catch (IllegalArgumentException expected) {
            assertEquals("Ambiguous formula field 'amount' in columns A, B", expected.getMessage());
        }
    }

    @Test
    public void explicitlyConfiguredHeadersAreWrittenWithoutBodyRows() throws Exception {
        HeaderConfig mapped = HeaderConfig.builder().addColumn("Amount", "amount", null, null);
        HeaderConfig display = HeaderConfig.builder().addColumn("Title", CellRangeAddress.valueOf("A1:C2"), null);
        try (ExcelWriter writer = Excels.writer();
             XSSFWorkbook book = write(writer,
                     SheetConfig.of("mapped-null", null, mapped),
                     SheetConfig.of("mapped-empty", Collections.emptyList(), mapped),
                     SheetConfig.of("display-null", null, display),
                     SheetConfig.of("display-empty", Collections.emptyList(), display))) {
            assertEquals("Amount", book.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
            assertEquals("Amount", book.getSheetAt(1).getRow(0).getCell(0).getStringCellValue());
            assertEquals("Title", book.getSheetAt(2).getRow(0).getCell(0).getStringCellValue());
            assertEquals(1, book.getSheetAt(3).getNumMergedRegions());
        }
    }

    @Test
    public void aCustomHeaderStyleDoesNotSuppressTheDefaultForOtherCells() throws Exception {
        try (ExcelWriter writer = Excels.writer()) {
            CellStyle customStyle = writer.createStyle();
            CellStyle defaultStyle = writer.createStyle();
            HeaderConfig header = HeaderConfig.builder()
                    .addColumn("Amount", "amount", null, customStyle)
                    .addColumn("Name", "name", null, null);
            SheetConfig config = SheetConfig.of("data",
                    Collections.singletonList(DataRow.of("amount", 3, "name", "Alice")), header);
            config.configureDefaultHeaderStyle(defaultStyle);

            try (XSSFWorkbook book = write(writer, config)) {
                assertEquals(customStyle.getIndex(), book.getSheetAt(0).getRow(0).getCell(0).getCellStyle().getIndex());
                assertEquals(defaultStyle.getIndex(), book.getSheetAt(0).getRow(0).getCell(1).getCellStyle().getIndex());
            }
        }
    }

    @Test
    public void streamingWritesAHeaderLargerThanItsRowWindow() throws Exception {
        HeaderConfig header = HeaderConfig.builder();
        for (int row = 18; row >= 0; row--) {
            CellRangeAddress address = new CellRangeAddress(row, row, 0, 0);
            if (row == 18) {
                header.addColumn("Amount", "amount", address, null);
            } else {
                header.addColumn("Heading " + row, address, null);
            }
        }
        header.addColumn("Group", CellRangeAddress.valueOf("B1:C19"), null);

        try (ExcelWriter writer = Excels.bigWriter();
             XSSFWorkbook book = write(writer, SheetConfig.of("data",
                     Collections.singletonList(DataRow.of("amount", 3)), header))) {
            Sheet sheet = book.getSheetAt(0);
            assertEquals("Heading 0", sheet.getRow(0).getCell(0).getStringCellValue());
            assertEquals("Group", sheet.getRow(0).getCell(1).getStringCellValue());
            assertEquals(2, sheet.getRow(0).getPhysicalNumberOfCells());
            assertEquals("B1:C19", sheet.getMergedRegion(0).formatAsString());
            assertEquals("Amount", sheet.getRow(18).getCell(0).getStringCellValue());
            assertEquals(3, sheet.getRow(19).getCell(0).getNumericCellValue(), 0);
        }
    }

    @Test
    public void autoWidthIncludesDisplayHeaderAndBodyColumns() throws Exception {
        String longText = "This text is longer than the default Excel column width";
        HeaderConfig narrowHeader = HeaderConfig.builder().addColumn("Title", null, null);
        HeaderConfig wideHeader = HeaderConfig.builder()
                .addColumn(longText, CellRangeAddress.valueOf("C1"), null);
        try (ExcelWriter writer = Excels.writer();
             XSSFWorkbook book = write(writer,
                     SheetConfig.of("wide-body", Collections.singletonList(
                             DataRow.of("first", "short", "second", longText)), narrowHeader),
                     SheetConfig.of("wide-header", Collections.singletonList(
                             DataRow.of("first", "short")), wideHeader))) {
            assertTrue(book.getSheetAt(0).getColumnWidth(1) > book.getSheetAt(0).getColumnWidth(2));
            assertTrue(book.getSheetAt(1).getColumnWidth(2) > book.getSheetAt(1).getColumnWidth(3));
        }
    }

    @Test
    public void formulasPreserveQuotedTextWithFieldMarkersAndEscapedQuotes() throws Exception {
        HeaderConfig header = repeatedAmountHeader()
                .addColumn("Quantity", "quantity", null, null)
                .addColumn("Result", "{{if([quantity]>0,\"[amount] \"\"MiXeD\"\"\",\"unused\")}}", null, null);
        try (ExcelWriter writer = Excels.writer();
             XSSFWorkbook book = write(writer, SheetConfig.of("data",
                     Collections.singletonList(DataRow.of("amount", 3, "quantity", 2)), header))) {
            assertEquals("[amount] \"MiXeD\"", book.getCreationHelper().createFormulaEvaluator()
                    .evaluate(book.getSheetAt(0).getRow(1).getCell(3)).getStringValue());
        }
    }

    private static HeaderConfig repeatedAmountHeader() {
        return HeaderConfig.builder()
                .addColumn("Amount 1", "amount", null, null)
                .addColumn("Amount 2", "amount", null, null);
    }

    private static XSSFWorkbook write(ExcelWriter writer, SheetConfig first, SheetConfig... more) throws Exception {
        ByteArrayOutputStream output = new ByteArrayOutputStream();
        writer.add(first, more).writeTo(output);
        return new XSSFWorkbook(new ByteArrayInputStream(output.toByteArray()));
    }
}
