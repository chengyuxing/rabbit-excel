package com.github.chengyuxing.excel.io;

import com.github.chengyuxing.common.DataRow;
import com.github.chengyuxing.common.TiFunction;
import com.github.chengyuxing.common.io.IOutput;
import com.github.chengyuxing.excel.ExcelUtils;
import com.github.chengyuxing.excel.type.*;
import com.github.chengyuxing.excel.type.HeaderConfig;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

import java.io.IOException;
import java.io.OutputStream;
import java.util.*;
import java.util.stream.Collectors;

/**
 * Excel file writer.
 */
public class ExcelWriter implements IOutput, AutoCloseable {
    protected final Workbook workbook;
    protected final List<SheetConfig> sheetConfigs = new ArrayList<>();

    /**
     * Constructs an ExcelWriter with Workbook.
     *
     * @param workbook workbook
     */
    public ExcelWriter(Workbook workbook) {
        this.workbook = workbook;
    }

    /**
     * Create an empty cell style type.
     *
     * @return empty cell style
     */
    public CellStyle createStyle() {
        return workbook.createCellStyle();
    }

    /**
     * Create an empty font.
     *
     * @return empty font
     */
    public Font createFont() {
        return workbook.createFont();
    }

    /**
     * Append more than one sheets ready to save.
     *
     * @param sheetConfig sheet
     * @param more        more sheet
     * @return ExcelWriter
     */
    public ExcelWriter add(SheetConfig sheetConfig, SheetConfig... more) {
        sheetConfigs.add(sheetConfig);
        sheetConfigs.addAll(Arrays.asList(more));
        return this;
    }

    /**
     * Append more than one sheets ready to save.
     *
     * @param sheetConfigs sheets
     * @return ExcelWriter
     */
    public ExcelWriter add(Collection<SheetConfig> sheetConfigs) {
        this.sheetConfigs.addAll(sheetConfigs);
        return this;
    }

    @Override
    public void writeTo(OutputStream out) throws IOException {
        if (sheetConfigs.isEmpty()) {
            throw new IllegalStateException("there is nothing to write! don't you invoke method write(...) to add sheet data?");
        }
        for (SheetConfig s : sheetConfigs) {
            Sheet sheet = workbook.createSheet(s.getName());
            writeSheet(sheet, s);
        }
        workbook.setForceFormulaRecalculation(true);
        workbook.write(out);
    }

    /**
     * Save excel data to specify path.
     *
     * @param path file path (extension is optional)
     * @throws IOException ioEx
     */
    @Override
    public void writeTo(String path) throws IOException {
        String suffix = "";
        if (!path.endsWith(".xlsx") && !path.endsWith(".xls")) {
            suffix = ".xlsx";
            if (workbook instanceof HSSFWorkbook) {
                suffix = ".xls";
            }
        }
        IOutput.super.writeTo(path + suffix);
    }

    /**
     * Create header and write data.
     *
     * @param sheet       sheet
     * @param sheetConfig config
     */
    protected void writeSheet(Sheet sheet, SheetConfig sheetConfig) {
        HeaderConfig header = sheetConfig.getHeader();
        int columnCount;
        if (header.checkEmpty()) {
            columnCount = buildWithoutHeader(sheet, sheetConfig);
        } else {
            columnCount = buildWithHeader(sheet, sheetConfig);
        }
        // if big excel writer, do not set column width
        if (workbook instanceof SXSSFWorkbook) {
            return;
        }
        autoColumnWidth(sheet, columnCount);
        manualColumnWidth(sheet, sheetConfig);
    }

    protected int buildWithHeader(Sheet sheet, SheetConfig sheetConfig) {
        HeaderConfig header = sheetConfig.getHeader();
        int columnCount = header.getMaxColumnIndex() + 1;
        Map<CellRangeAddress, HeaderConfig.Column> headerCells = new TreeMap<>(Comparator
                .comparingInt(CellRangeAddress::getFirstRow)
                .thenComparingInt(CellRangeAddress::getFirstColumn));
        for (HeaderConfig.Column column : header.getColumns()) {
            headerCells.put(CellRangeAddress.valueOf(column.getAddress()), column);
        }

        CellStyle defaultStyle = sheetConfig.retrieveDefaultHeaderStyle();
        Row headerRow = null;
        for (Map.Entry<CellRangeAddress, HeaderConfig.Column> entry : headerCells.entrySet()) {
            CellRangeAddress address = entry.getKey();
            HeaderConfig.Column column = entry.getValue();
            if (address.getFirstRow() != address.getLastRow() || address.getFirstColumn() != address.getLastColumn()) {
                sheet.addMergedRegion(address);
            }
            if (headerRow == null || headerRow.getRowNum() != address.getFirstRow()) {
                headerRow = sheet.createRow(address.getFirstRow());
            }
            Cell cell = headerRow.createCell(address.getFirstColumn());
            cell.setCellValue(column.getText());
            CellStyle style = column.retrieveStyle();
            if (style != null) {
                cell.setCellStyle(style);
            } else if (defaultStyle != null) {
                cell.setCellStyle(defaultStyle);
            }
        }
        List<DataRow> body = sheetConfig.getData();
        if (body == null || body.isEmpty()) {
            return columnCount;
        }
        if (header.hasFieldMapping()) {
            Map<Integer, HeaderConfig.Column> indexedColumns = indexedColumns(header.retrieveFieldColumns());
            Map<String, List<Integer>> fieldIndexes = fieldIndexMapping(indexedColumns);
            for (int i = 0; i < body.size(); i++) {
                int startRowIndex = header.getMaxRowIndex() + 1 + i;
                Row row = sheet.createRow(startRowIndex);
                DataRow item = body.get(i);
                for (int j = 0; j < columnCount; j++) {
                    Cell cell = row.createCell(j);
                    HeaderConfig.Column column = indexedColumns.get(j);
                    if (column == null) continue;
                    String field = column.getField();
                    Object value = ExcelUtils.isFormulaTemplate(field)
                            ? ExcelUtils.parseFieldFormula(field, key -> resolveFieldIndex(fieldIndexes, key), startRowIndex + 1)
                            : item.get(field);
                    setCellValue(cell, value);
                    configureCell(sheet, sheetConfig, item, i, j, cell, field);
                }
            }
            return columnCount;
        }
        return Math.max(columnCount, buildSimpleDataBody(body, sheet, sheetConfig, header.getMaxRowIndex() + 1));
    }

    protected int buildWithoutHeader(Sheet sheet, SheetConfig sheetConfig) {
        List<DataRow> body = sheetConfig.getData();
        if (body == null || body.isEmpty()) {
            return 0;
        }
        List<String> fields = body.get(0).names();
        Row headerRow = sheet.createRow(0);
        CellStyle style = sheetConfig.retrieveDefaultHeaderStyle();
        for (int i = 0; i < fields.size(); i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(fields.get(i));
            if (style != null) {
                cell.setCellStyle(style);
            }
        }
        return buildSimpleDataBody(body, sheet, sheetConfig, 1);
    }

    protected int buildSimpleDataBody(List<DataRow> body, Sheet sheet, SheetConfig sheetConfig, int startRowIndex) {
        List<String> fields = body.get(0).names();
        for (int i = 0; i < body.size(); i++) {
            Row row = sheet.createRow(startRowIndex + i);
            DataRow item = body.get(i);
            for (int j = 0; j < fields.size(); j++) {
                Cell cell = row.createCell(j);
                String field = fields.get(j);
                Object value = item.get(field);
                setCellValue(cell, value);
                configureCell(sheet, sheetConfig, item, i, j, cell, field);
            }
        }
        return fields.size();
    }

    protected void configureCell(Sheet sheet, SheetConfig sheetConfig, DataRow item, int i, int j, Cell cell, String field) {
        TiFunction<DataRow, String, Coord, CellAttributes> func = sheetConfig.retrieveDataCellAttributes();
        if (func == null) return;
        CellAttributes attributes = func.apply(item, field, new Coord(i, j));
        if (attributes == null) return;
        if (attributes.getCellRangeAddress() != null) {
            CellRangeAddress address = CellRangeAddress.valueOf(attributes.getCellRangeAddress());
            sheet.addMergedRegion(address);
        }
        CellStyle style = attributes.retrieveStyle();
        if (style != null) {
            cell.setCellStyle(style);
        }
    }

    protected Map<Integer, HeaderConfig.Column> indexedColumns(List<HeaderConfig.Column> columns) {
        Map<Integer, HeaderConfig.Column> fieldIndexMapping = new HashMap<>();
        columns.forEach(column -> {
            CellRangeAddress address = CellRangeAddress.valueOf(column.getAddress());
            if (fieldIndexMapping.containsKey(address.getFirstColumn())) {
                throw new IllegalStateException("two fields have same column");
            }
            fieldIndexMapping.put(address.getFirstColumn(), column);
        });
        return fieldIndexMapping;
    }

    protected Map<String, List<Integer>> fieldIndexMapping(Map<Integer, HeaderConfig.Column> indexedColumns) {
        Map<String, List<Integer>> fieldIndexes = new HashMap<>();
        indexedColumns.forEach((index, column) -> {
            String field = column.getField();
            if (!ExcelUtils.isFormulaTemplate(field)) {
                fieldIndexes.computeIfAbsent(field, key -> new ArrayList<>()).add(index);
            }
        });
        return fieldIndexes;
    }

    private Integer resolveFieldIndex(Map<String, List<Integer>> fieldIndexes, String field) {
        List<Integer> indexes = fieldIndexes.get(field);
        if (indexes == null) {
            return null;
        }
        if (indexes.size() > 1) {
            String columns = indexes.stream().sorted().map(CellReference::convertNumToColString)
                    .collect(Collectors.joining(", "));
            throw new IllegalArgumentException("Ambiguous formula field '" + field + "' in columns " + columns);
        }
        return indexes.get(0);
    }

    protected void setCellValue(Cell cell, Object value) {
        ExcelUtils.setCellObject(cell, value);
    }

    protected void manualColumnWidth(Sheet sheet, SheetConfig sheetConfig) {
        HeaderConfig header = sheetConfig.getHeader();
        if (!header.checkEmpty() && header.hasFieldMapping()) {
            Map<Integer, HeaderConfig.Column> fieldColumnMapping = indexedColumns(header.retrieveFieldColumns());
            Map<String, Integer> fieldWidths = sheetConfig.getFieldColumnWidths();
            for (int i = 0; i <= header.getMaxColumnIndex(); i++) {
                HeaderConfig.Column column = fieldColumnMapping.get(i);
                if (column != null) {
                    Integer fieldWidth = fieldWidths.get(column.getField());
                    if (fieldWidth != null) {
                        sheet.setColumnWidth(i, fieldWidth);
                    }
                }
            }
        }
        sheetConfig.getIndexColumnWidths().forEach(sheet::setColumnWidth);
    }

    protected void autoColumnWidth(Sheet sheet, int columnCount) {
        for (int i = 0; i < columnCount; i++) {
            sheet.autoSizeColumn(i);
        }
    }

    @Override
    public void close() throws Exception {
        workbook.close();
        if (workbook instanceof SXSSFWorkbook) {
            ((SXSSFWorkbook) workbook).dispose();
        }
        sheetConfigs.clear();
    }
}
