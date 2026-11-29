package com.github.chengyuxing.excel;

import com.github.chengyuxing.common.script.ast.impl.KeyExpressionParser;
import com.github.chengyuxing.excel.style.Border;
import com.github.chengyuxing.excel.style.FillGround;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.RichTextString;
import org.apache.poi.ss.util.CellReference;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.util.Calendar;
import java.util.Date;
import java.util.Map;
import java.util.function.Function;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class ExcelUtils {
    private static final Logger log = LoggerFactory.getLogger(ExcelUtils.class);
    public static final String FORMULA_PREFIX = "{{";
    public static final String FORMULA_SUFFIX = "}}";
    public static final Pattern FORMULA_FIELD_COLUMN_PATTERN = Pattern.compile("\\[(?<field>" + KeyExpressionParser.VAR_KEY_PATTERN.pattern() + ")]");
    private static final Pattern FORMULA_FIELD_OR_STRING_PATTERN = Pattern.compile(
            "\"(?:[^\"]|\"\")*\"|" + FORMULA_FIELD_COLUMN_PATTERN.pattern());

    public static void setCellObject(Cell cell, Object value) {
        if (value == null) return;
        if (value instanceof String) {
            String s = ((String) value).trim();
            if (s.startsWith(FORMULA_PREFIX) && s.endsWith(FORMULA_SUFFIX)) {
                String formula = s.substring(2, s.length() - 2).trim();
                try {
                    cell.setCellFormula(formula);
                } catch (Exception e) {
                    cell.setCellValue(formula);
                    log.warn("set formula error!", e);
                }
                return;
            }
            cell.setCellValue(s);
            return;
        }
        if (value instanceof Date) {
            cell.setCellValue((Date) value);
            return;
        }
        if (value instanceof Double) {
            cell.setCellValue((Double) value);
            return;
        }
        if (value instanceof Integer) {
            cell.setCellValue((Integer) value);
            return;
        }
        if (value instanceof Long) {
            cell.setCellValue((Long) value);
            return;
        }
        if (value instanceof Float) {
            cell.setCellValue((Float) value);
            return;
        }
        if (value instanceof Boolean) {
            cell.setCellValue((Boolean) value);
            return;
        }
        if (value instanceof Short) {
            cell.setCellValue((Short) value);
            return;
        }
        if (value instanceof Byte) {
            cell.setCellValue((Byte) value);
            return;
        }
        if (value instanceof BigDecimal) {
            cell.setCellValue(((BigDecimal) value).doubleValue());
            return;
        }
        if (value instanceof LocalDate) {
            cell.setCellValue((LocalDate) value);
            return;
        }
        if (value instanceof LocalDateTime) {
            cell.setCellValue((LocalDateTime) value);
            return;
        }
        if (value instanceof Calendar) {
            cell.setCellValue((Calendar) value);
            return;
        }
        if (value instanceof RichTextString) {
            cell.setCellValue((RichTextString) value);
            return;
        }
        cell.setCellValue(value.toString());
    }

    public static boolean isFormulaTemplate(String s) {
        String ts = s.trim();
        return ts.startsWith(FORMULA_PREFIX) && ts.endsWith(FORMULA_SUFFIX);
    }

    public static String parseFieldFormula(String formula, Map<String, Integer> fieldIndexes, int rowNumber) {
        return parseFieldFormula(formula, fieldIndexes::get, rowNumber);
    }

    public static String parseFieldFormula(String formula, Function<String, Integer> fieldIndex, int rowNumber) {
        Matcher matcher = FORMULA_FIELD_OR_STRING_PATTERN.matcher(formula);
        StringBuffer sb = new StringBuffer();
        while (matcher.find()) {
            String field = matcher.group("field");
            if (field == null) {
                continue;
            }
            Integer columnIndex = fieldIndex.apply(field);
            if (columnIndex != null) {
                matcher.appendReplacement(sb, CellReference.convertNumToColString(columnIndex) + rowNumber);
            } else {
                matcher.appendReplacement(sb, matcher.group());
            }
        }
        matcher.appendTail(sb);
        return sb.toString();
    }

    public static void setBackground(CellStyle style, FillGround background) {
        style.setFillBackgroundColor(background.getColor().getIndex());
        style.setFillPattern(background.getFill());
    }

    public static void setForeground(CellStyle style, FillGround foreground) {
        style.setFillForegroundColor(foreground.getColor().getIndex());
        style.setFillPattern(foreground.getFill());
    }

    public static void setBorder(CellStyle style, Border border) {
        style.setBorderBottom(border.getBorderStyle());
        style.setBorderTop(border.getBorderStyle());
        style.setBorderRight(border.getBorderStyle());
        style.setBorderLeft(border.getBorderStyle());
        style.setBottomBorderColor(border.getBorderColor().getIndex());
        style.setTopBorderColor(border.getBorderColor().getIndex());
        style.setLeftBorderColor(border.getBorderColor().getIndex());
        style.setRightBorderColor(border.getBorderColor().getIndex());
    }
}
