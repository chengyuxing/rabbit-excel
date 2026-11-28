package com.github.chengyuxing.excel.type;

import org.apache.poi.ss.usermodel.CellStyle;

public class CellAttributes {
    private CellStyle style;
    private String cellRangeAddress;

    public CellStyle retrieveStyle() {
        return style;
    }

    public void configureStyle(CellStyle style) {
        this.style = style;
    }

    public String getCellRangeAddress() {
        return cellRangeAddress;
    }

    public void setCellRangeAddress(String cellRangeAddress) {
        this.cellRangeAddress = cellRangeAddress;
    }
}
