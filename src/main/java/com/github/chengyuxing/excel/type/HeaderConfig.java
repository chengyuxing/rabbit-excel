package com.github.chengyuxing.excel.type;

import com.github.chengyuxing.common.tree.Tree;
import com.github.chengyuxing.common.tree.Node;
import com.github.chengyuxing.excel.ExcelUtils;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.util.CellRangeAddress;
import org.jetbrains.annotations.NotNull;
import org.jetbrains.annotations.Nullable;
import org.jetbrains.annotations.Unmodifiable;

import java.util.ArrayList;
import java.util.Collections;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Objects;

/**
 * Excel header builder.
 */
public class HeaderConfig {
    private final List<Column> columns = new ArrayList<>();
    private int maxRowIndex = -1;
    private int maxColumnIndex = -1;

    public static HeaderConfig builder() {
        return new HeaderConfig();
    }

    /**
     * Builds a header from the tree's roots, preserving sibling order.
     * Groups span their descendant columns, and leaves extend to the last header row.
     *
     * @param tree the source tree
     * @return the layout starting at A1
     */
    public static HeaderConfig ofTree(@NotNull Tree<DataNode, String> tree) {
        Objects.requireNonNull(tree, "tree must not be null");
        Map<String, CellRangeAddress> ranges = new LinkedHashMap<>();
        layoutTree(tree.getRoots(), 0, 0, ranges);

        int lastRow = ranges.values().stream().mapToInt(CellRangeAddress::getFirstRow).max().orElse(-1);
        HeaderConfig header = new HeaderConfig();
        ranges.forEach((id, range) -> {
            DataNode node = tree.getNode(id);
            if (node.viewChildren().isEmpty()) {
                range.setLastRow(lastRow);
            }
            String field = node.getField();
            if (field == null) {
                header.addColumn(node.getText(), range, node.retrieveStyle());
            } else {
                header.addColumn(node.getText(), field, range, node.retrieveStyle());
            }
        });
        return header;
    }

    private static int layoutTree(List<DataNode> nodes, int row, int column, Map<String, CellRangeAddress> ranges) {
        for (DataNode node : nodes) {
            CellRangeAddress range = new CellRangeAddress(row, row, column, column);
            ranges.put(node.getId(), range);
            List<DataNode> children = node.viewChildren();
            if (children.isEmpty()) {
                column++;
            } else {
                column = layoutTree(children, row + 1, column, ranges);
                range.setLastColumn(column - 1);
            }
        }
        return column;
    }

    protected void configureColumn(@NotNull String field, @NotNull String text, @Nullable CellRangeAddress address, @Nullable CellStyle style) {
        Objects.requireNonNull(field, "field must not be null");
        Objects.requireNonNull(text, "text must not be null");
        final CellRangeAddress range;
        if (address != null) {
            range = address;
        } else if (columns.isEmpty()) {
            range = new CellRangeAddress(0, 0, 0, 0);
        } else {
            CellRangeAddress last = CellRangeAddress.valueOf(columns.get(columns.size() - 1).getAddress());
            int row = last.getFirstRow();
            int nextColumn = last.getLastColumn() + 1;
            range = new CellRangeAddress(row, row, nextColumn, nextColumn);
        }

        String formattedAddress = range.formatAsString();
        for (Column existing : columns) {
            String existingAddress = existing.getAddress();
            if (range.intersects(CellRangeAddress.valueOf(existingAddress))) {
                throw new IllegalArgumentException(
                        "Header range " + formattedAddress + " overlaps " + existingAddress);
            }
        }
        Column column = new Column(field, text, formattedAddress);
        column.configureStyle(style);
        columns.add(column);
        maxRowIndex = Math.max(maxRowIndex, range.getLastRow());
        maxColumnIndex = Math.max(maxColumnIndex, range.getLastColumn());
    }

    /**
     * Add data field column config to header object.
     *
     * @param text    display name
     * @param field   data field name or Excel formula based on data field e.g. <code>{{([math]+[en]+[zh])/3}}</code>
     * @param address cell address like Excel standard format<br>
     *                e.g. {@code A1:F3}:
     *                <blockquote>
     *                <pre>CellRangeAddress.valueOf("A1:F3")</pre>
     *                </blockquote>
     *                if null ,next address column index will be incremented by the previous address.
     * @param style   cell style
     * @return Header
     */
    public HeaderConfig addColumn(@NotNull String text, @NotNull String field, @Nullable CellRangeAddress address, @Nullable CellStyle style) {
        if (!isField(field)) {
            throw new IllegalArgumentException("field must not start or end with #");
        }
        configureColumn(field, text, address, style);
        return this;
    }

    /**
     * Add basic column config to the header object.
     *
     * @param text    display name
     * @param address cell address like Excel standard format
     * @param style   cell style
     * @return Header
     * @see #addColumn(String, String, CellRangeAddress, CellStyle)
     */
    public HeaderConfig addColumn(@NotNull String text, @Nullable CellRangeAddress address, @Nullable CellStyle style) {
        configureColumn("#" + columns.size() + "#", text, address, style);
        return this;
    }

    public int getMaxColumnIndex() {
        return maxColumnIndex;
    }

    public int getMaxRowIndex() {
        return maxRowIndex;
    }

    public @Unmodifiable List<Column> retrieveFieldColumns() {
        List<Column> columns = new ArrayList<>();
        for (Column column : this.columns) {
            if (isField(column.getField())) {
                columns.add(column);
            }
        }
        return Collections.unmodifiableList(columns);
    }

    public boolean checkEmpty() {
        return columns.isEmpty();
    }

    public boolean hasFieldMapping() {
        return columns.stream().anyMatch(c -> isField(c.getField()));
    }

    public boolean hasStyle() {
        return columns.stream().anyMatch(c -> c.style != null);
    }

    public @Unmodifiable List<Column> getColumns() {
        return Collections.unmodifiableList(columns);
    }

    private static boolean isField(String field) {
        return (!field.startsWith("#") && !field.endsWith("#")) && !ExcelUtils.isFormulaTemplate(field);
    }

    public static class DataNode extends Node<DataNode, String> {
        private String text;
        private String field;
        private CellStyle style;

        protected DataNode() {
        }

        public DataNode(@NotNull String id, @Nullable String pid) {
            super(id, pid);
        }

        public static DataNode of(@NotNull String id, @Nullable String pid, @NotNull String text, @Nullable String field) {
            DataNode node = new DataNode(id, pid);
            node.setText(text);
            node.setField(field);
            return node;
        }

        public static DataNode of(@NotNull String id, @Nullable String pid, @NotNull String text) {
            return of(id, pid, text, null);
        }

        public String getText() {
            return text;
        }

        public void setText(@NotNull String text) {
            Objects.requireNonNull(text, "text must not be null");
            this.text = text;
        }

        public String getField() {
            return field;
        }

        public void setField(String field) {
            this.field = field;
        }

        public CellStyle retrieveStyle() {
            return style;
        }

        public DataNode configureStyle(CellStyle style) {
            this.style = style;
            return this;
        }
    }

    public static class Column {
        private String field;
        private String text;
        private String address;
        private CellStyle style;

        protected Column() {
        }

        public Column(@NotNull String field, @NotNull String text, @NotNull String address) {
            Objects.requireNonNull(field, "field must not be null");
            Objects.requireNonNull(text, "text must not be null");
            Objects.requireNonNull(address, "address must not be null");
            this.field = field;
            this.text = text;
            this.address = address;
        }

        public String getAddress() {
            return address;
        }

        public String getField() {
            return field;
        }

        public String getText() {
            return text;
        }

        public @Nullable CellStyle retrieveStyle() {
            return style;
        }

        public void configureStyle(CellStyle style) {
            this.style = style;
        }
    }
}
