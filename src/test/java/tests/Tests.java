package tests;

import com.fasterxml.jackson.core.JsonProcessingException;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.github.chengyuxing.common.DataRow;
import com.github.chengyuxing.common.tree.Tree;
import com.github.chengyuxing.excel.Excels;
import com.github.chengyuxing.excel.io.BigExcelLineWriter;
import com.github.chengyuxing.excel.ExcelUtils;
import com.github.chengyuxing.excel.io.ExcelWriter;
import com.github.chengyuxing.excel.style.Border;
import com.github.chengyuxing.excel.style.FillGround;
import com.github.chengyuxing.excel.type.*;
import com.github.chengyuxing.excel.type.HeaderConfig;
import com.healthmarketscience.jackcess.Column;
import com.healthmarketscience.jackcess.Row;
import com.healthmarketscience.jackcess.Table;
import com.healthmarketscience.jackcess.*;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.junit.BeforeClass;
import org.junit.Test;

import java.io.File;
import java.io.IOException;
import java.nio.file.Paths;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.*;
import java.util.stream.Collectors;
import java.util.stream.Stream;

public class Tests {

    @Test
    public void ListTest() throws Exception {
        String[] names = new String[10];
        Arrays.fill(names, "___");
        names[5] = "A";
        System.out.println(Arrays.toString(names));
    }

    @Test
    public void AccessTest() throws IOException {
        Database db = DatabaseBuilder.open(new File("/Users/chengyuxing/test/my.mdb"));
        Table table = db.getTable("user");
        List<String> fields = table.getColumns().stream().map(Column::getName).collect(Collectors.toList());
        Row row;
        while ((row = table.getNextRow()) != null) {
            for (String field : fields) {
                System.out.print(row.get(field) + ",");
            }
            System.out.println();
        }
    }

    @Test
    public void createAccessTable() throws Exception {
        Database db = DatabaseBuilder.create(Database.FileFormat.V2016, new File("/Users/chengyuxing/test/my.mdb"));
        Table table = new TableBuilder("user")
                .addColumn(new ColumnBuilder("id").setType(DataType.LONG).setAutoNumber(true))
                .addColumn(new ColumnBuilder("name").setType(DataType.TEXT))
                .addColumn(new ColumnBuilder("address").setType(DataType.TEXT))
                .toTable(db);
        for (int i = 0; i < 100; i++) {
            table.addRow(Column.AUTO_NUMBER, "cyx" + i, "云南省昆明市");
        }
    }

    @Test
    public void arrHeader() throws Exception {
        CellRangeAddress cellAddresses = new CellRangeAddress(1, 1, 1, 3);
        System.out.println(cellAddresses.formatAsString());
        CellRangeAddress format = CellRangeAddress.valueOf("C5:C5");
        System.out.println(format.getFirstColumn());
        System.out.println(format.getLastColumn());
        System.out.println(format.getFirstRow());
        System.out.println(format.getLastRow());
    }

    @Test
    public void test1() throws Exception {
        List<Map<String, Object>> list2 = new ArrayList<>();
        Map<String, Object> map = new HashMap<>();
        map.put("name", "chengyuxing");
        map.put("age", 21);
        map.put("address", "kunming");

        Map<String, Object> map1 = new HashMap<>();
        map1.put("name", "chengyuxing3");
        map1.put("age", 29);
        map1.put("address", "kunming");

        Map<String, Object> map2 = new HashMap<>();
        map2.put("name", "chengyuxing2");
        map2.put("age", 22);
        map2.put("address", "kunming");

        list2.add(map);
        list2.add(map2);
        list2.add(map1);

        ExcelWriter writer = Excels.writer();

        CellStyle center = writer.createStyle();
        center.setAlignment(HorizontalAlignment.CENTER);
        center.setVerticalAlignment(VerticalAlignment.CENTER);

        CellStyle seaBlue = writer.createStyle();
        ExcelUtils.setForeground(seaBlue, new FillGround(IndexedColors.LIGHT_ORANGE, FillPatternType.SOLID_FOREGROUND));
        ExcelUtils.setBorder(seaBlue, new Border(BorderStyle.THIN, IndexedColors.GREY_25_PERCENT));
        seaBlue.setAlignment(HorizontalAlignment.CENTER);
        seaBlue.setVerticalAlignment(VerticalAlignment.CENTER);

        HeaderConfig header = HeaderConfig.builder()
                .addColumn("学生信息统计表", CellRangeAddress.valueOf("A1:C2"), null)
                .addColumn("姓名", "name", CellRangeAddress.valueOf("A3:A4"), center)
                .addColumn("其他信息", CellRangeAddress.valueOf("B3:C3"), center)
                .addColumn("年龄", "age", CellRangeAddress.valueOf("B4:B4"), null)
                .addColumn("地址", "address", CellRangeAddress.valueOf("H4:H4"), null);

        SheetConfig sheet = SheetConfig.of("SheetC",
                list2.stream().map(DataRow::ofMap).collect(Collectors.toList()),
                header);
        sheet.configureDefaultHeaderStyle(seaBlue);

        writer.add(sheet).writeTo("/Users/chengyuxing/Downloads/datarow2");
    }

    static final List<Map<String, Object>> list = new ArrayList<>();

    @BeforeClass
    public static void init() {
        for (int i = 0; i < 10; i++) {
            Map<String, Object> row = new HashMap<>();
            row.put("姓名", "chengyuxing");
            row.put("编号", i);
            row.put("c", Math.random() * 1000);
            row.put("d", LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss")));
            row.put("城市", "昆明市");
            row.put("f", i % 3 == 0 ? "" : "ok");
            list.add(row);
        }
    }

    @Test
    public void writeTest2() throws IOException {
        ExcelWriter writer = Excels.bigWriter();
        HeaderConfig header = HeaderConfig.builder()
                .addColumn("表格1", null, null)
                .addColumn("测试者", "姓名", null, null)
                .addColumn("时间", "d", null, null);
        SheetConfig sheet = SheetConfig.of("Sheet1", list.stream().map(DataRow::ofMap).collect(Collectors.toList()), header);
        writer.add(sheet).writeTo("/Users/chengyuxing/Downloads/aaaa");
    }

    @Test
    public void writeTest() throws Exception {

        ExcelWriter writer = Excels.writer();

        CellStyle danger = writer.createStyle();
        ExcelUtils.setBorder(danger, new Border(BorderStyle.DOUBLE, IndexedColors.RED));

        CellStyle warning = writer.createStyle();
        ExcelUtils.setBorder(warning, new Border(BorderStyle.DOUBLE, IndexedColors.GREEN));

        CellStyle bold = writer.createStyle();
        Font font = writer.createFont();
        font.setBold(true);
        font.setItalic(true);
        bold.setFont(font);

        CellStyle center = writer.createStyle();
        center.setAlignment(HorizontalAlignment.CENTER);
        center.setVerticalAlignment(VerticalAlignment.CENTER);

        HeaderConfig header = HeaderConfig.builder()
                .addColumn("随机数据统计表", CellRangeAddress.valueOf("A1:G2"), center)
                .addColumn("日期时间", "d", CellRangeAddress.valueOf("A3"), null)
                .addColumn("序号", "编号", null, null)
                .addColumn("分数", "c", null, null)
                .addColumn("所在城市", "城市", null, null)
                .addColumn("测试者", "姓名", null, null)
                .addColumn("状态", "f", null, null)
                .addColumn("公式列", "{{([c]+[编号])/3}}", null, null);

        List<DataRow> data = list.stream().map(DataRow::ofMap).collect(Collectors.toList());
        SheetConfig sheetConfig = SheetConfig.of("sheet100", data, header);
        sheetConfig.configureDefaultHeaderStyle(bold);
        sheetConfig.configureDataCellAttributes((row, key, coord) -> {
            // c字段大于700则添加红框
            if (key.equals("c") && (double) row.get("c") > 700) {
                CellAttributes attr = new CellAttributes();
                attr.configureStyle(danger);
                return attr;
            }
            // 第一行和第五行添加绿框
            if (coord.getX() == 0 || coord.getX() == 5) {
                CellAttributes attr = new CellAttributes();
                attr.configureStyle(warning);
                return attr;
            }
            return null;
        });
        writer.add(sheetConfig).writeTo("/Users/chengyuxing/Downloads/sxxx2");
    }

    @Test
    public void readTest() throws Exception {
        String[] names = new String[]{"name", "age", "address", "1", "2", "3"};
        try (Stream<DataRow> stream = Excels.reader(Paths.get("/Users/chengyuxing/test/datarow2.xlsx"))
                .sheetAt(1) // 指定读取第几个sheet
//                .namedHeaderAt(0) // 指定表头在哪一行
                .fieldMap(names)    //翻译表头填充字段
                .stream()) {
            stream.peek(d -> d.removeIf((k, v) -> v == null || v.equals("")))
                    .forEach(System.out::println);
        }
    }

    @Test
    public void mc() throws Exception {
        try (ExcelWriter writer = Excels.writer()) {
            List<DataRow> rows = Stream.iterate(0, i -> i + 1)
                    .limit(100)
                    .map(i -> DataRow.of("id", i, "name", "cyx_" + i, "address", "昆明市" + i))
                    .collect(Collectors.toList());
            SheetConfig sheet = SheetConfig.of("sheet1", rows);

            CellStyle center = writer.createStyle();
            center.setAlignment(HorizontalAlignment.CENTER);
            center.setVerticalAlignment(VerticalAlignment.CENTER);

            ExcelUtils.setBorder(center, new Border(BorderStyle.DOUBLE, IndexedColors.GREEN));

            sheet.configureDataCellAttributes((d, f, c) -> {
                CellAttributes attr = new CellAttributes();
                if (f.equals("id") && Objects.equals(14, d.get("id"))) {
                    int start = c.getX() + 1;
                    attr.setCellRangeAddress(new CellRangeAddress(start, start + 5, 0, 2).formatAsString());
                    attr.configureStyle(center);
                }
                return attr;
            });
            writer.add(sheet).writeTo(Paths.get("/Users/chengyuxing/Downloads/a.xlsx"));
        }
    }

    @Test
    public void testFormula() throws Exception {
        try (ExcelWriter writer = Excels.writer()) {
            DataRow row = DataRow.of("name", "cyx", "math", 22, "phy", 87, "score", "{{SUM(B1:C1)}}");
            writer.add(SheetConfig.of("Sheet1", Collections.singletonList(row)))
                    .writeTo("/Users/chengyuxing/Downloads/abcde.xlsx");
        }
    }

    @Test
    public void testFormula2() throws Exception {
        try (BigExcelLineWriter writer = Excels.bigLineWriter()) {
            DataRow row = DataRow.of("name", "cyx", "math", 22, "phy", 87, "score", "{{SUM(B1:C1)}}");
            Sheet sheet = writer.createSheet("Sheet1");
            writer.addRow(sheet, row.values());
            writer.writeTo("/Users/chengyuxing/Downloads/abcdef.xlsx");
        }
    }

    @Test
    public void testA() throws JsonProcessingException {
        ObjectMapper JSON = new ObjectMapper();

        HeaderConfig header = HeaderConfig.builder()
                .addColumn("2026综合年度报表", new CellRangeAddress(0, 1, 0, 9), null)
                .addColumn("年龄", "age", new CellRangeAddress(2, 2, 0, 0), null)
                .addColumn("姓名", "name", null, null)
                .addColumn("家庭住址", "address", null, null);

        System.out.println(header);
        System.out.println(JSON.writeValueAsString(header));
    }

    @Test
    public void testB() throws JsonProcessingException {
        ObjectMapper JSON = new ObjectMapper();
        List<HeaderConfig.DataNode> nodes = new ArrayList<>();
        HeaderConfig.DataNode title = HeaderConfig.DataNode.of("title", null, "2026综合年度报表");
        HeaderConfig.DataNode age = HeaderConfig.DataNode.of("age", "title", "年龄", "age");
        HeaderConfig.DataNode address = HeaderConfig.DataNode.of("address", "title", "家庭住址", "address");
        HeaderConfig.DataNode name = HeaderConfig.DataNode.of("name", "title", "姓名", "name");
        nodes.add(title);
        nodes.add(age);
        nodes.add(address);
        nodes.add(name);

        Tree<HeaderConfig.DataNode, String> tree = new Tree<>(nodes);
        HeaderConfig header = HeaderConfig.ofTree(tree);
        String json = JSON.writeValueAsString(header);
        System.out.println(json);
        HeaderConfig headerFromJson = JSON.readValue(json, HeaderConfig.class);
        System.out.println(headerFromJson);
        System.out.println(JSON.writeValueAsString(tree.toFlat()));
    }
}
