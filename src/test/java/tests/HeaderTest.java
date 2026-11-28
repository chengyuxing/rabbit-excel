package tests;

import com.fasterxml.jackson.databind.ObjectMapper;
import com.github.chengyuxing.common.tree.Tree;
import com.github.chengyuxing.excel.type.HeaderConfig;
import org.junit.Test;

import java.util.Arrays;
import java.util.Collections;
import java.util.stream.Collectors;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;

public class HeaderTest {
    @Test
    public void laysOutMultipleRootsWithUnevenDepth() {
        Tree<HeaderConfig.DataNode, String> tree = new Tree<>(Arrays.asList(
                node("name", null, "Name", "name"),
                node("math", "scores", "Math", "math"),
                node("scores", null, "Scores", null),
                node("science", "scores", "Science", null),
                node("physics", "science", "Physics", "physics"),
                node("chemistry", "science", "Chemistry", "chemistry"),
                node("note", null, "Note", null)));

        HeaderConfig header = HeaderConfig.ofTree(tree);

        assertEquals(Arrays.asList("A1:A3", "B1:D1", "B2:B3", "C2:D2", "C3", "D3", "E1:E3"),
                header.getColumns().stream().map(HeaderConfig.Column::getAddress).collect(Collectors.toList()));
        assertEquals(Arrays.asList("Name", "Scores", "Math", "Science", "Physics", "Chemistry", "Note"),
                header.getColumns().stream().map(HeaderConfig.Column::getText).collect(Collectors.toList()));
        assertEquals(Arrays.asList("name", "#1#", "math", "#3#", "physics", "chemistry", "#6#"),
                header.getColumns().stream().map(HeaderConfig.Column::getField).collect(Collectors.toList()));
        assertEquals(2, header.getMaxRowIndex());
        assertEquals(4, header.getMaxColumnIndex());
    }

    @Test
    public void buildsAnEmptyHeaderForAnEmptyTree() {
        HeaderConfig header = HeaderConfig.ofTree(new Tree<HeaderConfig.DataNode, String>(Collections.emptyList()));

        assertTrue(header.checkEmpty());
        assertEquals(-1, header.getMaxRowIndex());
        assertEquals(-1, header.getMaxColumnIndex());
    }

    @Test
    public void roundTripsTreeHeaderThroughJson() throws Exception {
        HeaderConfig header = HeaderConfig.ofTree(new Tree<>(Arrays.asList(
                HeaderConfig.DataNode.of("group", null, "Group"),
                HeaderConfig.DataNode.of("leaf", "group", "Leaf", "field"))));
        ObjectMapper mapper = new ObjectMapper();

        HeaderConfig restored = mapper.readValue(mapper.writeValueAsString(header), HeaderConfig.class);

        assertEquals(1, restored.getMaxRowIndex());
        assertEquals(0, restored.getMaxColumnIndex());
        assertEquals(Arrays.asList("A1", "A2"),
                restored.getColumns().stream().map(HeaderConfig.Column::getAddress).collect(Collectors.toList()));
        assertEquals("field", restored.getColumns().get(1).getField());
    }

    private static HeaderConfig.DataNode node(String id, String parentId, String text, String field) {
        return HeaderConfig.DataNode.of(id, parentId, text, field);
    }
}
