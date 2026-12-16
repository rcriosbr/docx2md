package br.com.rcrios;

import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTblLook;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTblPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTrPr;

class DocxTableUtilsTests {

    @Test
    void returnsFalseForNullOrEmptyTable() throws Exception {
        assertFalse(DocxTableUtils.hasHeaderRow(null));

        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable emptyTable = doc.createTable();
            emptyTable.removeRow(0);
            assertFalse(DocxTableUtils.hasHeaderRow(emptyTable));
        }
    }

    @Test
    void detectsExplicitTblHeaderProperty() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            // Set <w:tblHeader/> with default (null) val -> evaluates to true in OOXML
            CTTrPr trPr = table.getRow(0).getCtRow().addNewTrPr();
            trPr.addNewTblHeader();

            assertTrue(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void detectsExplicitTableStylingProperty() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);

            CTTblPr tblPr = table.getCTTbl().getTblPr();
            tblPr.setTblLook(null);
            assertFalse(DocxTableUtils.hasHeaderRow(table));

            CTTblLook tblLook = tblPr.addNewTblLook();
            tblLook.setFirstRow("0");
            tblPr.setTblLook(tblLook);

            assertFalse(DocxTableUtils.hasHeaderRow(table));

            tblLook.setFirstRow("1");
            tblPr.setTblLook(tblLook);
   
            assertTrue(DocxTableUtils.hasHeaderRow(table));          
        }
    }

    @Test
    void ignoresNullOrExplicitTblHeaderSetToFalse() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            CTTrPr trPr = table.getRow(0).getCtRow().addNewTrPr();
            trPr.addNewTblHeader().setVal("false");

            assertFalse(DocxTableUtils.hasHeaderRow(table));

            table.getRow(0).getCtRow().setTrPr(null);

            assertFalse(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void detectsManuallyBoldedFirstRow() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            setCellText(table.getRow(0).getCell(0), "Name", true);
            setCellText(table.getRow(0).getCell(1), "Role", true);
            setCellText(table.getRow(1).getCell(0), "Alice", false);
            setCellText(table.getRow(1).getCell(1), "Engineer", false);

            assertTrue(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void detectsManuallyShadedFirstRow() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            table.getRow(0).getCell(0).setColor("D9E1F2");
            table.getRow(0).getCell(1).setColor("D9E1F2");

            assertTrue(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void ignoresWhiteOrAutoCellShading() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            table.getRow(0).getCell(0).setColor("FFFFFF");
            table.getRow(0).getCell(1).setColor("auto");

            assertFalse(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void returnsFalseWhenOnlyPartOfFirstRowIsBold() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            setCellText(table.getRow(0).getCell(0), "Bold Cell", true);
            setCellText(table.getRow(0).getCell(1), "Plain Cell", false);

            assertFalse(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void returnsFalseWhenSecondRowHasIdenticalBoldAndShading() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 2, 2);
            clearTblLook(table);

            for (int r = 0; r < 2; r++) {
                for (int c = 0; c < 2; c++) {
                    XWPFTableCell cell = table.getRow(r).getCell(c);
                    cell.setColor("EDEDED");
                    setCellText(cell, "Cell " + r + "-" + c, true);
                }
            }

            assertFalse(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void returnsFalseForPlainUnstyledTable() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 3, 2);
            clearTblLook(table);

            assertFalse(DocxTableUtils.hasHeaderRow(table));
        }
    }

    @Test
    void returnsFalseForTableWithRowWithoutCells() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable table = createPlainTable(doc, 1, 1);
            clearTblLook(table);

            table.getRow(0).getCell(0).setText(null);
            assertFalse(DocxTableUtils.hasHeaderRow(table));

            table.getRow(0).getCell(0).setText(" ");
            assertFalse(DocxTableUtils.hasHeaderRow(table));

            table.getRow(0).removeCell(0);
            assertFalse(DocxTableUtils.hasHeaderRow(table));
        }
    }

    // --- Helper Methods ---

    private XWPFTable createPlainTable(XWPFDocument doc, int rows, int cols) {
        XWPFTable table = doc.createTable(rows, cols);
        for (int r = 0; r < rows; r++) {
            XWPFTableRow row = table.getRow(r);
            for (int c = 0; c < cols; c++) {
                setCellText(row.getCell(c), "Value " + r + "," + c, false);
            }
        }
        return table;
    }

    private void clearTblLook(XWPFTable table) {
        CTTblPr tblPr = table.getCTTbl().getTblPr();
        if (tblPr != null && tblPr.isSetTblLook()) {
            tblPr.unsetTblLook();
        }
    }

    private void setCellText(XWPFTableCell cell, String text, boolean bold) {
        // Remove default empty paragraphs to ensure clean run state
        while (cell.getParagraphs().size() > 0) {
            cell.removeParagraph(0);
        }
        XWPFParagraph p = cell.addParagraph();
        XWPFRun run = p.createRun();
        run.setText(text);
        run.setBold(bold);
    }
}
