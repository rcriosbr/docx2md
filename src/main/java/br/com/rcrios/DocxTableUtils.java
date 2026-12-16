package br.com.rcrios;

import java.util.List;

import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTOnOff;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTblLook;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTblPr;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTrPr;

public class DocxTableUtils {

    // Hides utility class constructor
    private DocxTableUtils() {
        // Do nothing
    }

    public static boolean hasHeaderRow(XWPFTable table) {
        if (table == null || table.getRows().isEmpty()) {
            return false;
        }

        XWPFTableRow firstRow = table.getRow(0);

        // 1. Explicit <w:tblHeader/> property on the first row
        CTTrPr trPr = firstRow.getCtRow().getTrPr();
        if (trPr != null && trPr.sizeOfTblHeaderArray() > 0) {
            CTOnOff tblHeader = trPr.getTblHeaderArray(0);
            if (isOnOffTrue(tblHeader.getVal())) {
                return true;
            }
        }

        // 2. Table style "Header Row" formatting (<w:tblLook w:firstRow="1"/>)
        CTTblPr tblPr = table.getCTTbl().getTblPr();
        if (tblPr != null && tblPr.isSetTblLook()) {
            CTTblLook tblLook = tblPr.getTblLook();
            if (tblLook.isSetFirstRow() && isOnOffTrue(tblLook.getFirstRow())) {
                return true;
            }
        }

        // 3. Heuristic fallback: Check for manual bolding or background shading
        return isVisuallyStyledAsHeader(table);
    }

    private static boolean isVisuallyStyledAsHeader(XWPFTable table) {
        List<XWPFTableCell> cells = table.getRow(0).getTableCells();
        if (cells.isEmpty()) {
            return false;
        }

        int nonEmptyCells = 0;
        int styledCells = 0;

        for (XWPFTableCell cell : cells) {
            String text = cell.getText();
            if (text == null || text.trim().isEmpty()) {
                continue;
            }
            nonEmptyCells++;

            boolean hasShading = hasBackgroundColor(cell);
            boolean isBold = isCellTextBold(cell);

            if (hasShading || isBold) {
                styledCells++;
            }
        }

        // Require at least one non-empty cell and all non-empty cells to be styled
        if (nonEmptyCells == 0 || styledCells < nonEmptyCells) {
            return false;
        }

        // Avoid false positives if the entire table is bold/shaded (e.g., 1-row layout
        // tables or uniform styling)
        if (table.getNumberOfRows() > 1) {
            XWPFTableRow secondRow = table.getRow(1);
            boolean secondRowAlsoBold = secondRow.getTableCells().stream()
                    .filter(c -> c.getText() != null && !c.getText().trim().isEmpty())
                    .allMatch(DocxTableUtils::isCellTextBold);
            boolean secondRowAlsoShaded = secondRow.getTableCells().stream()
                    .filter(c -> c.getText() != null && !c.getText().trim().isEmpty())
                    .allMatch(DocxTableUtils::hasBackgroundColor);

            if (secondRowAlsoBold && secondRowAlsoShaded) {
                return false;
            }
        }

        return true;
    }

    private static boolean hasBackgroundColor(XWPFTableCell cell) {
        String color = cell.getColor();
        return color != null && !color.equalsIgnoreCase("auto") && !color.equalsIgnoreCase("FFFFFF");
    }

    private static boolean isCellTextBold(XWPFTableCell cell) {
        boolean hasText = false;
        for (XWPFParagraph paragraph : cell.getParagraphs()) {
            for (XWPFRun run : paragraph.getRuns()) {
                String runText = run.text();
                if (runText != null && !runText.trim().isEmpty()) {
                    hasText = true;
                    if (!run.isBold()) {
                        return false; // Every non-empty run in the cell must be bold
                    }
                }
            }
        }
        return hasText;
    }

    private static boolean isOnOffTrue(Object val) {
        // Missing val attributes and all OOXML on-value spellings evaluate to true.
        if (val == null) {
            return true;
        }
        if (val instanceof Number number) {
            return number.intValue() == 1;
        }

        String text = val.toString().toLowerCase();
        return switch (text) {
            case "true", "on", "1", "x_1", "int_on", "int_x_1" -> true;
            default -> false;
        };
    }
}
