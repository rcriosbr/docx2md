package br.com.rcrios;

import java.util.ArrayList;
import java.util.List;
import java.util.Properties;

import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFPicture;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

public class MarkdownConverter {

    private static final Logger logger = LoggerFactory.getLogger(MarkdownConverter.class);

    // Hides utility class constructor
    private MarkdownConverter() {
        // Do nothing
    }

    public static String processParagraph(XWPFParagraph docxParagraph, String outputDir, Properties props) {
        if (docxParagraph == null || docxParagraph.isEmpty()) {
            logger.info("The 'docxParagraph' argument (XWPFParagraph) is null or empty. Returning an empty string.");
            return "";
        }

        StringBuilder mdParagraph = new StringBuilder();

        mdParagraph.append(paragraphConverter(docxParagraph, outputDir, props));
        mdParagraph.append("  "); // https://www.markdownguide.org/basic-syntax/#line-breaks
        mdParagraph.append(System.lineSeparator());

        return mdParagraph.toString();
    }

    private static String paragraphConverter(XWPFParagraph docxParagraph, String outputDir, Properties props) {
        StringBuilder paragraph = new StringBuilder();

        paragraph.append(mdHeadingConverter(docxParagraph.getStyle(), props));

        for (XWPFRun run : docxParagraph.getRuns()) {
            List<XWPFPicture> embeddedPictures = run.getEmbeddedPictures();

            if (!embeddedPictures.isEmpty()) {
                logger.trace("Paragraph has {} embedded picture(s)", embeddedPictures.size());
                
                embeddedPictures.forEach(picture -> {
                    paragraph.append(DocxPictureUtils.processPicture(picture, outputDir));
                    paragraph.append(System.lineSeparator());
                });
            }

            String text = run.text();
            if (text == null || text.isEmpty()) {
                continue;
            }

            String marker = (run.isBold() && run.isItalic()) ? "***"
                    : (run.isBold() ? "**" : (run.isItalic() ? "*" : ""));

            paragraph.append(marker).append(text).append(marker);

        }

        return paragraph.toString();
    }

    /**
     * Converts DOCX heading styles to Markdown heading syntax based on provided
     * properties.
     * 
     * In general, DOCX heading styles are named "Heading1", "Heading2", etc, but
     * since users can customize styles names, we allow for flexible mapping.
     *
     * @param style The DOCX paragraph style.
     * @param props The properties containing the mapping of DOCX styles to Markdown
     *              headings.
     * @return The corresponding Markdown heading syntax or an empty string if no
     *         match is found.
     */
    private static String mdHeadingConverter(String style, Properties props) {
        if (style == null || props == null || props.isEmpty()) {
            return "";
        }

        return switch (style) {
            case String s when s.contains(props.getProperty("md.heading.1")) -> "# ";
            case String s when s.contains(props.getProperty("md.heading.2")) -> "## ";
            case String s when s.contains(props.getProperty("md.heading.3")) -> "### ";
            case String s when s.contains(props.getProperty("md.heading.4")) -> "#### ";
            case String s when s.contains(props.getProperty("md.heading.5")) -> "##### ";
            case String s when s.contains(props.getProperty("md.heading.6")) -> "###### ";
            default -> "";
        };
    }

    public static String processTable(XWPFTable docxTable) {
        if (docxTable == null || docxTable.getRows().isEmpty()) {
            logger.info("The 'docxTable' argument (XWPFTable) is null or empty. Returning an empty string.");
            return "";
        }

        boolean hasHeader = DocxTableUtils.hasHeaderRow(docxTable);

        List<List<String>> rows = new ArrayList<>();

        for (XWPFTableRow row : docxTable.getRows()) {
            List<String> cells = new ArrayList<>();
            for (XWPFTableCell cell : row.getTableCells()) {
                String cellText = cell.getText();
                cellText = cellText.replaceAll("\\s+", " ").trim();
                cellText = cellText.replace("|", "\\|");
                cells.add(cellText);
            }
            rows.add(cells);
        }

        int colCount = rows.stream().mapToInt(List::size).max().orElse(0);

        for (List<String> row : rows) {
            while (row.size() < colCount) {
                row.add("");
            }
        }

        return mdTableGenerator(rows, colCount, hasHeader);
    }

    private static String mdTableGenerator(List<List<String>> rows, int colCount, boolean hasHeader) {
        StringBuilder table = new StringBuilder();

        int firstRow = 0;

        if (hasHeader) {
            table.append("| ");
            table.append(String.join(" | ", rows.get(firstRow)));
            table.append(" |").append(System.lineSeparator());

            table.append("|");
            for (int i = 0; i < colCount; i++) {
                table.append(" --- ");
                if (i < colCount - 1) {
                    table.append("|");
                }
            }
            table.append("|").append(System.lineSeparator());

            firstRow = 1;
        }

        for (int r = firstRow; r < rows.size(); r++) {
            table.append("| ");
            table.append(String.join(" | ", rows.get(r)));
            table.append(" |").append(System.lineSeparator());
        }

        return table.toString();
    }
}
