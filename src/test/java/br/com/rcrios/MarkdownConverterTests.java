package br.com.rcrios;

import static org.junit.jupiter.api.Assertions.assertEquals;

import java.io.IOException;
import java.util.Properties;

import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.CTTrPr;

public class MarkdownConverterTests {

    private Properties loadProperties() {
        Properties props = new Properties();
        props.setProperty("md.heading.1", "Heading1");
        props.setProperty("md.heading.2", "Heading2");
        props.setProperty("md.heading.3", "Heading3");
        props.setProperty("md.heading.4", "Heading4");
        props.setProperty("md.heading.5", "Heading5");
        props.setProperty("md.heading.6", "Heading6");
        return props;
    }
    
    private XWPFTable createSampleTable() {
        XWPFDocument doc = new XWPFDocument();

        XWPFTable table = doc.createTable(4, 3);

        XWPFTableRow headerRow = table.getRow(0);
        headerRow.getCell(0).setText("Nombre");
        headerRow.getCell(1).setText("Edad");
        headerRow.getCell(2).setText("Ciudad");

        CTTrPr trPr = headerRow.getCtRow().addNewTrPr();
        trPr.addNewTblHeader();

        XWPFTableRow row1 = table.getRow(1);
        row1.getCell(0).setText("Paco");
        row1.getCell(1).setText("30");
        row1.getCell(2).setText("Madrid");

        XWPFTableRow row2 = table.getRow(2);
        row2.getCell(0).setText("Pepe");
        row2.getCell(1).setText("25");
        row2.getCell(2).setText("Toledo");

        XWPFTableRow row3 = table.getRow(3);
        row3.getCell(0).setText("Loli");

        try {
            doc.close();
        } catch (IOException e) {
            e.printStackTrace();
        }

        return table;
    }

    
    void processParagraphWithInvalidArguments() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            //assertEquals("", MarkdownConverter.processParagraph(null, null));

            XWPFParagraph p = doc.createParagraph();
            //assertEquals("", MarkdownConverter.processParagraph(p, null));

            Properties props = new Properties();
            //assertEquals("", MarkdownConverter.processParagraph(p, props));
        }
    }

    
    void processParagraphStyle() throws Exception {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFParagraph p = doc.createParagraph();
            Properties props = loadProperties();

            p.setStyle("Heading1");
            //assertEquals("# "+System.lineSeparator(), MarkdownConverter.processParagraph(p, props));

            p.setStyle("Heading2");
            //assertEquals("## ", MarkdownConverter.processParagraph(p, props));

            p.setStyle("Heading3");
            //assertEquals("### ", MarkdownConverter.processParagraph(p, props));

            p.setStyle("Heading4");
            //assertEquals("#### ", MarkdownConverter.processParagraph(p, props));

            p.setStyle("Heading5");
            //assertEquals("##### ", MarkdownConverter.processParagraph(p, props));

            p.setStyle("Heading6");
            //assertEquals("###### ", MarkdownConverter.processParagraph(p, props));

            p.setStyle("Lorem");
            //assertEquals("", MarkdownConverter.processParagraph(p, props));

            p.setStyle(null);
            //assertEquals("", MarkdownConverter.processParagraph(p, props));
        }
    }

    @Test
    void processTableWithInvalidArguments() throws Exception {
        assertEquals("", MarkdownConverter.processTable(null));

        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFTable emptyTable = doc.createTable();
            emptyTable.removeRow(0);
            assertEquals("", MarkdownConverter.processTable(emptyTable));
        }
    }

    @Test
    void processTableSuccess() {
        XWPFTable table = createSampleTable();

        String markdown = MarkdownConverter.processTable(table);

        String expected = """
                | Nombre | Edad | Ciudad |
                | --- | --- | --- |
                | Paco | 30 | Madrid |
                | Pepe | 25 | Toledo |
                | Loli |  |  |
                """.stripIndent();

        assertEquals(expected, markdown);
    }

    @Test
    void processTableWithoutheader() {
        XWPFTable table = createSampleTable();
        table.removeRow(0);

        String markdown = MarkdownConverter.processTable(table);

        String expected = """
                | Paco | 30 | Madrid |
                | Pepe | 25 | Toledo |
                | Loli |  |  |
                """.stripIndent();

        assertEquals(expected, markdown);
    }

    @Test
    void convertsParagraph() throws IOException {
        try (XWPFDocument doc = new XWPFDocument()) {
            XWPFParagraph paragraph = doc.createParagraph();

            XWPFRun normalRun1 = paragraph.createRun();
            normalRun1.setText("This sentence has a ");

            XWPFRun boldRun = paragraph.createRun();
            boldRun.setText("bold");
            boldRun.setBold(true);

            XWPFRun normalRun2 = paragraph.createRun();
            normalRun2.setText(" word.");

            //assertEquals("This sentence has a **bold** word.", MarkdownConverter.processParagraph(paragraph, null));

            XWPFRun normalRun3 = paragraph.createRun();
            normalRun3.setText(" And an ");

            XWPFRun italicRun = paragraph.createRun();
            italicRun.setText("italic");
            italicRun.setItalic(true);

            XWPFRun normalRun4 = paragraph.createRun();
            normalRun4.setText(" word.");

            //assertEquals("This sentence has a **bold** word. And an *italic* word.",
                    //MarkdownConverter.processParagraph(paragraph, null));

            XWPFRun normalRun5 = paragraph.createRun();
            normalRun5.setText(" And also a ");

            XWPFRun boldItalicRun = paragraph.createRun();
            boldItalicRun.setText("bold and italic");
            boldItalicRun.setBold(true);
            boldItalicRun.setItalic(true);

            XWPFRun normalRun6 = paragraph.createRun();
            normalRun6.setText(" text.");

            //assertEquals(
                    //"This sentence has a **bold** word. And an *italic* word. And also a ***bold and italic*** text.",
                    //MarkdownConverter.processParagraph(paragraph, null));
        }
    }
}
