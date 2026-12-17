package br.com.rcrios;

import java.io.FileInputStream;
import java.util.List;
import java.util.Properties;

import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

public class DocxParser {

    private static final Logger logger = LoggerFactory.getLogger(DocxParser.class);

    public String parse(String docxPath, String outputDir, Properties props) {
        logger.debug("Parsing DOCX file: {}", docxPath);

        StringBuilder parsedDocx = new StringBuilder();

        try (FileInputStream fis = new FileInputStream(docxPath);
                XWPFDocument docx = new XWPFDocument(fis)) {

            List<IBodyElement> elements = docx.getBodyElements();
            for (IBodyElement element : elements) {
                logger.trace("Processing a {}", element.getElementType());

                if (element instanceof XWPFParagraph p) {
                    parsedDocx.append(MarkdownConverter.processParagraph(p, outputDir, props));
                } else if (element instanceof XWPFTable t) {
                    parsedDocx.append(MarkdownConverter.processTable(t));
                } else {
                    parsedDocx.append(element.toString());
                }
            }
        } catch (Exception e) {
            logger.error("It was not possible to parse the provided docx.", e);
        }

        return parsedDocx.toString();
    }
}
