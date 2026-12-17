package br.com.rcrios;

import java.io.FileInputStream;
import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Properties;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

public class Main {

    private static final Logger logger = LoggerFactory.getLogger(Main.class);

    public static void main(String[] args) {
        logger.debug("Starting docx2md...");
        long start = System.currentTimeMillis();

        if (args == null || args.length < 3) {
            logger.error(
                    "Please provide the path to the input DOCX file and the output Markdown file as command-line arguments. Example: java -jar docx2md.jar app.properties input.docx output.md");
            return;
        }

        Properties props = new Properties();

        logger.debug("Loading properties from '{}'", args[0]);
        try (FileInputStream fis = new FileInputStream(args[0])) {
            props.load(fis);
            logger.debug("Loaded {} properties.", props.size());
        } catch (Exception e) {
            logger.error("Could not load the properties file: {}", e.getMessage());
        }

        try {
            Path outputPath = Path.of(args[2]).resolve(Path.of(args[1]).getFileName() + ".md");
            logger.debug("Will write the results to '{}'", outputPath);

            DocxParser docxParser = new DocxParser();            
            Files.writeString(outputPath, docxParser.parse(args[1], args[2], props));
        } catch (IOException e) {
            logger.error("Could not write the result: {}", e.getMessage());
        }

        long elapsedMillis = System.currentTimeMillis() - start;
        
        logger.info("Finished docx2md execution in {} ms", elapsedMillis);
    }
}