package br.com.rcrios;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;

import org.apache.poi.xwpf.usermodel.XWPFPicture;
import org.apache.poi.xwpf.usermodel.XWPFPictureData;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

public class DocxPictureUtils {

    private static final Logger logger = LoggerFactory.getLogger(DocxPictureUtils.class);
    
    // Hides utility class constructor
    private DocxPictureUtils() {
        // Do nothing
    }

    public static String processPicture(XWPFPicture picture, String outputDir) {
        return String.format("![%s](%s)", picture.getPictureData().getFileName(), persistPicture(picture.getPictureData(), Path.of(outputDir)));
    }

    private static String persistPicture(XWPFPictureData pictureData, Path outputDir) {
        // Linked/external pictures may not have embedded binary data
        if (pictureData == null) {
                return "ERROR: EMPTY PICTURE DATA!";
        }

        Path targetFile = outputDir.resolve(createUniqueFilename(pictureData));

        logger.debug("Persisting picture to: {}", targetFile);

        try {
            Files.write(targetFile, pictureData.getData());
        } catch (IOException e) {
            logger.error("Failed to persist picture data to file: {}", targetFile, e);
            return "ERROR: FAILED TO PERSIST PICTURE DATA!";
        }

        return targetFile.toString();
    }

    private static String createUniqueFilename(XWPFPictureData pictureData) {
        String originalFilename = pictureData.getFileName();

        String baseName = originalFilename.substring(0, originalFilename.lastIndexOf("."));
        String extension = originalFilename.substring(originalFilename.lastIndexOf("."));

        return baseName + "_" + System.nanoTime() + extension;
    }
}
