package com.example.converter;

import java.awt.Color;
import java.awt.Dimension;
import java.awt.Graphics2D;
import java.awt.Rectangle;
import java.awt.image.BufferedImage;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.OutputStream;
import java.nio.file.Files;
import java.util.List;
import java.util.concurrent.TimeUnit;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.pdmodel.PDPage;
import org.apache.pdfbox.pdmodel.PDPageContentStream;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.graphics.image.LosslessFactory;
import org.apache.pdfbox.pdmodel.graphics.image.PDImageXObject;
import org.apache.poi.hslf.usermodel.HSLFSlide;
import org.apache.poi.hslf.usermodel.HSLFSlideShow;
import org.apache.poi.sl.usermodel.SlideShow;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFSlide;
import org.docx4j.Docx4J;
import org.docx4j.convert.out.FOSettings;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;

public class Converter {
    public Converter() {
    }

    public static File convertToPdf(File input) throws Exception {
        String name = input.getName().toLowerCase();
        if (name.endsWith(".pptx")) {
            return pptToPdf(input);
        } else if (name.endsWith(".ppt")) {
            // Legacy binary PPT — render via POI/HSLF as before
            return pptToPdf(input);
        } else if (name.endsWith(".docx")) {
            return docxToPdf(input);
        } else if (name.endsWith(".doc")) {
            // Legacy binary DOC — convert via LibreOffice headless
            return legacyDocToPdf(input);
        } else {
            throw new IllegalArgumentException("Unsupported file type");
        }
    }

    private static File pptToPdf(File pptFile) throws Exception {
        SlideShow<?, ?> ppt = null;

        File var23;
        try (FileInputStream fis = new FileInputStream(pptFile)) {
            if (pptFile.getName().toLowerCase().endsWith(".pptx")) {
                ppt = new XMLSlideShow(fis);
            } else {
                ppt = new HSLFSlideShow(fis);
            }

            Dimension pgsize = ppt.getPageSize();
            List<?> slides = ppt.getSlides();
            File out = Files.createTempFile("conv-", ".pdf").toFile();

            try (PDDocument document = new PDDocument()) {
                for (Object s : slides) {
                    BufferedImage img = new BufferedImage(pgsize.width, pgsize.height, 1);
                    Graphics2D graphics = img.createGraphics();
                    graphics.setPaint(Color.white);
                    graphics.fill(new Rectangle(0, 0, pgsize.width, pgsize.height));
                    if (s instanceof XSLFSlide) {
                        ((XSLFSlide) s).draw(graphics);
                    } else {
                        ((HSLFSlide) s).draw(graphics);
                    }

                    graphics.dispose();
                    PDPage page = new PDPage(new PDRectangle((float) pgsize.width, (float) pgsize.height));
                    document.addPage(page);
                    PDImageXObject pdImage = LosslessFactory.createFromImage(document, img);

                    try (PDPageContentStream content = new PDPageContentStream(document, page)) {
                        content.drawImage(pdImage, 0.0F, 0.0F, (float) pgsize.width, (float) pgsize.height);
                    }
                }

                document.save(out);
            }

            var23 = out;
        }

        return var23;
    }

    private static File docxToPdf(File docFile) throws Exception {
        WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.load(docFile);
        File out = Files.createTempFile("conv-docx-", ".pdf").toFile();
        FOSettings foSettings = Docx4J.createFOSettings();
        foSettings.setWmlPackage(wordMLPackage);

        try (OutputStream os = new FileOutputStream(out)) {
            Docx4J.toFO(foSettings, os, 1);
        }

        return out;
    }

    /**
     * Converts legacy binary .doc files using LibreOffice in headless mode.
     * Requires LibreOffice (soffice binary) to be installed on the host/container.
     */
    private static File legacyDocToPdf(File docFile) throws Exception {
        File outDir = Files.createTempDirectory("conv-doc-").toFile();

        ProcessBuilder pb = new ProcessBuilder(
                "soffice",
                "--headless",
                "--norestore",
                "--convert-to", "pdf",
                "--outdir", outDir.getAbsolutePath(),
                docFile.getAbsolutePath()
        );
        pb.redirectErrorStream(true);

        Process process = pb.start();

        // Capture output for debugging in case conversion fails
        StringBuilder processOutput = new StringBuilder();
        try (java.io.BufferedReader reader = new java.io.BufferedReader(
                new java.io.InputStreamReader(process.getInputStream()))) {
            String line;
            while ((line = reader.readLine()) != null) {
                processOutput.append(line).append(System.lineSeparator());
            }
        }

        boolean finished = process.waitFor(60, TimeUnit.SECONDS);
        if (!finished) {
            process.destroyForcibly();
            throw new RuntimeException("LibreOffice conversion timed out after 60s for file: "
                    + docFile.getName());
        }

        int exitCode = process.exitValue();
        if (exitCode != 0) {
            throw new RuntimeException("LibreOffice conversion failed (exit code " + exitCode + "): "
                    + processOutput);
        }

        // LibreOffice names the output file based on the input filename
        String baseName = docFile.getName().replaceFirst("(?i)\\.doc$", "");
        File converted = new File(outDir, baseName + ".pdf");

        if (!converted.exists()) {
            throw new RuntimeException("Expected output PDF not found after conversion: "
                    + converted.getAbsolutePath() + System.lineSeparator() + processOutput);
        }

        // Move to a standard temp location consistent with the other conversion paths
        File finalOut = Files.createTempFile("conv-doc-", ".pdf").toFile();
        Files.move(converted.toPath(), finalOut.toPath(),
                java.nio.file.StandardCopyOption.REPLACE_EXISTING);

        return finalOut;
    }
}