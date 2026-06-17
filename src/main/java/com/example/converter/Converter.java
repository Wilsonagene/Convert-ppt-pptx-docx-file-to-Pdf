package com.example.converter;

import java.io.*;
import java.awt.*;
import java.awt.image.BufferedImage;
import java.nio.file.Files; // FIX: Added missing import for Files
import java.util.List;
import javax.imageio.ImageIO;

import org.apache.poi.hslf.usermodel.HSLFSlideShow; // FIX: Added missing import for legacy PPT
import org.apache.poi.xslf.usermodel.*;
import org.apache.poi.sl.usermodel.SlideShow;
import org.apache.poi.xwpf.usermodel.XWPFDocument;

import org.apache.pdfbox.pdmodel.*;
import org.apache.pdfbox.pdmodel.common.PDRectangle;
import org.apache.pdfbox.pdmodel.graphics.image.*;

import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.convert.out.FOSettings; // FIX: Corrected package path for docx4j 11+
import org.docx4j.Docx4J;
// FIX: Removed unused FopConfResource import

public class Converter {

    // Entry-point: choose conversion based on extension
    /*
    Takes the uploaded File.
    Looks at the filename's extension (lower-cased so .PPTX and .pptx both match).
    Routes PowerPoint files to pptToPdf() and Word files to docxToPdf().
    If the extension isn't recognized, it throws an error.
     */
    public static File convertToPdf(File input) throws Exception {
        String name = input.getName().toLowerCase();
        if (name.endsWith(".pptx") || name.endsWith(".ppt")) {
            return pptToPdf(input);
        } else if (name.endsWith(".docx") || name.endsWith(".doc")) {
            return docxToPdf(input);
        } else {
            throw new IllegalArgumentException("Unsupported file type");
        }
    }

    // Convert PPTX/PPT to PDF by rendering slides to images, then embedding in PDF
    /*
    Opens the uploaded PowerPoint file as a stream of bytes. The try (...) is a try-with-resources block:
    it guarantees the stream gets closed automatically when the block finishes, even if an error occurs.
    Depending on whether it's the modern .pptx or old .ppt format, it loads the file using the matching POI class.
    Both XMLSlideShow and HSLFSlideShow implement the common SlideShow interface,
    so the rest of the code can treat them similarly.
    Gets the slide dimensions (width/height in points) and the list of slide objects.
    Creates a new, empty temporary file on disk (with a random name starting with conv- and ending .pdf) — this is where the output PDF will be written.
    Creates a brand-new, empty PDF document in memory, and loops over every slide (from line 72 - 75.
    For each slide: creates a blank in-memory image sized to match the slide, gets a "paintbrush" (Graphics2D) for it,
    and fills the whole thing white (so there's no transparent/black background).
     */
    private static File pptToPdf(File pptFile) throws Exception {
        SlideShow<?,?> ppt = null;
        try (FileInputStream fis = new FileInputStream(pptFile)) {
            // XSLF for pptx, HSLF handled by POI fallback
            if (pptFile.getName().toLowerCase().endsWith(".pptx")) {
                ppt = new XMLSlideShow(fis);
            } else {
                // For .ppt (HSLF)
                ppt = new HSLFSlideShow(fis);
            }

            Dimension pgsize = ppt.getPageSize();
            List<?> slides = ppt.getSlides();

            File out = Files.createTempFile("conv-", ".pdf").toFile();
            try (PDDocument document = new PDDocument()) {
                for (Object s : slides) {
                    BufferedImage img = new BufferedImage(pgsize.width, pgsize.height, BufferedImage.TYPE_INT_RGB);
                    Graphics2D graphics = img.createGraphics();
                    graphics.setPaint(Color.white);
                    graphics.fill(new Rectangle(0, 0, pgsize.width, pgsize.height));

                    if (s instanceof XSLFSlide) {
                        ((XSLFSlide) s).draw(graphics);
                    } else {
                        // HSLFSlide case
                        ((org.apache.poi.hslf.usermodel.HSLFSlide) s).draw(graphics);
                    }
                    graphics.dispose();

                    PDPage page = new PDPage(new PDRectangle(pgsize.width, pgsize.height));
                    document.addPage(page);
                    PDImageXObject pdImage = LosslessFactory.createFromImage(document, img);
                    try (PDPageContentStream content = new PDPageContentStream(document, page)) {
                        content.drawImage(pdImage, 0, 0, pgsize.width, pgsize.height);
                    }
                }
                document.save(out);
            }
            return out;
        }
    }

    // Convert DOCX (and lightweight .doc) to PDF using docx4j + FOP
    /*
    In short: this method doesn't "convert" text/shapes into real PDF text — it takes a picture of each slide and pastes that picture into a PDF page.
    That's a common, simple approach but it means the resulting PDF text won't be selectable/searchable.
     */
    private static File docxToPdf(File docFile) throws Exception {
        // If .doc, try to read via POI and convert to docx in-memory (simple approach)
        if (docFile.getName().toLowerCase().endsWith(".doc")) {
            throw new IllegalArgumentException(".doc conversion not implemented. Upload .docx instead.");
        }

        WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.load(docFile);

        File out = Files.createTempFile("conv-docx-", ".pdf").toFile();

        FOSettings foSettings = Docx4J.createFOSettings();
        foSettings.setWmlPackage(wordMLPackage);

        try (OutputStream os = new FileOutputStream(out)) {
            Docx4J.toFO(foSettings, os, Docx4J.FLAG_EXPORT_PREFER_XSL);
        }
        return out;
    }
}